using System;
using System.Collections.Concurrent;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Hubs;
using Microsoft.AspNetCore.SignalR;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Payroll
{
    public class BiometricAgentCoordinator : IBiometricAgentCoordinator
    {
        private sealed record AgentRegistration(string ClientKey, string LocationName, DateTime ConnectedAtUtc);

        private sealed class PendingRequestEntry
        {
            public TaskCompletionSource<BiometricBatchAck> Tcs { get; }
            public PendingBiometricRequestMetadata Metadata { get; }

            public PendingRequestEntry(PendingBiometricRequestMetadata metadata)
            {
                Metadata = metadata;
                Tcs = new TaskCompletionSource<BiometricBatchAck>(TaskCreationOptions.RunContinuationsAsynchronously);
            }
        }

        private sealed class SemaphoreReleaser : IDisposable
        {
            private readonly SemaphoreSlim _semaphore;
            private int _disposed;

            public SemaphoreReleaser(SemaphoreSlim semaphore)
            {
                _semaphore = semaphore;
            }

            public void Dispose()
            {
                if (Interlocked.Exchange(ref _disposed, 1) == 0)
                {
                    _semaphore.Release();
                }
            }
        }

        private readonly IHubContext<BiometricAgentHub> _hubContext;
        private readonly ILogger<BiometricAgentCoordinator> _logger;

        // Key = ConnectionId
        private readonly ConcurrentDictionary<string, AgentRegistration> _connectedAgents = new();

        // Key = RequestId
        private readonly ConcurrentDictionary<string, PendingRequestEntry> _pendingRequests = new();

        // Per-machine serialization lock so multiple web users don't stampede the same ZKTeco device
        private readonly ConcurrentDictionary<string, SemaphoreSlim> _machineLocks = new();

        public BiometricAgentCoordinator(
            IHubContext<BiometricAgentHub> hubContext,
            ILogger<BiometricAgentCoordinator> logger)
        {
            _hubContext = hubContext;
            _logger = logger;
        }

        public bool HasConnectedAgent(string clientKey = "Default")
        {
            string normalizedKey = string.IsNullOrWhiteSpace(clientKey) ? "Default" : clientKey.Trim();
            return _connectedAgents.Values.Any(a =>
                string.Equals(a.ClientKey, normalizedKey, StringComparison.OrdinalIgnoreCase));
        }

        public void RegisterAgent(string connectionId, string clientKey, string locationName)
        {
            string normalizedKey = string.IsNullOrWhiteSpace(clientKey) ? "Default" : clientKey.Trim();
            _connectedAgents[connectionId] = new AgentRegistration(normalizedKey, locationName, DateTime.UtcNow);
            _logger.LogInformation(
                "Biometric Agent registered. ClientKey: {ClientKey}, Location: {Location}, ConnectionId: {ConnectionId}",
                normalizedKey, locationName, connectionId);
        }

        public void UnregisterAgent(string connectionId)
        {
            if (_connectedAgents.TryRemove(connectionId, out var agent))
            {
                _logger.LogInformation(
                    "Biometric Agent disconnected. ClientKey: {ClientKey}, ConnectionId: {ConnectionId}",
                    agent.ClientKey, connectionId);
            }
        }

        public bool TryGetPendingMetadata(string requestId, out PendingBiometricRequestMetadata? metadata)
        {
            if (!string.IsNullOrWhiteSpace(requestId) &&
                _pendingRequests.TryGetValue(requestId, out var entry))
            {
                metadata = entry.Metadata;
                return true;
            }

            metadata = null;
            return false;
        }

        public bool CompleteRequest(string requestId, BiometricBatchAck ack)
        {
            if (!string.IsNullOrWhiteSpace(requestId) &&
                _pendingRequests.TryGetValue(requestId, out var entry))
            {
                return entry.Tcs.TrySetResult(ack);
            }

            return false;
        }

        public async Task<IDisposable> AcquireMachineLockAsync(string clientKey, string ipAddress, int machineNo)
        {
            string normalizedKey = string.IsNullOrWhiteSpace(clientKey) ? "Default" : clientKey.Trim();
            string lockKey = $"{normalizedKey}:{ipAddress?.Trim()}:{machineNo}".ToUpperInvariant();
            var semaphore = _machineLocks.GetOrAdd(lockKey, _ => new SemaphoreSlim(1, 1));
            await semaphore.WaitAsync();
            return new SemaphoreReleaser(semaphore);
        }

        public async Task<(bool TimedOutOrDispatchFailed, BiometricBatchAck Ack)> RequestPunchesAsync(
            string ipAddress,
            int machineNo,
            int portNo = 4370,
            string prefix = "EMP",
            string clientKey = "Default",
            bool clearLogs = false,
            string userName = "System",
            string computerName = "Unknown")
        {
            string normalizedKey = string.IsNullOrWhiteSpace(clientKey) ? "Default" : clientKey.Trim();

            // Always pick the newest active connection for this clientKey (avoids half-open dead sockets)
            var agentEntry = _connectedAgents
                .Where(a => string.Equals(a.Value.ClientKey, normalizedKey, StringComparison.OrdinalIgnoreCase))
                .OrderByDescending(a => a.Value.ConnectedAtUtc)
                .FirstOrDefault();

            if (string.IsNullOrEmpty(agentEntry.Key))
            {
                string err = $"No active sync agent found for client '{normalizedKey}'.";
                return (true, new BiometricBatchAck { Accepted = false, Success = false, ErrorMessage = err, Message = err });
            }

            string connectionId = agentEntry.Key;
            string requestId = Guid.NewGuid().ToString("N");
            var metadata = new PendingBiometricRequestMetadata(
                normalizedKey,
                ipAddress,
                machineNo,
                userName,
                computerName,
                DateTime.Now);

            var pendingEntry = new PendingRequestEntry(metadata);
            _pendingRequests[requestId] = pendingEntry;

            var cmd = new BiometricAgentReadCommand
            {
                RequestId = requestId,
                IPAddress = ipAddress,
                MachineNo = machineNo,
                PortNo = portNo,
                Prefix = prefix,
                ClearLogs = clearLogs,
                UserName = userName,
                ComputerName = computerName
            };

            try
            {
                _logger.LogInformation(
                    "Dispatching ExecuteRead ({RequestId}) to agent {ConnectionId} for IP {IP}",
                    requestId, connectionId, ipAddress);

                await _hubContext.Clients.Client(connectionId).SendAsync("ExecuteRead", cmd);

                // Wait up to 90 seconds for agent read + spool + VPS DB commit
                var timeoutTask = Task.Delay(TimeSpan.FromSeconds(90));
                var completedTask = await Task.WhenAny(pendingEntry.Tcs.Task, timeoutTask);

                if (completedTask == pendingEntry.Tcs.Task)
                {
                    var ack = await pendingEntry.Tcs.Task;
                    return (false, ack);
                }
                else
                {
                    _logger.LogWarning("Remote agent read ({RequestId}) timed out for IP {IP}", requestId, ipAddress);
                    string timeoutErr = $"Sync Agent read timed out while connecting to machine ({ipAddress}). If punches were read, they will auto-sync safely in the background.";
                    return (true, new BiometricBatchAck { Accepted = false, Success = false, ErrorMessage = timeoutErr, Message = timeoutErr });
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failed to dispatch read command ({RequestId}) to agent {ConnectionId}", requestId, connectionId);
                string dispatchErr = $"Failed to dispatch command to sync agent: {ex.Message}";
                return (true, new BiometricBatchAck { Accepted = false, Success = false, ErrorMessage = dispatchErr, Message = dispatchErr });
            }
            finally
            {
                _pendingRequests.TryRemove(requestId, out _);
            }
        }
    }
}
