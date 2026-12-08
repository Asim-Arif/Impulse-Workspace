using System;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Payroll;
using Microsoft.AspNetCore.SignalR;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace Impulse.Hubs
{
    public class BiometricAgentHub : Hub
    {
        private readonly IBiometricAgentCoordinator _coordinator;
        private readonly IIFaceMachineService _faceMachineService;
        private readonly IConfiguration _config;
        private readonly ILogger<BiometricAgentHub> _logger;

        public BiometricAgentHub(
            IBiometricAgentCoordinator coordinator,
            IIFaceMachineService faceMachineService,
            IConfiguration config,
            ILogger<BiometricAgentHub> logger)
        {
            _coordinator = coordinator;
            _faceMachineService = faceMachineService;
            _config = config;
            _logger = logger;
        }

        private bool IsAuthorizedAgent()
        {
            string? configuredKey = _config["Biometric:AgentApiKey"];
            if (string.IsNullOrWhiteSpace(configuredKey))
                return true; // Backwards-compatible when no API key is configured

            var httpContext = Context.GetHttpContext();
            string? providedKey = httpContext?.Request.Headers["X-SyncAgent-Key"].FirstOrDefault();
            return string.Equals(configuredKey.Trim(), providedKey?.Trim(), StringComparison.Ordinal);
        }

        public async Task RegisterAgent(string clientKey, string locationName)
        {
            if (!IsAuthorizedAgent())
            {
                _logger.LogWarning("Rejected unauthorized BiometricAgentHub RegisterAgent attempt from {ConnectionId}", Context.ConnectionId);
                throw new HubException("Unauthorized Biometric Sync Agent (invalid or missing API key).");
            }

            _coordinator.RegisterAgent(Context.ConnectionId, clientKey, locationName);
            await Groups.AddToGroupAsync(Context.ConnectionId, string.IsNullOrWhiteSpace(clientKey) ? "Default" : clientKey.Trim());
        }

        /// <summary>
        /// Processes the punch batch directly into SQL Server before acknowledging the agent.
        /// Even if the original UI request timed out or the VPS restarted, punches are ALWAYS saved
        /// and never dropped.
        /// </summary>
        public async Task<BiometricBatchAck> ReportReadResult(BiometricAgentReadResult result)
        {
            if (!IsAuthorizedAgent())
            {
                _logger.LogWarning("Rejected unauthorized BiometricAgentHub ReportReadResult attempt from {ConnectionId}", Context.ConnectionId);
                return new BiometricBatchAck
                {
                    Accepted = false,
                    Success = false,
                    ErrorMessage = "Unauthorized Biometric Sync Agent.",
                    Message = "Unauthorized Biometric Sync Agent."
                };
            }

            if (result == null)
            {
                return new BiometricBatchAck
                {
                    Accepted = true,
                    Success = false,
                    ErrorMessage = "Empty result payload.",
                    Message = "Empty result payload."
                };
            }

            // Enrich any missing metadata from the pending live request (supports older Sync Agents cleanly)
            bool hasWaitingCaller = _coordinator.TryGetPendingMetadata(result.RequestId, out var pendingMeta);
            if (pendingMeta != null)
            {
                if (string.IsNullOrWhiteSpace(result.ClientKey)) result.ClientKey = pendingMeta.ClientKey;
                if (string.IsNullOrWhiteSpace(result.IPAddress)) result.IPAddress = pendingMeta.IPAddress;
                if (result.MachineNo <= 0) result.MachineNo = pendingMeta.MachineNo;
                if (string.IsNullOrWhiteSpace(result.UserName)) result.UserName = pendingMeta.UserName;
                if (string.IsNullOrWhiteSpace(result.ComputerName)) result.ComputerName = pendingMeta.ComputerName;
                result.ReadStartTime ??= pendingMeta.ReadStartTime;
            }

            var ack = await _faceMachineService.IngestRemoteReadResultAsync(
                result,
                isBackgroundOrLate: !hasWaitingCaller || result.IsSpoolRetry);

            // Wake up waiting UI caller if still active
            if (!string.IsNullOrWhiteSpace(result.RequestId))
            {
                _coordinator.CompleteRequest(result.RequestId, ack);
            }

            return ack;
        }

        public override Task OnDisconnectedAsync(Exception? exception)
        {
            _coordinator.UnregisterAgent(Context.ConnectionId);
            return base.OnDisconnectedAsync(exception);
        }
    }
}
