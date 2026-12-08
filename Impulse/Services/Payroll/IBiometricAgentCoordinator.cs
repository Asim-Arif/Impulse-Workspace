using System;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Payroll;

namespace Impulse.Services.Payroll
{
    public sealed record PendingBiometricRequestMetadata(
        string ClientKey,
        string IPAddress,
        int MachineNo,
        string UserName,
        string ComputerName,
        DateTime ReadStartTime);

    public interface IBiometricAgentCoordinator
    {
        bool HasConnectedAgent(string clientKey = "Default");
        void RegisterAgent(string connectionId, string clientKey, string locationName);
        void UnregisterAgent(string connectionId);
        bool TryGetPendingMetadata(string requestId, out PendingBiometricRequestMetadata? metadata);
        bool CompleteRequest(string requestId, BiometricBatchAck ack);
        Task<IDisposable> AcquireMachineLockAsync(string clientKey, string ipAddress, int machineNo);
        Task<(bool TimedOutOrDispatchFailed, BiometricBatchAck Ack)> RequestPunchesAsync(
            string ipAddress,
            int machineNo,
            int portNo = 4370,
            string prefix = "EMP",
            string clientKey = "Default",
            bool clearLogs = false,
            string userName = "System",
            string computerName = "Unknown");
    }
}
