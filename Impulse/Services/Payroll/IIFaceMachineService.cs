using DataAccessLibrary.Models.ViewModels.Payroll;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    /// <summary>
    /// Handles communication with ZKTeco IFace biometric machines.
    /// Reads attendance punch records and routes each punch through the central TakeAttendance engine.
    /// </summary>
    public interface IIFaceMachineService
    {
        /// <summary>
        /// Connects to the IFace machine at the given IP, reads all pending attendance log data,
        /// processes each punch via TakeAttendanceService, clears the machine log, and disconnects.
        /// Returns a summary message describing how many records were processed.
        /// </summary>
        Task<(int recordsRead, int recordsProcessed, string message)> ReadAndProcessAsync(
            string ipAddress, int machineNo, int portNo = 4370, string userName = "System", string computerName = "Unknown", bool? clearLogs = null, string clientKey = "Default");

        /// <summary>
        /// Ingests a punch batch returned by a remote Biometric Sync Agent (live, late, or spool retry)
        /// atomically and idempotently, returning a durable DB acknowledgement.
        /// </summary>
        Task<BiometricBatchAck> IngestRemoteReadResultAsync(BiometricAgentReadResult result, bool isBackgroundOrLate = false);

        /// <summary>
        /// Returns true if an office Sync Agent is currently connected to the server.
        /// </summary>
        bool IsAgentConnected(string clientKey = "Default");
    }
}
