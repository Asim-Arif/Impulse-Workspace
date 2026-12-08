using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Microsoft.Extensions.Logging;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    /// <summary>
    /// Communicates with ZKTeco IFace machines either via a remote office Sync Agent (Cloud VPS mode)
    /// or directly via COM interop using reflection (On-Premises mode).
    ///
    /// Employee ID mapping: dynamic Company prefix + "-" + enrollNumber.PadLeft(5,'0').
    /// Punch time rule: if time <= 05:00, subtract 1 day (night-shift rollover).
    /// Deduplication: atomic per-punch transaction against dbo.EmployeeTimings_All.
    /// </summary>
    public class IFaceMachineService : IIFaceMachineService
    {
        private readonly ITakeAttendanceDataAccess _takeAttendance;
        private readonly IEmployeeDataAccess _employeeDataAccess;
        private readonly IBiometricAgentCoordinator _agentCoordinator;
        private readonly IBiometricLedgerDataAccess _biometricLedgerDataAccess;
        private readonly IConfiguration _config;
        private readonly ILogger<IFaceMachineService> _logger;

        public IFaceMachineService(
            ITakeAttendanceDataAccess takeAttendance,
            IEmployeeDataAccess employeeDataAccess,
            IBiometricAgentCoordinator agentCoordinator,
            IBiometricLedgerDataAccess biometricLedgerDataAccess,
            IConfiguration config,
            ILogger<IFaceMachineService> logger)
        {
            _takeAttendance = takeAttendance;
            _employeeDataAccess = employeeDataAccess;
            _agentCoordinator = agentCoordinator;
            _biometricLedgerDataAccess = biometricLedgerDataAccess;
            _config = config;
            _logger = logger;
        }

        public bool IsAgentConnected(string clientKey = "Default")
        {
            return _agentCoordinator.HasConnectedAgent(clientKey);
        }

        public async Task<BiometricBatchAck> IngestRemoteReadResultAsync(BiometricAgentReadResult result, bool isBackgroundOrLate = false)
        {
            string ipAddress = string.IsNullOrWhiteSpace(result.IPAddress) ? "Unknown" : result.IPAddress;
            int machineNo = result.MachineNo > 0 ? result.MachineNo : 1;
            string userName = string.IsNullOrWhiteSpace(result.UserName) ? "SyncAgent" : result.UserName;
            string computerName = string.IsNullOrWhiteSpace(result.ComputerName) ? "SyncAgent" : result.ComputerName;
            DateTime readStartTime = result.ReadStartTime ?? DateTime.Now;
            DateTime readEndTime = result.ReadEndTime ?? DateTime.Now;
            if (readEndTime < readStartTime) readEndTime = DateTime.Now;

            string modeTag = result.IsSpoolRetry
                ? " [Spool Retry]"
                : (isBackgroundOrLate ? " [Late/Background Sync]" : string.Empty);

            if (!result.Success)
            {
                string err = string.IsNullOrWhiteSpace(result.ErrorMessage)
                    ? $"Failed to read from machine ({ipAddress})."
                    : result.ErrorMessage;

                await _biometricLedgerDataAccess.LogMachineReadAsync(
                    userName, computerName, ipAddress, machineNo,
                    readStartTime, DateTime.Now, 0, 0, err + modeTag);

                return new BiometricBatchAck
                {
                    Accepted = true, // Machine-side failure; nothing spooled to retry
                    Success = false,
                    ErrorMessage = err,
                    Message = err
                };
            }

            var punches = result.Punches ?? new List<IFacePunchRecord>();
            int recordsRead = punches.Count;

            if (recordsRead == 0)
            {
                string remarks = "Successful (No new punch records)" + modeTag;
                await _biometricLedgerDataAccess.LogMachineReadAsync(
                    userName, computerName, ipAddress, machineNo,
                    readStartTime, DateTime.Now, 0, 0, remarks);

                return new BiometricBatchAck
                {
                    Accepted = true,
                    Success = true,
                    RecordsRead = 0,
                    RecordsProcessed = 0,
                    Message = $"No new punch records found on machine ({ipAddress})."
                };
            }

            int recordsProcessed = 0;
            int duplicatesSkipped = 0;
            int unknownEmployees = 0;

            try
            {
                foreach (var punch in punches.OrderBy(GetChronologicalSortKey))
                {
                    var (processed, duplicateSkipped, empNotFound) = await _takeAttendance.ProcessBiometricPunchIdempotentAsync(
                        punch.EmpID, punch.AttDate, punch.AttTime, userName, computerName);

                    if (processed)
                    {
                        recordsProcessed++;
                    }
                    else if (duplicateSkipped)
                    {
                        duplicatesSkipped++;
                    }
                    else if (empNotFound)
                    {
                        unknownEmployees++;
                        _logger.LogWarning("Biometric punch skipped — employee not found: EmpID={EmpID}, DT={DT:yyyy-MM-dd}, Time={Time}",
                            punch.EmpID, punch.AttDate, punch.AttTime);
                    }
                }
            }
            catch (Exception ex)
            {
                // Transient DB/SQL error: DO NOT ACK so the Sync Agent retains the spool file and retries safely
                _logger.LogError(ex, "Database error ingesting biometric batch {RequestId} from {IP} (processed {Processed}/{Total} before failure)",
                    result.RequestId, ipAddress, recordsProcessed, recordsRead);

                string dbErr = $"Database error while saving punches (will retry safely): {ex.Message}";
                await _biometricLedgerDataAccess.LogMachineReadAsync(
                    userName, computerName, ipAddress, machineNo,
                    readStartTime, DateTime.Now, recordsRead, recordsProcessed, dbErr + modeTag);

                return new BiometricBatchAck
                {
                    Accepted = false,
                    Success = false,
                    RecordsRead = recordsRead,
                    RecordsProcessed = recordsProcessed,
                    DuplicatesSkipped = duplicatesSkipped,
                    UnknownEmployees = unknownEmployees,
                    ErrorMessage = dbErr,
                    Message = dbErr
                };
            }

            string message = BuildSummaryMessage(
                recordsRead, recordsProcessed, duplicatesSkipped, unknownEmployees,
                result.ClearLogsRequested, result.ClearLogsSucceeded, result.SkippedRawEntries?.Count ?? 0);

            string logRemarks = "Successful" + modeTag;
            if (duplicatesSkipped > 0 || unknownEmployees > 0 || (result.ClearLogsRequested && !result.ClearLogsSucceeded))
            {
                var notes = new List<string>();
                if (duplicatesSkipped > 0) notes.Add($"{duplicatesSkipped} duplicate skipped");
                if (unknownEmployees > 0) notes.Add($"{unknownEmployees} unknown EmpID");
                if (result.ClearLogsRequested && !result.ClearLogsSucceeded) notes.Add("ClearGLog failed");
                logRemarks += $" ({string.Join(", ", notes)})";
            }

            await _biometricLedgerDataAccess.LogMachineReadAsync(
                userName, computerName, ipAddress, machineNo,
                readStartTime, DateTime.Now, recordsRead, recordsProcessed, logRemarks);

            return new BiometricBatchAck
            {
                Accepted = true,
                Success = true,
                RecordsRead = recordsRead,
                RecordsProcessed = recordsProcessed,
                DuplicatesSkipped = duplicatesSkipped,
                UnknownEmployees = unknownEmployees,
                Message = message
            };
        }

        public async Task<(int recordsRead, int recordsProcessed, string message)> ReadAndProcessAsync(
            string ipAddress, int machineNo, int portNo = 4370, string userName = "System", string computerName = "Unknown", bool? clearLogs = null, string clientKey = "Default")
        {
            string normalizedClientKey = string.IsNullOrWhiteSpace(clientKey) ? "Default" : clientKey.Trim();
            using var machineLock = await _agentCoordinator.AcquireMachineLockAsync(normalizedClientKey, ipAddress, machineNo);

            DateTime readStartTime = DateTime.Now;
            int recordsRead = 0;
            int recordsProcessed = 0;
            string logRemarks = "Successful";
            bool logAlreadyWritten = false;

            try
            {
                bool shouldClear = clearLogs ?? _config.GetValue<bool>("Biometric:ClearLogsAfterRead", false);

                string prefix = "EMP";
                try
                {
                    prefix = await _employeeDataAccess.GetEmployeePrefixAsync();
                }
                catch (Exception ex)
                {
                    _logger.LogWarning(ex, "Failed to resolve employee prefix from company; defaulting to EMP");
                }

                // ── Auto-Routing: Cloud VPS (Agent) vs Local Server (Direct COM) ──
                if (_agentCoordinator.HasConnectedAgent(normalizedClientKey))
                {
                    _logger.LogInformation(
                        "Routing IFace machine read via connected Biometric Sync Agent for IP {IP} (ClientKey={ClientKey}, ClearLogs={Clear})",
                        ipAddress, normalizedClientKey, shouldClear);

                    var (timedOutOrDispatchFailed, ack) = await _agentCoordinator.RequestPunchesAsync(
                        ipAddress, machineNo, portNo, prefix, normalizedClientKey, shouldClear, userName, computerName);

                    if (!timedOutOrDispatchFailed)
                    {
                        // BiometricAgentHub.ReportReadResult -> IngestRemoteReadResultAsync already persisted punches & wrote AttendanceMachineReadLog
                        logAlreadyWritten = true;
                        string msg = !string.IsNullOrWhiteSpace(ack.Message)
                            ? ack.Message
                            : (ack.Success ? $"Read {ack.RecordsRead} punch records, processed {ack.RecordsProcessed}." : ack.ErrorMessage);
                        return (ack.RecordsRead, ack.RecordsProcessed, msg);
                    }

                    logRemarks = ack.ErrorMessage;
                    return (0, 0, ack.ErrorMessage);
                }

                // Local COM driver mode (Server is on-premises with ZKTeco SDK registered)
                // Note: Do NOT fall back to Type.GetTypeFromCLSID here because it never returns null even when unregistered,
                // which would hide the clear "No office Biometric Sync Agent is connected" message.
                Type? czKemType = Type.GetTypeFromProgID("zkemkeeper.ZKEM")
                               ?? Type.GetTypeFromProgID("zkemkeeper.CZKEM");
                if (czKemType == null)
                {
                    string comMissingError = $"No office Biometric Sync Agent is connected for '{normalizedClientKey}', and ZKTeco COM component is not registered on this server. " +
                                             "Please start the office Sync Agent or register zkemkeeper.dll in C:\\Windows\\System32.";
                    logRemarks = comMissingError;
                    return (0, 0, comMissingError);
                }

                List<IFacePunchRecord> punches;
                bool clearSucceeded = false;
                try
                {
                    var result = await Task.Run(() =>
                        ReadFromMachine(czKemType, ipAddress, machineNo, portNo, prefix, shouldClear));

                    if (!result.success)
                    {
                        logRemarks = result.errorMessage;
                        return (0, 0, result.errorMessage);
                    }

                    punches = result.list;
                    recordsRead = punches.Count;
                    clearSucceeded = result.clearSucceeded;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "IFace machine read failed: {IP}", ipAddress);
                    string readError = $"Failed to connect or read from machine ({ipAddress}): {ex.Message}";
                    logRemarks = readError;
                    return (0, 0, readError);
                }

                if (recordsRead == 0)
                {
                    logRemarks = "Successful (No new punch records)";
                    return (0, 0, $"No new punch records found on machine ({ipAddress}).");
                }

                int duplicatesSkipped = 0;
                int unknownEmployees = 0;

                // Process each punch chronologically & atomically through the central attendance engine
                foreach (var punch in punches.OrderBy(GetChronologicalSortKey))
                {
                    var (processed, duplicateSkipped, empNotFound) = await _takeAttendance.ProcessBiometricPunchIdempotentAsync(
                        punch.EmpID, punch.AttDate, punch.AttTime, userName, computerName);

                    if (processed) recordsProcessed++;
                    else if (duplicateSkipped) duplicatesSkipped++;
                    else if (empNotFound) unknownEmployees++;
                }

                string message = BuildSummaryMessage(
                    recordsRead, recordsProcessed, duplicatesSkipped, unknownEmployees,
                    shouldClear, clearSucceeded, 0);
                logRemarks = "Successful";
                return (recordsRead, recordsProcessed, message);
            }
            catch (Exception ex)
            {
                logRemarks = ex.Message;
                throw;
            }
            finally
            {
                if (!logAlreadyWritten)
                {
                    await _biometricLedgerDataAccess.LogMachineReadAsync(
                        userName,
                        computerName,
                        ipAddress,
                        machineNo,
                        readStartTime,
                        DateTime.Now,
                        recordsRead,
                        recordsProcessed,
                        logRemarks);
                }
            }
        }

        private static DateTime GetChronologicalSortKey(IFacePunchRecord punch)
        {
            if (punch.RawPunchDateTime.HasValue && punch.RawPunchDateTime.Value.Year >= 2000)
                return punch.RawPunchDateTime.Value;

            if (TimeSpan.TryParse(punch.AttTime, CultureInfo.InvariantCulture, out var ts))
            {
                // Night-shift rollover (<= 05:00) had 1 day subtracted from AttDate; restore true chronological order
                bool isOvernight = ts <= new TimeSpan(5, 0, 0);
                return (isOvernight ? punch.AttDate.Date.AddDays(1) : punch.AttDate.Date).Add(ts);
            }

            return punch.AttDate;
        }

        private static string BuildSummaryMessage(
            int recordsRead,
            int recordsProcessed,
            int duplicatesSkipped,
            int unknownEmployees,
            bool clearRequested,
            bool clearSucceeded,
            int skippedRawEntries)
        {
            var details = new List<string>();
            if (duplicatesSkipped > 0) details.Add($"{duplicatesSkipped} duplicate skipped");
            if (unknownEmployees > 0) details.Add($"{unknownEmployees} unknown EmpID");
            if (skippedRawEntries > 0) details.Add($"{skippedRawEntries} malformed skipped");

            string clearNote = clearRequested
                ? (clearSucceeded ? "Logs cleared from machine" : "Warning: ClearGLog failed — deduplication protected")
                : "Logs preserved on machine";

            string extra = details.Count > 0 ? $" ({string.Join(", ", details)}; {clearNote})" : $" ({clearNote})";
            return $"Read {recordsRead} punch records, processed {recordsProcessed} successfully.{extra}";
        }

        /// <summary>
        /// Synchronously connects to the ZKTeco IFace machine via COM reflection (on-premises mode),
        /// reads all pending general log data, clears logs if requested, re-enables device, and disconnects.
        /// </summary>
        private (bool success, string errorMessage, List<IFacePunchRecord> list, int totalRead, bool clearSucceeded) ReadFromMachine(
            Type czKemType, string ipAddress, int machineNo, int portNo, string prefix = "EMP", bool clearLogs = false)
        {
            var records = new List<IFacePunchRecord>();
            int totalRead = 0;
            bool clearSucceeded = false;

            object? czkemInstance = null;
            try
            {
                czkemInstance = Activator.CreateInstance(czKemType);
            }
            catch (Exception ex)
            {
                return (false, $"Failed to initialize ZKTeco COM driver: {ex.Message}", records, 0, false);
            }

            if (czkemInstance == null)
            {
                return (false, "Failed to instantiate zkemkeeper.CZKEM COM object.", records, 0, false);
            }

            try
            {
                object? connRet = czKemType.InvokeMember(
                    "Connect_Net",
                    BindingFlags.InvokeMethod,
                    null,
                    czkemInstance,
                    new object[] { ipAddress, portNo });

                if (!ToBool(connRet))
                {
                    int errCode = GetLastErrorCode(czKemType, czkemInstance);
                    string codeSuffix = errCode != 0 ? $" (Error Code: {errCode})" : "";
                    return (false, $"Could not connect to IFace machine at {ipAddress}:{portNo}{codeSuffix}. Please verify the machine IP and network connection.", records, 0, false);
                }

                bool deviceDisabled = false;
                try
                {
                    // Best-effort pause device while reading & clearing (do not abort if firmware returns false)
                    try
                    {
                        object? disRet = czKemType.InvokeMember(
                            "EnableDevice",
                            BindingFlags.InvokeMethod,
                            null,
                            czkemInstance,
                            new object[] { machineNo, false });
                        deviceDisabled = ToBool(disRet);
                    }
                    catch { }

                    object? dataReadRet = czKemType.InvokeMember(
                        "ReadGeneralLogData",
                        BindingFlags.InvokeMethod,
                        null,
                        czkemInstance,
                        new object[] { machineNo });

                    if (!ToBool(dataReadRet))
                    {
                        int errCode = GetLastErrorCode(czKemType, czkemInstance);
                        _logger.LogInformation("ReadGeneralLogData returned false for machine {No} at {IP} (ErrorCode={Err})", machineNo, ipAddress, errCode);
                        return (true, string.Empty, records, 0, false);
                    }

                    var paramMods = new ParameterModifier(11);
                    paramMods[0] = false;
                    for (int i = 1; i <= 10; i++) paramMods[i] = true;
                    var modifiers = new ParameterModifier[] { paramMods };

                    object[] logArgs = new object[11];
                    logArgs[0] = machineNo;
                    logArgs[1] = string.Empty;
                    for (int i = 2; i <= 10; i++) logArgs[i] = 0;

                    while (true)
                    {
                        object? getRet = czKemType.InvokeMember(
                            "SSR_GetGeneralLogData",
                            BindingFlags.InvokeMethod,
                            null,
                            czkemInstance,
                            logArgs,
                            modifiers,
                            null,
                            null);

                        if (!ToBool(getRet)) break;

                        totalRead++;

                        string enrollCode = logArgs[1]?.ToString()?.Trim() ?? string.Empty;
                        if (!int.TryParse(enrollCode, out int enrollNumber)) continue;

                        int year   = Convert.ToInt32(logArgs[4]);
                        int month  = Convert.ToInt32(logArgs[5]);
                        int day    = Convert.ToInt32(logArgs[6]);
                        int hour   = Convert.ToInt32(logArgs[7]);
                        int minute = Convert.ToInt32(logArgs[8]);
                        int second = Convert.ToInt32(logArgs[9]);

                        DateTime rawDateTime;
                        try
                        {
                            rawDateTime = new DateTime(year, month, day, hour, minute, Math.Clamp(second, 0, 59));
                        }
                        catch
                        {
                            _logger.LogWarning("Skipped malformed timestamp from machine {IP}: {Y}-{M}-{D} {H}:{Min}:{S}",
                                ipAddress, year, month, day, hour, minute, second);
                            continue;
                        }

                        var attDate = rawDateTime.Date;
                        string attTime = $"{hour:D2}:{minute:D2}";

                        bool isNextDay = (hour < 5) || (hour == 5 && minute == 0);
                        if (isNextDay) attDate = attDate.AddDays(-1);

                        string empId = $"{prefix}-{enrollNumber:D5}";

                        records.Add(new IFacePunchRecord
                        {
                            EmpID            = empId,
                            AttDate          = attDate,
                            AttTime          = attTime,
                            RawPunchDateTime = rawDateTime
                        });
                    }

                    // Only clear logs when rows were actually read from the machine
                    if (clearLogs && totalRead > 0)
                    {
                        try
                        {
                            object? clearRet = czKemType.InvokeMember(
                                "ClearGLog",
                                BindingFlags.InvokeMethod,
                                null,
                                czkemInstance,
                                new object[] { machineNo });
                            clearSucceeded = ToBool(clearRet);
                            if (clearSucceeded)
                                _logger.LogInformation("Successfully cleared machine logs for machine {No} at {IP}", machineNo, ipAddress);
                            else
                                _logger.LogWarning("ClearGLog returned false for machine {No} at {IP}", machineNo, ipAddress);
                        }
                        catch (Exception ex)
                        {
                            _logger.LogWarning(ex, "Failed to clear log for machine {No} at {IP}", machineNo, ipAddress);
                        }
                    }
                }
                finally
                {
                    if (deviceDisabled)
                    {
                        bool reenabled = false;
                        try
                        {
                            object? enRet = czKemType.InvokeMember(
                                "EnableDevice",
                                BindingFlags.InvokeMethod,
                                null,
                                czkemInstance,
                                new object[] { machineNo, true });
                            reenabled = ToBool(enRet);
                        }
                        catch { }

                        if (!reenabled)
                        {
                            // One-shot reconnect recovery so the physical terminal never stays frozen
                            try
                            {
                                czKemType.InvokeMember("Disconnect", BindingFlags.InvokeMethod, null, czkemInstance, null);
                                object? reConn = czKemType.InvokeMember("Connect_Net", BindingFlags.InvokeMethod, null, czkemInstance, new object[] { ipAddress, portNo });
                                if (ToBool(reConn))
                                {
                                    czKemType.InvokeMember("EnableDevice", BindingFlags.InvokeMethod, null, czkemInstance, new object[] { machineNo, true });
                                }
                            }
                            catch { }
                        }
                    }

                    try
                    {
                        czKemType.InvokeMember(
                            "Disconnect",
                            BindingFlags.InvokeMethod,
                            null,
                            czkemInstance,
                            null);
                    }
                    catch (Exception ex)
                    {
                        _logger.LogWarning(ex, "Failed disconnecting from machine {IP}", ipAddress);
                    }
                }
            }
            finally
            {
                if (czkemInstance != null && Marshal.IsComObject(czkemInstance))
                {
                    Marshal.FinalReleaseComObject(czkemInstance);
                }
            }

            return (true, string.Empty, records, totalRead, clearSucceeded);
        }

        private static bool ToBool(object? val)
        {
            if (val == null) return false;
            if (val is bool b) return b;
            if (int.TryParse(val.ToString(), out int i)) return i != 0;
            return false;
        }

        private static int GetLastErrorCode(Type czKemType, object czkemInstance)
        {
            try
            {
                var errMods = new ParameterModifier(1);
                errMods[0] = true;
                object[] args = new object[] { 0 };

                czKemType.InvokeMember(
                    "GetLastError",
                    BindingFlags.InvokeMethod,
                    null,
                    czkemInstance,
                    args,
                    new ParameterModifier[] { errMods },
                    null,
                    null);

                return Convert.ToInt32(args[0]);
            }
            catch
            {
                return 0;
            }
        }
    }
}
