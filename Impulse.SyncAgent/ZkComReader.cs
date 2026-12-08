using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using DataAccessLibrary.Models.ViewModels.Payroll;

namespace Impulse.SyncAgent
{
    public sealed class ZkReadOutcome
    {
        public bool Success { get; set; }
        public string Error { get; set; } = string.Empty;
        public List<IFacePunchRecord> Punches { get; set; } = new();
        public List<string> SkippedRawEntries { get; set; } = new();
        public int RawRowsRead { get; set; }
        public string? SpoolFilePath { get; set; }
        public bool ClearLogsRequested { get; set; }
        public bool ClearLogsSucceeded { get; set; }
        public DateTime ReadStartTime { get; set; }
        public DateTime ReadEndTime { get; set; }
    }

    public static class ZkComReader
    {
        /// <summary>
        /// Connects to the ZKTeco device over local LAN, best-effort pauses the device during the brief local read+spool+clear
        /// window so 0 punches slip between Read and Clear, writes the local safety spool BEFORE calling ClearGLog,
        /// and guarantees EnableDevice(true) + Disconnect() in finally.
        /// </summary>
        public static ZkReadOutcome ReadAndSpoolPunches(
            string ipAddress,
            int machineNo,
            int portNo,
            string prefix,
            bool clearLogs,
            Func<List<IFacePunchRecord>, List<string>, DateTime, DateTime, string>? writeSpoolBeforeClear)
        {
            var outcome = new ZkReadOutcome
            {
                ClearLogsRequested = clearLogs,
                ReadStartTime = DateTime.Now
            };

            Type? czKemType = Type.GetTypeFromProgID("zkemkeeper.ZKEM")
                           ?? Type.GetTypeFromProgID("zkemkeeper.CZKEM")
                           ?? Type.GetTypeFromCLSID(new Guid("00853A19-BD51-419B-9269-2DABE57EB61F"));

            if (czKemType == null)
            {
                outcome.Error = "ZKTeco zkemkeeper COM component is not registered on this machine. Please register 64-bit zkemkeeper.dll in System32.";
                outcome.ReadEndTime = DateTime.Now;
                return outcome;
            }

            object? czkemInstance = null;
            try
            {
                czkemInstance = Activator.CreateInstance(czKemType);
            }
            catch (Exception ex)
            {
                outcome.Error = $"Failed to instantiate ZKTeco COM driver: {ex.Message}";
                outcome.ReadEndTime = DateTime.Now;
                return outcome;
            }

            if (czkemInstance == null)
            {
                outcome.Error = "Failed to instantiate zkemkeeper COM object.";
                outcome.ReadEndTime = DateTime.Now;
                return outcome;
            }

            try
            {
                // 1. Connect to machine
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
                    outcome.Error = $"Could not connect to IFace machine at {ipAddress}:{portNo}{codeSuffix}. Please verify the machine IP and local network connection.";
                    outcome.ReadEndTime = DateTime.Now;
                    return outcome;
                }

                bool deviceDisabled = false;
                try
                {
                    // 2. Best-effort pause device while reading & clearing (do NOT abort if firmware returns false)
                    deviceDisabled = TryEnableDevice(czKemType, czkemInstance, machineNo, false);
                    if (!deviceDisabled)
                    {
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [INFO] EnableDevice(false) returned false on {ipAddress}; continuing read without device lock.");
                    }

                    // Diagnostic: query device attendance log count (Status code 6 = AttLog count)
                    int deviceReportedCount = TryGetAttendanceLogCount(czKemType, czkemInstance, machineNo);
                    if (deviceReportedCount >= 0)
                    {
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [INFO] Machine {ipAddress} reports {deviceReportedCount} attendance log(s) in memory.");
                    }

                    // 3. Read general log data into SDK buffer
                    object? dataReadRet = czKemType.InvokeMember(
                        "ReadGeneralLogData",
                        BindingFlags.InvokeMethod,
                        null,
                        czkemInstance,
                        new object[] { machineNo });

                    if (!ToBool(dataReadRet))
                    {
                        int errCode = GetLastErrorCode(czKemType, czkemInstance);
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [INFO] ReadGeneralLogData returned false on {ipAddress} (ErrorCode={errCode}, DeviceCount={deviceReportedCount}).");
                        outcome.Success = true;
                        outcome.ReadEndTime = DateTime.Now;
                        return outcome;
                    }

                    // 4. Iterate all records from SDK buffer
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

                        outcome.RawRowsRead++;

                        string enrollCode = logArgs[1]?.ToString()?.Trim() ?? string.Empty;
                        int year   = Convert.ToInt32(logArgs[4]);
                        int month  = Convert.ToInt32(logArgs[5]);
                        int day    = Convert.ToInt32(logArgs[6]);
                        int hour   = Convert.ToInt32(logArgs[7]);
                        int minute = Convert.ToInt32(logArgs[8]);
                        int second = Convert.ToInt32(logArgs[9]);

                        if (!int.TryParse(enrollCode, out int enrollNumber))
                        {
                            outcome.SkippedRawEntries.Add($"NonNumericEnroll:{enrollCode}@{year}-{month:D2}-{day:D2} {hour:D2}:{minute:D2}:{second:D2}");
                            continue;
                        }

                        DateTime rawDateTime;
                        try
                        {
                            rawDateTime = new DateTime(year, month, day, hour, minute, Math.Clamp(second, 0, 59));
                        }
                        catch
                        {
                            outcome.SkippedRawEntries.Add($"InvalidDate:{enrollCode}@{year}-{month:D2}-{day:D2} {hour:D2}:{minute:D2}:{second:D2}");
                            continue;
                        }

                        var attDate = rawDateTime.Date;
                        string attTime = $"{hour:D2}:{minute:D2}";

                        // Night-shift rollover: punches at or before 05:00 belong to previous day
                        bool isNextDay = (hour < 5) || (hour == 5 && minute == 0);
                        if (isNextDay) attDate = attDate.AddDays(-1);

                        string empId = $"{prefix}-{enrollNumber:D5}";

                        outcome.Punches.Add(new IFacePunchRecord
                        {
                            EmpID            = empId,
                            AttDate          = attDate,
                            AttTime          = attTime,
                            RawPunchDateTime = rawDateTime
                        });
                    }

                    outcome.ReadEndTime = DateTime.Now;

                    if (outcome.SkippedRawEntries.Count > 0)
                    {
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [WARN] Skipped {outcome.SkippedRawEntries.Count} malformed/non-numeric row(s) out of {outcome.RawRowsRead} raw rows.");
                        Console.ResetColor();
                    }

                    // Guard: if machine returned raw rows but 0 were parseable, DO NOT clear the machine!
                    if (outcome.RawRowsRead > 0 && outcome.Punches.Count == 0)
                    {
                        outcome.Success = false;
                        outcome.Error = $"Machine ({ipAddress}) returned {outcome.RawRowsRead} raw log row(s), but none could be parsed into valid employee punches. Machine logs were preserved safely.";
                        return outcome;
                    }

                    // 5. Write durable local disk spool BEFORE calling ClearGLog
                    if (outcome.Punches.Count > 0 && writeSpoolBeforeClear != null)
                    {
                        try
                        {
                            outcome.SpoolFilePath = writeSpoolBeforeClear(
                                outcome.Punches,
                                outcome.SkippedRawEntries,
                                outcome.ReadStartTime,
                                outcome.ReadEndTime);

                            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [SPOOL] Saved {outcome.Punches.Count} punch(es) durably to {System.IO.Path.GetFileName(outcome.SpoolFilePath)}.");
                        }
                        catch (Exception spoolEx)
                        {
                            // NEVER clear machine logs if the safety spool failed!
                            outcome.Success = false;
                            outcome.Error = $"Failed to write local safety spool on Sync Agent PC (machine logs preserved): {spoolEx.Message}";
                            return outcome;
                        }
                    }

                    // 6. Clear logs ONLY when requested AND valid punches were read AND spool succeeded (when callback provided)
                    bool spoolSatisfied = writeSpoolBeforeClear == null || !string.IsNullOrEmpty(outcome.SpoolFilePath);
                    if (clearLogs && outcome.Punches.Count > 0 && spoolSatisfied)
                    {
                        try
                        {
                            object? clearRet = czKemType.InvokeMember(
                                "ClearGLog",
                                BindingFlags.InvokeMethod,
                                null,
                                czkemInstance,
                                new object[] { machineNo });

                            outcome.ClearLogsSucceeded = ToBool(clearRet);
                            if (outcome.ClearLogsSucceeded)
                            {
                                Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [CLEAR] Cleared machine logs on {ipAddress}.");
                            }
                            else
                            {
                                int clearErr = GetLastErrorCode(czKemType, czkemInstance);
                                Console.ForegroundColor = ConsoleColor.Yellow;
                                Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [WARN] ClearGLog returned false on {ipAddress} (ErrorCode={clearErr}). Server deduplication will protect against duplicates.");
                                Console.ResetColor();
                            }
                        }
                        catch (Exception clearEx)
                        {
                            Console.ForegroundColor = ConsoleColor.Yellow;
                            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [WARN] ClearGLog threw exception on {ipAddress}: {clearEx.Message}. Server deduplication will protect against duplicates.");
                            Console.ResetColor();
                        }
                    }

                    outcome.Success = true;
                    return outcome;
                }
                finally
                {
                    // 7. Guaranteed re-enable (with one-shot reconnect recovery) so physical wall unit NEVER stays frozen
                    if (deviceDisabled)
                    {
                        bool reenabled = TryEnableDevice(czKemType, czkemInstance, machineNo, true);
                        if (!reenabled)
                        {
                            Console.ForegroundColor = ConsoleColor.Yellow;
                            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [WARN] EnableDevice(true) failed on {ipAddress}; attempting reconnect recovery...");
                            Console.ResetColor();

                            try
                            {
                                TryDisconnect(czKemType, czkemInstance);
                                object? reConn = czKemType.InvokeMember(
                                    "Connect_Net",
                                    BindingFlags.InvokeMethod,
                                    null,
                                    czkemInstance,
                                    new object[] { ipAddress, portNo });

                                if (ToBool(reConn))
                                {
                                    reenabled = TryEnableDevice(czKemType, czkemInstance, machineNo, true);
                                    if (reenabled)
                                    {
                                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [RECOVERY] Successfully re-enabled machine {ipAddress}.");
                                    }
                                }
                            }
                            catch { }
                        }
                    }

                    TryDisconnect(czKemType, czkemInstance);
                }
            }
            catch (Exception ex)
            {
                outcome.Success = false;
                outcome.Error = $"Unexpected error reading machine {ipAddress}: {ex.Message}";
                outcome.ReadEndTime = DateTime.Now;
                return outcome;
            }
            finally
            {
                if (czkemInstance != null && Marshal.IsComObject(czkemInstance))
                {
                    Marshal.FinalReleaseComObject(czkemInstance);
                }
            }
        }

        private static bool TryEnableDevice(Type czKemType, object czkemInstance, int machineNo, bool enable)
        {
            try
            {
                object? ret = czKemType.InvokeMember(
                    "EnableDevice",
                    BindingFlags.InvokeMethod,
                    null,
                    czkemInstance,
                    new object[] { machineNo, enable });
                return ToBool(ret);
            }
            catch
            {
                return false;
            }
        }

        private static void TryDisconnect(Type czKemType, object czkemInstance)
        {
            try
            {
                czKemType.InvokeMember(
                    "Disconnect",
                    BindingFlags.InvokeMethod,
                    null,
                    czkemInstance,
                    null);
            }
            catch { }
        }

        private static int TryGetAttendanceLogCount(Type czKemType, object czkemInstance, int machineNo)
        {
            try
            {
                // GetDeviceStatus(dwMachineNumber, dwStatus=6 [AttLog count], ref dwValue)
                var mods = new ParameterModifier(3);
                mods[0] = false;
                mods[1] = false;
                mods[2] = true;

                object[] args = new object[] { machineNo, 6, 0 };
                object? ret = czKemType.InvokeMember(
                    "GetDeviceStatus",
                    BindingFlags.InvokeMethod,
                    null,
                    czkemInstance,
                    args,
                    new ParameterModifier[] { mods },
                    null,
                    null);

                return ToBool(ret) ? Convert.ToInt32(args[2]) : -1;
            }
            catch
            {
                return -1;
            }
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
