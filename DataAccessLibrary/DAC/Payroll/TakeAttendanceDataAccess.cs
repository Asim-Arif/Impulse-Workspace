using Dapper;
using DataAccessLibrary.Interface.Payroll;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Payroll
{
    public class TakeAttendanceDataAccess : ITakeAttendanceDataAccess
    {
        private readonly string _connectionString;

        public TakeAttendanceDataAccess(IConfiguration config)
        {
            _connectionString = config.GetConnectionString("DefaultConnection");
        }

        public async Task<bool> ProcessPunchAsync(string empId, DateTime date, string punchTimeStr, string userName = "System", string computerName = "Unknown", IDbConnection? db = null, IDbTransaction? trans = null)
        {
            return await ProcessPunchInternalAsync(empId, date, punchTimeStr, userName, computerName, db, trans, allowAutoBreakInjection: true);
        }

        public async Task LogRawBiometricPunchAsync(string empId, DateTime date, string punchTimeStr)
        {
            if (string.IsNullOrWhiteSpace(empId)) return;
            try
            {
                using var db = new SqlConnection(_connectionString);
                string formattedTime = FormatTimeStringTo24Hr(punchTimeStr, "00:00");
                const string sql = @"
                    IF OBJECT_ID('dbo.EmployeeTimings_All', 'U') IS NOT NULL
                    BEGIN
                        INSERT INTO dbo.EmployeeTimings_All (EmpID, DT, Timing)
                        VALUES (@EmpID, @DT, @Timing);
                    END";
                await db.ExecuteAsync(sql, new { EmpID = empId, DT = date.Date, Timing = formattedTime });
            }
            catch
            {
                // Non-critical raw audit log; do not block attendance processing
            }
        }

        /// <summary>
        /// Atomically deduplicates against dbo.EmployeeTimings_All, logs the raw punch,
        /// and executes ProcessPunchInternalAsync inside a single SQL transaction protected
        /// by a transaction-scoped sp_getapplock.
        /// Transient SQL exceptions are intentionally propagated so remote sync batches
        /// are never acknowledged on database failure.
        /// </summary>
        public async Task<(bool Processed, bool DuplicateSkipped, bool EmployeeNotFound)> ProcessBiometricPunchIdempotentAsync(
            string empId,
            DateTime date,
            string punchTimeStr,
            string userName = "System",
            string computerName = "Unknown")
        {
            if (string.IsNullOrWhiteSpace(empId))
                return (false, false, true);

            DateTime attDate = date.Date;
            DateTime nextDay = attDate.AddDays(1);
            string formattedTime = FormatTimeStringTo24Hr(punchTimeStr, "08:00");
            string lockResource = $"ImpulseBioPunch:{empId.Trim().ToUpperInvariant()}:{attDate:yyyyMMdd}";

            using var db = new SqlConnection(_connectionString);
            await db.OpenAsync();

            using var trans = db.BeginTransaction();
            try
            {
                // Serialize concurrent processing/retries for the same employee & date
                var lockParams = new DynamicParameters();
                lockParams.Add("@Resource", lockResource, DbType.String, size: 255);
                lockParams.Add("@LockMode", "Exclusive", DbType.String, size: 32);
                lockParams.Add("@LockOwner", "Transaction", DbType.String, size: 32);
                lockParams.Add("@LockTimeout", 15000, DbType.Int32);
                lockParams.Add("@Result", dbType: DbType.Int32, direction: ParameterDirection.ReturnValue);

                await db.ExecuteAsync("sp_getapplock", lockParams, transaction: trans, commandType: CommandType.StoredProcedure);
                int lockResult = lockParams.Get<int>("@Result");
                if (lockResult < 0)
                {
                    throw new InvalidOperationException($"Could not acquire database lock '{lockResource}' (sp_getapplock returned {lockResult}).");
                }

                // Verify employee exists first (prevents FK_EmployeeTimings_All_Employees errors on unregistered badges)
                string? resolvedEmpId = await db.QueryFirstOrDefaultAsync<string>(
                    "SELECT TOP 1 EmpID FROM dbo.Employees WHERE EmpID = @EmpID",
                    new { EmpID = empId },
                    trans);

                if (string.IsNullOrWhiteSpace(resolvedEmpId))
                {
                    trans.Commit();
                    return (false, false, true);
                }

                // Check & record raw punch in dbo.EmployeeTimings_All for strict idempotency
                const string checkAndInsertSql = @"
                    IF OBJECT_ID('dbo.EmployeeTimings_All', 'U') IS NOT NULL
                    BEGIN
                        IF EXISTS (
                            SELECT 1
                            FROM dbo.EmployeeTimings_All WITH (UPDLOCK, HOLDLOCK)
                            WHERE EmpID = @EmpID
                              AND DT >= @DayStart
                              AND DT < @DayEnd
                              AND RTRIM(Timing) = @Timing
                        )
                        BEGIN
                            SELECT 1; -- Duplicate punch already processed
                        END
                        ELSE
                        BEGIN
                            INSERT INTO dbo.EmployeeTimings_All (EmpID, DT, Timing)
                            VALUES (@EmpID, @DayStart, @Timing);
                            SELECT 0; -- Newly recorded
                        END
                    END
                    ELSE
                    BEGIN
                        SELECT 0;
                    END";

                int alreadyExists = await db.ExecuteScalarAsync<int>(
                    checkAndInsertSql,
                    new { EmpID = resolvedEmpId, DayStart = attDate, DayEnd = nextDay, Timing = formattedTime },
                    trans);

                if (alreadyExists == 1)
                {
                    trans.Commit();
                    return (false, true, false);
                }

                bool processed = await ProcessPunchInternalAsync(
                    resolvedEmpId,
                    attDate,
                    formattedTime,
                    userName,
                    computerName,
                    db,
                    trans,
                    allowAutoBreakInjection: true);

                trans.Commit();
                return (processed, false, false);
            }
            catch
            {
                try { trans.Rollback(); } catch { }
                throw;
            }
        }

        private async Task<bool> ProcessPunchInternalAsync(
            string empId,
            DateTime date,
            string punchTimeStr,
            string userName,
            string computerName,
            IDbConnection? db,
            IDbTransaction? trans,
            bool allowAutoBreakInjection)
        {
            if (string.IsNullOrWhiteSpace(empId)) return false;

            bool isLocalConn = false;
            if (db == null)
            {
                db = new SqlConnection(_connectionString);
                await ((SqlConnection)db).OpenAsync();
                isLocalConn = true;
            }

            try
            {
                string safeComputer = string.IsNullOrWhiteSpace(computerName) ? "Unknown" : computerName;
                DateTime attDate = date.Date;
                string currTimeStr = FormatTimeStringTo24Hr(punchTimeStr, "08:00");
                TimeSpan currTime = ParseTimeSpan(currTimeStr);

                // 1. Fetch Employee Details
                const string empInfoSql = "SELECT DeptID, EmpID, ISNULL(EmpType, 0) AS EmpType, ISNULL(ExemptSettings, 0) AS ExemptSettings FROM Employees WHERE EmpID = @EmpID";
                var empInfo = await db.QueryFirstOrDefaultAsync(empInfoSql, new { EmpID = empId }, trans);
                if (empInfo == null) return false;

                string resolvedEmpId = Convert.ToString(empInfo.EmpID) ?? empId;
                string deptId = Convert.ToString(empInfo.DeptID) ?? string.Empty;
                bool bExempt = empInfo.ExemptSettings != null && Convert.ToBoolean(empInfo.ExemptSettings);

                // 2. Overnight OT check (< 07:30 AM): if today has no entries and previous day's SecondOutTime is still NULL, attach to previous day
                bool bNextDayOT = false;
                if (allowAutoBreakInjection && currTime < new TimeSpan(7, 30, 0))
                {
                    int todayCount = await db.ExecuteScalarAsync<int>(
                        "SELECT COUNT(*) FROM EmpTimes WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT",
                        new { EmpID = resolvedEmpId, DT = attDate }, trans);

                    if (todayCount == 0)
                    {
                        DateTime prevDate = attDate.AddDays(-1);
                        var prevDay = await db.QueryFirstOrDefaultAsync(
                            "SELECT TotalEntries, SecondOutTime FROM VEmpTimes2 WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT",
                            new { EmpID = resolvedEmpId, DT = prevDate }, trans);

                        if (prevDay != null && (prevDay.SecondOutTime == null || string.IsNullOrWhiteSpace(Convert.ToString(prevDay.SecondOutTime))))
                        {
                            attDate = prevDate;
                            bNextDayOT = true;
                        }
                    }
                }

                // 3. Fetch Shift Timings (EmpSettings if Exempt, otherwise GeneralSettings by DeptID)
                string empInTimeStr = "08:00";
                string empOutTimeStr = "17:00";
                string empLunchInStr = "13:00";
                string empLunchOutStr = "13:30";
                bool bDeductLHrs = true;
                int attCat = 0;
                double dFridayExtraHrs = 0;

                string shiftSql = bExempt
                    ? @"SELECT EmpAttCat_RefID, EnterTime, ExitTime, LunchInTime, LunchOutTime, ISNULL(DeductLHrs, 1) AS DeductLHrs,
                               FridayBreakStartTime, FridayBreakEndTime, FridayCheckOut
                        FROM EmpSettings WHERE EmpID = @EmpID"
                    : @"SELECT EmpAttCat_RefID, EnterTime, ExitTime, LunchInTime, LunchOutTime, ISNULL(DeductLHrs, 1) AS DeductLHrs,
                               FridayBreakStartTime, FridayBreakEndTime, FridayCheckOut
                        FROM GeneralSettings WHERE DeptID = @DeptID";

                var shiftRes = await db.QueryFirstOrDefaultAsync(shiftSql, new { EmpID = resolvedEmpId, DeptID = deptId }, trans);
                if (shiftRes != null)
                {
                    attCat = shiftRes.EmpAttCat_RefID != null ? Convert.ToInt32(shiftRes.EmpAttCat_RefID) : 0;
                    if (shiftRes.DeductLHrs != null) bDeductLHrs = Convert.ToBoolean(shiftRes.DeductLHrs);

                    empInTimeStr = FormatTimeStringTo24Hr(Convert.ToString(shiftRes.EnterTime), "08:00");
                    empOutTimeStr = FormatTimeStringTo24Hr(Convert.ToString(shiftRes.ExitTime), "17:00");
                    empLunchInStr = FormatTimeStringTo24Hr(Convert.ToString(shiftRes.LunchInTime), "13:00");
                    empLunchOutStr = FormatTimeStringTo24Hr(Convert.ToString(shiftRes.LunchOutTime), "13:30");

                    if (attDate.DayOfWeek == DayOfWeek.Friday)
                    {
                        string friOut = Convert.ToString(shiftRes.FridayCheckOut) ?? string.Empty;
                        string friBrkStart = Convert.ToString(shiftRes.FridayBreakStartTime) ?? string.Empty;
                        string friBrkEnd = Convert.ToString(shiftRes.FridayBreakEndTime) ?? string.Empty;

                        if (!string.IsNullOrWhiteSpace(friOut)) empOutTimeStr = FormatTimeStringTo24Hr(friOut, empOutTimeStr);
                        if (!string.IsNullOrWhiteSpace(friBrkStart)) empLunchInStr = FormatTimeStringTo24Hr(friBrkStart, empLunchInStr);
                        if (!string.IsNullOrWhiteSpace(friBrkEnd)) empLunchOutStr = FormatTimeStringTo24Hr(friBrkEnd, empLunchOutStr);

                        double friWorkMins = (ParseTimeSpan(empOutTimeStr) - ParseTimeSpan(empInTimeStr)).TotalMinutes
                                           - (ParseTimeSpan(empLunchOutStr) - ParseTimeSpan(empLunchInStr)).TotalMinutes;
                        double friWorkHrs = friWorkMins / 60.0;
                        dFridayExtraHrs = friWorkHrs < 8.0 ? (8.0 - friWorkHrs) : 0.0;
                    }
                }

                TimeSpan empInTime = ParseTimeSpan(empInTimeStr);
                TimeSpan empOutTime = ParseTimeSpan(empOutTimeStr);
                TimeSpan empLunchIn = ParseTimeSpan(empLunchInStr);
                TimeSpan empLunchOut = ParseTimeSpan(empLunchOutStr);
                bool hasBreak = empLunchIn != empLunchOut;

                // 4. Fetch Attendance Category Settings (LunchTimeScanning, LateDeduction, LateDeductionAfter, OverTimePaid)
                bool bLunchTimeScanning = false;
                bool bLateDeduction = false;
                int lateDeductionAfter = 0;
                bool bOverTimePaid = false;

                if (attCat > 0)
                {
                    const string catSql = @"SELECT ISNULL(LunchTimeScanning, 0) AS LunchTimeScanning,
                                                   ISNULL(LateDeduction, 0) AS LateDeduction,
                                                   ISNULL(LateDeductionAfter, 0) AS LateDeductionAfter,
                                                   ISNULL(OverTimePaid, 0) AS OverTimePaid
                                            FROM EmployeeAttendanceCatagories WHERE EntryID = @EntryID";
                    var catRes = await db.QueryFirstOrDefaultAsync(catSql, new { EntryID = attCat }, trans);
                    if (catRes != null)
                    {
                        bLunchTimeScanning = Convert.ToBoolean(catRes.LunchTimeScanning);
                        bLateDeduction = Convert.ToBoolean(catRes.LateDeduction);
                        lateDeductionAfter = Convert.ToInt32(catRes.LateDeductionAfter);
                        bOverTimePaid = Convert.ToBoolean(catRes.OverTimePaid);
                    }
                }

                // 5. Minimum debounce TimeDiff from TimeSettings (e.g. 3 minutes)
                int timeDiff = await db.ExecuteScalarAsync<int?>(
                    "SELECT TOP 1 CAST(ISNULL(TimeDiff, 0) AS INT) FROM TimeSettings", transaction: trans) ?? 0;

                // 6. Query existing EmpTimes for this employee & date
                const string existingSql = "SELECT EntryID, InTime, OutTime, ISNULL(OverTime, 0) AS OverTime FROM EmpTimes WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT ORDER BY EntryID";
                var existingEntries = (await db.QueryAsync(existingSql, new { EmpID = resolvedEmpId, DT = attDate }, trans)).AsList();
                int totalEntries = existingEntries.Count;

                // 7. Legacy TakeAtt rule (frmEmpLedger_Biometrics.frm lines 1091-1109):
                // When LunchTimeScanning = False and employee only punches In (morning) and Out (evening > 14:00),
                // auto-insert Break-Out (LunchInTime) & Break-In (LunchOutTime) so evening punch lands on Check-Out (Row 2 OutTime).
                if (allowAutoBreakInjection && !bLunchTimeScanning && hasBreak && totalEntries == 1)
                {
                    var firstRow = existingEntries[0];
                    string firstRowOut = Convert.ToString(firstRow.OutTime) ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(firstRowOut) && (currTime > new TimeSpan(14, 0, 0) || bNextDayOT))
                    {
                        await ProcessPunchInternalAsync(resolvedEmpId, attDate, empLunchInStr, userName, safeComputer, db, trans, allowAutoBreakInjection: false);
                        await ProcessPunchInternalAsync(resolvedEmpId, attDate, empLunchOutStr, userName, safeComputer, db, trans, allowAutoBreakInjection: false);

                        // Reload existing entries after auto-inserting break out & break in
                        existingEntries = (await db.QueryAsync(existingSql, new { EmpID = resolvedEmpId, DT = attDate }, trans)).AsList();
                        totalEntries = existingEntries.Count;
                    }
                }

                // 8. Core Legacy TakeAttendance logic (PayrollFunctions.bas lines 542-832)
                if (totalEntries == 0)
                {
                    double lateHours = 0;
                    double lateMins = (currTime - empInTime).TotalMinutes;
                    if (bDeductLHrs && lateMins > lateDeductionAfter)
                    {
                        lateHours = Math.Round(lateMins / 60.0, 2);
                    }

                    await db.ExecuteAsync("DELETE FROM AttendanceSheet WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT",
                        new { EmpID = resolvedEmpId, DT = attDate }, trans);
                    await db.ExecuteAsync(
                        "INSERT INTO AttendanceSheet (EmpID, DT, Attendance, LateHours, ExtraHrsToDeduct) VALUES (@EmpID, @DT, 1, @LateHours, 0)",
                        new { EmpID = resolvedEmpId, DT = attDate, LateHours = lateHours }, trans);

                    await InsertEmpTimeRowAsync(db, trans, resolvedEmpId, attDate, currTimeStr, "", 0, 0, false, userName, safeComputer);
                    return true;
                }

                var lastEntry = existingEntries[totalEntries - 1];
                int lastEntryId = Convert.ToInt32(lastEntry.EntryID);
                string lastInStr = FormatTimeStringTo24Hr(Convert.ToString(lastEntry.InTime), "08:00");
                string lastOutRaw = Convert.ToString(lastEntry.OutTime) ?? string.Empty;
                bool lastIsOpen = string.IsNullOrWhiteSpace(lastOutRaw);
                TimeSpan lastInTime = ParseTimeSpan(lastInStr);
                int iMinutes = lateDeductionAfter + 1;

                if (totalEntries < 3)
                {
                    if (lastIsOpen)
                    {
                        double extraHrs = 0;
                        double extraDeds = 0;
                        double dTotalHrs = 0;
                        double hrsMins = 0;

                        if (totalEntries == 1 && hasBreak)
                        {
                            // Row 1 OutTime = Break-Out
                            dTotalHrs = (empLunchIn - empInTime).TotalMinutes / 60.0;
                            double inDiff = (lastInTime - empInTime).TotalMinutes;
                            if (inDiff > 0 && inDiff < iMinutes)
                                extraHrs = inDiff / 60.0;
                            else if (inDiff < 0)
                                extraDeds += (empInTime - lastInTime).TotalMinutes / 60.0;

                            if (inDiff > iMinutes)
                                extraHrs = Math.Round((iMinutes - 1) / 60.0);

                            TimeSpan outCheck = currTime > empOutTime ? empOutTime : currTime;
                            if (currTime > empLunchIn.Add(TimeSpan.FromMinutes(-6)))
                            {
                                if (lastInTime > empLunchIn)
                                {
                                    hrsMins = lastInTime > empLunchOut
                                        ? (outCheck - lastInTime).TotalMinutes
                                        : (outCheck - empLunchOut).TotalMinutes;
                                }
                                else
                                {
                                    hrsMins = (empLunchIn - lastInTime).TotalMinutes;
                                }
                            }
                            else
                            {
                                hrsMins = (currTime - lastInTime).TotalMinutes;
                            }
                        }
                        else
                        {
                            // Row 2 OutTime = Check-Out (or Row 1 OutTime when LunchIn == LunchOut)
                            if ((currTime > empOutTime && bOverTimePaid) || bNextDayOT)
                            {
                                double otMins = bNextDayOT
                                    ? (attDate.AddDays(1).Add(currTime) - attDate.Add(empOutTime)).TotalMinutes
                                    : (currTime - empOutTime).TotalMinutes;
                                double otHrs = Math.Round(Math.Max(0, otMins / 60.0), 2);

                                await InsertEmpTimeRowAsync(db, trans, resolvedEmpId, attDate, empOutTimeStr, currTimeStr, otHrs, otHrs, isOverTime: true, userName, safeComputer);
                                currTime = empOutTime;
                                currTimeStr = empOutTimeStr;
                            }

                            dTotalHrs = hasBreak
                                ? (empOutTime - empLunchOut).TotalMinutes / 60.0
                                : (empOutTime - empInTime).TotalMinutes / 60.0;

                            if (attDate.DayOfWeek == DayOfWeek.Friday)
                            {
                                extraHrs = dFridayExtraHrs;
                            }

                            if (!hasBreak)
                            {
                                double inDiff = (lastInTime - empInTime).TotalMinutes;
                                if (inDiff > 0 && inDiff < iMinutes)
                                    extraHrs = inDiff / 60.0;
                            }
                            else
                            {
                                double brkInDiff = (lastInTime - empLunchOut).TotalMinutes;
                                if (brkInDiff > 0 && brkInDiff < 6)
                                    extraHrs += brkInDiff / 60.0;
                                else if (brkInDiff < 0)
                                    extraDeds = (empLunchOut - lastInTime).TotalMinutes / 60.0;
                            }

                            TimeSpan effectiveOut = currTime > empOutTime ? empOutTime : currTime;
                            hrsMins = (effectiveOut - lastInTime).TotalMinutes;
                        }

                        // Minimum TimeDiff debounce (skip duplicate tap within TimeDiff minutes)
                        if (hrsMins < timeDiff) return true;

                        double hrs = Math.Round(hrsMins / 60.0, 2);
                        double payableHrs = bLateDeduction
                            ? Math.Round(hrs + extraHrs - extraDeds, 2)
                            : Math.Round(dTotalHrs + extraHrs, 2);

                        const string updateSql = "UPDATE EmpTimes SET OutTime = @OutTime, Hrs = @Hrs, PayableHrs = @PayableHrs, UserName = @UserName, ComputerName = @ComputerName WHERE EntryID = @EntryID";
                        await db.ExecuteAsync(updateSql, new
                        {
                            OutTime = currTimeStr,
                            Hrs = hrs,
                            PayableHrs = payableHrs,
                            UserName = userName,
                            ComputerName = safeComputer,
                            EntryID = lastEntryId
                        }, trans);
                        return true;
                    }
                    else
                    {
                        // Last entry is closed — check debounce before opening next entry
                        TimeSpan lastOutTime = ParseTimeSpan(FormatTimeStringTo24Hr(lastOutRaw, "13:00"));
                        if (totalEntries != 2 && (currTime - lastOutTime).TotalMinutes < timeDiff)
                            return true;

                        if (totalEntries == 1)
                        {
                            // Open Row 2 (Break-In)
                            await InsertEmpTimeRowAsync(db, trans, resolvedEmpId, attDate, currTimeStr, "", 0, 0, isOverTime: false, userName, safeComputer);
                            return true;
                        }
                    }
                }

                // TotalEntries >= 2 (and either Row 2 is closed or Row 3+ exists) => OverTime handling
                if (!bOverTimePaid) return true;

                if (!lastIsOpen)
                {
                    // Debounce duplicate tap right after closing Row 2 / OT row (e.g. 18:03 followed by 18:03)
                    TimeSpan lastOutTime = ParseTimeSpan(FormatTimeStringTo24Hr(lastOutRaw, "17:00"));
                    if (Math.Abs((currTime - lastOutTime).TotalMinutes) < timeDiff)
                        return true;

                    // Open a new OT row
                    await InsertEmpTimeRowAsync(db, trans, resolvedEmpId, attDate, currTimeStr, "", 0, 0, isOverTime: true, userName, safeComputer);
                }
                else
                {
                    // Close the open OT row
                    double otMins = (currTime - lastInTime).TotalMinutes;
                    if (otMins < timeDiff) return true;

                    double otHrs = Math.Round(otMins / 60.0, 2);
                    if (otHrs > 5) otHrs = 6; // Matches legacy PayrollFunctions.bas line 804-806

                    const string updateOtSql = "UPDATE EmpTimes SET OutTime = @OutTime, Hrs = @Hrs, PayableHrs = @PayableHrs, UserName = @UserName, ComputerName = @ComputerName WHERE EntryID = @EntryID";
                    await db.ExecuteAsync(updateOtSql, new
                    {
                        OutTime = currTimeStr,
                        Hrs = otHrs,
                        PayableHrs = otHrs,
                        UserName = userName,
                        ComputerName = safeComputer,
                        EntryID = lastEntryId
                    }, trans);
                }

                return true;
            }
            finally
            {
                if (isLocalConn && db != null)
                {
                    db.Dispose();
                }
            }
        }

        private static TimeSpan ParseTimeSpan(string timeStr)
        {
            if (TimeSpan.TryParse(timeStr, CultureInfo.InvariantCulture, out TimeSpan ts))
                return ts;
            if (DateTime.TryParse(timeStr, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dt))
                return dt.TimeOfDay;
            return TimeSpan.Zero;
        }

        public async Task<int> ReCalculateAttendanceAsync(DateTime dateFrom, DateTime dateTo, string deptId, string empId)
        {
            DateTime dtFrom = dateFrom.Date;
            DateTime dtTo = dateTo.Date;

            string sql = @"
                SELECT EmpID, DT, DeptID,
                       FirstInTime, FirstOutTime,
                       SecondInTime, SecondOutTime,
                       LunchInTime, LunchOutTime,
                       OTInTime, OTOutTime, OTHrs
                FROM VEmpTimes2
                WHERE CAST(DT AS DATE) BETWEEN @DateFrom AND @DateTo";

            if (!string.IsNullOrWhiteSpace(deptId) && deptId != "0")
            {
                sql += " AND DeptID = @DeptID";
            }
            if (!string.IsNullOrWhiteSpace(empId) && empId != "0")
            {
                sql += " AND EmpID = @EmpID";
            }
            sql += " ORDER BY EmpID, DT";

            using (var db = new SqlConnection(_connectionString))
            {
                await db.OpenAsync();
                var records = (await db.QueryAsync(sql, new { DateFrom = dtFrom, DateTo = dtTo, DeptID = deptId, EmpID = empId })).AsList();

                int count = 0;
                foreach (var r in records)
                {
                    string curEmpId = Convert.ToString(r.EmpID) ?? string.Empty;
                    DateTime myDT = Convert.ToDateTime(r.DT).Date;

                    string firstIn = r.FirstInTime != null ? Convert.ToString(r.FirstInTime) : "";
                    string firstOut = r.FirstOutTime != null ? Convert.ToString(r.FirstOutTime) : "";
                    string secondIn = r.SecondInTime != null ? Convert.ToString(r.SecondInTime) : "";
                    string secondOut = r.SecondOutTime != null ? Convert.ToString(r.SecondOutTime) : "";
                    string otIn = r.OTInTime != null ? Convert.ToString(r.OTInTime) : "";
                    string otOut = r.OTOutTime != null ? Convert.ToString(r.OTOutTime) : "";
                    string lunchIn = r.LunchInTime != null ? Convert.ToString(r.LunchInTime) : "";
                    string lunchOut = r.LunchOutTime != null ? Convert.ToString(r.LunchOutTime) : "";
                    double dOTHrs = r.OTHrs != null ? Convert.ToDouble(r.OTHrs) : 0;

                    if (!string.IsNullOrEmpty(lunchIn) && lunchIn == lunchOut)
                    {
                        if (!string.IsNullOrWhiteSpace(secondOut))
                        {
                            firstOut = secondOut;
                        }
                    }

                    using (var trans = db.BeginTransaction())
                    {
                        try
                        {
                            string delTimesSql = "DELETE FROM EmpTimes WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT";
                            await db.ExecuteAsync(delTimesSql, new { EmpID = curEmpId, DT = myDT }, trans);

                            if (!string.IsNullOrWhiteSpace(firstIn))
                                await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(firstIn, "08:00"), "System", "127.0.0.1", db, trans);

                            if (!string.IsNullOrWhiteSpace(firstOut))
                                await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(firstOut, "13:00"), "System", "127.0.0.1", db, trans);

                            if (!string.IsNullOrWhiteSpace(secondIn))
                                await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(secondIn, "14:00"), "System", "127.0.0.1", db, trans);

                            if (!string.IsNullOrWhiteSpace(otOut))
                            {
                                if (TimeOnly.TryParse(otOut, out TimeOnly otOutTime) && otOutTime < new TimeOnly(7, 0) && dOTHrs > 3)
                                {
                                    await ProcessPunchAsync(curEmpId, myDT.AddDays(1), FormatTimeStringTo24Hr(otOut, "20:00"), "System", "127.0.0.1", db, trans);
                                }
                                else
                                {
                                    await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(otOut, "20:00"), "System", "127.0.0.1", db, trans);
                                }
                            }
                            else
                            {
                                if (!string.IsNullOrWhiteSpace(secondOut))
                                    await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(secondOut, "17:00"), "System", "127.0.0.1", db, trans);

                                if (!string.IsNullOrWhiteSpace(otIn))
                                    await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(otIn, "17:30"), "System", "127.0.0.1", db, trans);

                                if (!string.IsNullOrWhiteSpace(otOut))
                                    await ProcessPunchAsync(curEmpId, myDT, FormatTimeStringTo24Hr(otOut, "20:00"), "System", "127.0.0.1", db, trans);
                            }

                            trans.Commit();
                            count++;
                        }
                        catch
                        {
                            trans.Rollback();
                            throw;
                        }
                    }
                }

                return count;
            }
        }

        private async Task InsertEmpTimeRowAsync(IDbConnection db, IDbTransaction? trans, string empId, DateTime date, string inTimeStr, string outTimeStr, double hrs, double payableHrs, bool isOverTime, string userName, string computerName, bool manualEntry = false)
        {
            string sql = @"
                INSERT INTO EmpTimes (EmpID, DT, InTime, OutTime, Hrs, PayableHrs, ManualEntry, UserName, ComputerName, EntryDT, OverTime)
                VALUES (@EmpID, @DT, @InTime, @OutTime, @Hrs, @PayableHrs, @ManualEntry, @UserName, @ComputerName, GETDATE(), @OverTime)";

            await db.ExecuteAsync(sql, new
            {
                EmpID = empId,
                DT = date,
                InTime = inTimeStr,
                OutTime = outTimeStr,
                Hrs = hrs,
                PayableHrs = payableHrs,
                ManualEntry = manualEntry ? 1 : 0,
                UserName = userName,
                ComputerName = string.IsNullOrWhiteSpace(computerName) ? "Unknown" : computerName,
                OverTime = isOverTime ? 1 : 0
            }, trans);
        }

        private string FormatTimeStringTo24Hr(string timeStr, string defaultVal)
        {
            if (string.IsNullOrWhiteSpace(timeStr)) return defaultVal;
            if (DateTime.TryParse(timeStr, out DateTime dt))
            {
                return dt.ToString("HH:mm", CultureInfo.InvariantCulture);
            }
            if (TimeSpan.TryParse(timeStr, out TimeSpan ts))
            {
                return DateTime.Today.Add(ts).ToString("HH:mm", CultureInfo.InvariantCulture);
            }
            return defaultVal;
        }

        private DateTime ParseTimeString(string timeStr, DateTime baseDate)
        {
            if (DateTime.TryParse(timeStr, out DateTime parsed))
            {
                return baseDate.Date.Add(parsed.TimeOfDay);
            }
            if (TimeSpan.TryParse(timeStr, out TimeSpan ts))
            {
                return baseDate.Date.Add(ts);
            }
            return baseDate.Date;
        }
        public async Task<int> AutoGenerateAttendanceAsync(string deptId, string empId, DateTime dateFrom, DateTime dateTo)
        {
            DateTime dtFrom = dateFrom.Date;
            DateTime dtTo = dateTo.Date;

            string empCond = " WHERE ISNULL(Employees.Active, 1) = 1";
            if (!string.IsNullOrWhiteSpace(empId) && empId != "0")
            {
                empCond += " AND Employees.EmpID = @EmpID";
            }
            else if (!string.IsNullOrWhiteSpace(deptId) && deptId != "0")
            {
                empCond += " AND Employees.DeptID = @DeptID";
            }

            string sql = $@"
                SELECT Employees.EmpID,
                       ISNULL(VEmpSettings.LunchInTime, '13:00') AS LunchInTime,
                       ISNULL(VEmpSettings.LunchOutTime, '14:00') AS LunchOutTime,
                       ISNULL(VEmpSettings.FridayBreakStartTime, '12:30') AS FridayBreakStartTime,
                       ISNULL(VEmpSettings.FridayBreakEndTime, '14:00') AS FridayBreakEndTime,
                       ISNULL(VEmpSettings.EnterTime, '08:00') AS EnterTime,
                       ISNULL(VEmpSettings.ExitTime, '17:00') AS ExitTime
                FROM Employees
                LEFT JOIN VEmpSettings ON Employees.EmpID = VEmpSettings.EmpID
                {empCond}";

            using (var db = new SqlConnection(_connectionString))
            {
                await db.OpenAsync();
                var empList = (await db.QueryAsync(sql, new { DeptID = deptId, EmpID = empId })).AsList();

                int generatedCount = 0;
                Random rand = new Random();

                foreach (var emp in empList)
                {
                    string curEmpId = Convert.ToString(emp.EmpID) ?? string.Empty;
                    string enterTime = FormatTimeStringTo24Hr(Convert.ToString(emp.EnterTime), "08:00");
                    string exitTime = FormatTimeStringTo24Hr(Convert.ToString(emp.ExitTime), "17:00");
                    string lunchIn = FormatTimeStringTo24Hr(Convert.ToString(emp.LunchInTime), "13:00");
                    string lunchOut = FormatTimeStringTo24Hr(Convert.ToString(emp.LunchOutTime), "14:00");
                    string friLunchIn = FormatTimeStringTo24Hr(Convert.ToString(emp.FridayBreakStartTime), "12:30");
                    string friLunchOut = FormatTimeStringTo24Hr(Convert.ToString(emp.FridayBreakEndTime), "14:00");

                    for (DateTime myDT = dtFrom; myDT <= dtTo; myDT = myDT.AddDays(1))
                    {
                        if (myDT.DayOfWeek == DayOfWeek.Sunday) continue;

                        int holCount = await db.ExecuteScalarAsync<int>("SELECT COUNT(1) FROM Holidays WHERE CAST(DT AS DATE) = @DT", new { DT = myDT });
                        if (holCount > 0) continue;

                        int attCount = await db.ExecuteScalarAsync<int>("SELECT COUNT(1) FROM AttendanceSheet WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT", new { EmpID = curEmpId, DT = myDT });
                        if (attCount > 0) continue;

                        using (var trans = db.BeginTransaction())
                        {
                            try
                            {
                                await db.ExecuteAsync("DELETE FROM AttendanceSheet WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT", new { EmpID = curEmpId, DT = myDT }, trans);
                                await db.ExecuteAsync("DELETE FROM EmpTimes WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT", new { EmpID = curEmpId, DT = myDT }, trans);
                                await db.ExecuteAsync("DELETE FROM Leaves WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT", new { EmpID = curEmpId, DT = myDT }, trans);

                                int randMinsIn = rand.Next(0, 10);
                                DateTime dtEnter = ParseTimeString(enterTime, myDT).AddMinutes(-randMinsIn);
                                string strInTime = dtEnter.ToString("HH:mm", CultureInfo.InvariantCulture);

                                await ProcessPunchAsync(curEmpId, myDT, strInTime, "System", "127.0.0.1", db, trans);

                                bool isFriday = myDT.DayOfWeek == DayOfWeek.Friday;
                                string lIn = isFriday ? friLunchIn : lunchIn;
                                string lOut = isFriday ? friLunchOut : lunchOut;

                                if (lIn != lOut)
                                {
                                    await ProcessPunchAsync(curEmpId, myDT, lIn, "System", "127.0.0.1", db, trans);
                                    await ProcessPunchAsync(curEmpId, myDT, lOut, "System", "127.0.0.1", db, trans);
                                }

                                int randMinsOut = rand.Next(0, 6);
                                DateTime dtExit = ParseTimeString(exitTime, myDT).AddMinutes(randMinsOut);
                                string strOutTime = dtExit.ToString("HH:mm", CultureInfo.InvariantCulture);

                                await ProcessPunchAsync(curEmpId, myDT, strOutTime, "System", "127.0.0.1", db, trans);

                                trans.Commit();
                                generatedCount++;
                            }
                            catch
                            {
                                trans.Rollback();
                                throw;
                            }
                        }
                    }
                }

                return generatedCount;
            }
        }

        public async Task<int> CompleteMissingAttendanceAsync(string deptId, string empId, DateTime dateFrom, DateTime dateTo)
        {
            DateTime dtFrom = dateFrom.Date;
            DateTime dtTo = dateTo.Date;

            string empCond = " WHERE ISNULL(Employees.Active, 1) = 1";
            if (!string.IsNullOrWhiteSpace(empId) && empId != "0")
            {
                empCond += " AND Employees.EmpID = @EmpID";
            }
            else if (!string.IsNullOrWhiteSpace(deptId) && deptId != "0")
            {
                empCond += " AND Employees.DeptID = @DeptID";
            }

            string sql = $@"
                SELECT Employees.EmpID,
                       ISNULL(VEmpSettings.LunchInTime, '13:00') AS LunchInTime,
                       ISNULL(VEmpSettings.LunchOutTime, '14:00') AS LunchOutTime,
                       ISNULL(VEmpSettings.FridayBreakStartTime, '12:30') AS FridayBreakStartTime,
                       ISNULL(VEmpSettings.FridayBreakEndTime, '14:00') AS FridayBreakEndTime,
                       ISNULL(VEmpSettings.EnterTime, '08:00') AS EnterTime,
                       ISNULL(VEmpSettings.ExitTime, '17:00') AS ExitTime,
                       T1.DT, T1.FirstInTime
                FROM Employees
                LEFT JOIN VEmpSettings ON Employees.EmpID = VEmpSettings.EmpID
                INNER JOIN (
                    SELECT EmpID, DT, FirstInTime, FirstOutTime, SecondInTime, SecondOutTime
                    FROM VEmpTimes2
                    WHERE CAST(DT AS DATE) BETWEEN @DateFrom AND @DateTo
                      AND (FirstOutTime IS NULL OR SecondInTime IS NULL OR SecondOutTime IS NULL)
                ) T1 ON Employees.EmpID = T1.EmpID
                {empCond}
                ORDER BY Employees.EmpID, T1.DT";

            using (var db = new SqlConnection(_connectionString))
            {
                await db.OpenAsync();
                var records = (await db.QueryAsync(sql, new { DateFrom = dtFrom, DateTo = dtTo, DeptID = deptId, EmpID = empId })).AsList();

                int count = 0;
                Random rand = new Random();

                foreach (var r in records)
                {
                    string curEmpId = Convert.ToString(r.EmpID) ?? string.Empty;
                    DateTime myDT = Convert.ToDateTime(r.DT).Date;
                    string firstIn = r.FirstInTime != null ? FormatTimeStringTo24Hr(Convert.ToString(r.FirstInTime), "08:00") : "08:00";
                    string exitTime = FormatTimeStringTo24Hr(Convert.ToString(r.ExitTime), "17:00");
                    string lunchIn = FormatTimeStringTo24Hr(Convert.ToString(r.LunchInTime), "13:00");
                    string lunchOut = FormatTimeStringTo24Hr(Convert.ToString(r.LunchOutTime), "14:00");
                    string friLunchIn = FormatTimeStringTo24Hr(Convert.ToString(r.FridayBreakStartTime), "12:30");
                    string friLunchOut = FormatTimeStringTo24Hr(Convert.ToString(r.FridayBreakEndTime), "14:00");

                    using (var trans = db.BeginTransaction())
                    {
                        try
                        {
                            await db.ExecuteAsync("DELETE FROM AttendanceSheet WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT", new { EmpID = curEmpId, DT = myDT }, trans);
                            await db.ExecuteAsync("DELETE FROM EmpTimes WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @DT", new { EmpID = curEmpId, DT = myDT }, trans);

                            await ProcessPunchAsync(curEmpId, myDT, firstIn, "System", "127.0.0.1", db, trans);

                            bool isFriday = myDT.DayOfWeek == DayOfWeek.Friday;
                            string lIn = isFriday ? friLunchIn : lunchIn;
                            string lOut = isFriday ? friLunchOut : lunchOut;

                            if (lIn != lOut)
                            {
                                await ProcessPunchAsync(curEmpId, myDT, lIn, "System", "127.0.0.1", db, trans);
                                await ProcessPunchAsync(curEmpId, myDT, lOut, "System", "127.0.0.1", db, trans);
                            }

                            int randMinsOut = rand.Next(0, 6);
                            DateTime dtExit = ParseTimeString(exitTime, myDT).AddMinutes(randMinsOut);
                            string strOutTime = dtExit.ToString("HH:mm", CultureInfo.InvariantCulture);

                            await ProcessPunchAsync(curEmpId, myDT, strOutTime, "System", "127.0.0.1", db, trans);

                            trans.Commit();
                            count++;
                        }
                        catch
                        {
                            trans.Rollback();
                            throw;
                        }
                    }
                }

                return count;
            }
        }
    }
}
