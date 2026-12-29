using Dapper;
using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Payroll
{
    public class SalarySheetDataAccess : ISalarySheetDataAccess
    {
        private readonly string _connectionString;
        private readonly IVouchersDataAccess _vouchersDataAccess;

        private enum SalarySheetProfile
        {
            Default,  // MedKind & new clients (current calculation + universal bug fixes)
            Metro,    // Legacy Metro (frmSalarySheet.frm)
            Wrangler, // Legacy Wrangler (frmSalarySheet - Wrangler.frm)
            Tecno,    // Legacy Tecno (frmSalarySheet - Tecno.frm)
            ARI       // Legacy ARI (frmSalarySheet - ARI.frm)
        }

        public SalarySheetDataAccess(IConfiguration config, IVouchersDataAccess vouchersDataAccess)
        {
            _connectionString = config.GetConnectionString("DefaultConnection");
            _vouchersDataAccess = vouchersDataAccess;
        }

        private static async Task<SalarySheetProfile> GetSalarySheetProfileAsync(IDbConnection db, IDbTransaction? trans = null)
        {
            try
            {
                string? val = await db.ExecuteScalarAsync<string?>(
                    "SELECT TOP 1 DataValue FROM GeneralData WHERE DataName = 'SalarySheet_Profile'",
                    transaction: trans);
                if (!string.IsNullOrWhiteSpace(val))
                {
                    return val.Trim().ToLowerInvariant() switch
                    {
                        "metro" => SalarySheetProfile.Metro,
                        "wrangler" => SalarySheetProfile.Wrangler,
                        "tecno" => SalarySheetProfile.Tecno,
                        "ari" => SalarySheetProfile.ARI,
                        _ => SalarySheetProfile.Default
                    };
                }
            }
            catch
            {
                // Fallback safely to Default if GeneralData doesn't have the setting yet
            }
            return SalarySheetProfile.Default;
        }

        private static decimal RoundToMultiple(decimal value, decimal multiple)
        {
            if (multiple <= 1m) return Math.Round(value, 0);
            return Math.Round(value / multiple, 0) * multiple;
        }

        public async Task<bool> IsSalarySheetFinalizedAsync(int year, int month, bool isExternal)
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            const string sql = @"
                SELECT COUNT(*)
                FROM MonthlySalaries
                WHERE MONTH(DT) = @Month AND YEAR(DT) = @Year AND IsForSA = @IsForSA";

            int count = await db.ExecuteScalarAsync<int>(sql, new
            {
                Month   = month,
                Year    = year,
                IsForSA = isExternal ? 1 : 0
            });

            return count > 0;
        }

        public async Task<List<SalarySheetRowModel>> GetFinalizedSalarySheetAsync(SalarySheetFilterDto filter)
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            string sql = @"
                SELECT
                    v.EmpID,
                    ISNULL(e.Name, v.EmpID) AS EmpName,
                    v.DeptID,
                    ISNULL(d.Name, v.DeptID) AS DeptName,
                    e.Designation,
                    ISNULL(v.BSal, 0) AS BasicSalary,
                    ISNULL(v.Rate, 0) AS DailyRate,
                    ISNULL(v.TotalMonthHrs, 0) AS MonthDays,
                    ISNULL(v.presentDays, 0) AS PresentDays,
                    ISNULL(v.ADays, 0) / @HrsMultiple AS AbsentDays,
                    ISNULL(v.Leaves, 0) / @HrsMultiple AS LeaveDays,
                    ISNULL(v.SDays, 0) / @HrsMultiple AS EarnedDays,
                    ISNULL(v.SAmt, 0) AS EarnedSalary,
                    -- Legacy stores OT/Late hours as 'HH:MM' strings (MinsToTime), e.g. '29:09', '-02:-32'
                    CASE
                        WHEN ISNUMERIC(v.OHrs) = 1 THEN CAST(v.OHrs AS float)
                        WHEN CHARINDEX(':', v.OHrs) > 0 THEN
                            (CASE WHEN LEFT(v.OHrs, 1) = '-' THEN -1.0 ELSE 1.0 END) *
                            (ABS(CAST(LEFT(v.OHrs, CHARINDEX(':', v.OHrs) - 1) AS float)) +
                             ABS(CAST(SUBSTRING(v.OHrs, CHARINDEX(':', v.OHrs) + 1, 10) AS float)) / 60.0)
                        ELSE 0
                    END AS OTHours,
                    ISNULL(v.OAmt, 0) AS OTAmount,
                    ISNULL(v.AAllowAmt, 0) AS Allowances,
                    CASE
                        WHEN ISNUMERIC(v.lHrs) = 1 THEN CAST(v.lHrs AS float)
                        WHEN CHARINDEX(':', v.lHrs) > 0 THEN
                            (CASE WHEN LEFT(v.lHrs, 1) = '-' THEN -1.0 ELSE 1.0 END) *
                            (ABS(CAST(LEFT(v.lHrs, CHARINDEX(':', v.lHrs) - 1) AS float)) +
                             ABS(CAST(SUBSTRING(v.lHrs, CHARINDEX(':', v.lHrs) + 1, 10) AS float)) / 60.0)
                        ELSE 0
                    END AS ShortHours,
                    -- Legacy splits late (LAmt) and short (ShortHrsAmt) amounts; grid shows them combined
                    ISNULL(v.lAmt, 0) + ISNULL(v.ShortHrsAmt, 0) AS ShortHoursDeduction,
                    ISNULL(v.total, 0) AS GrossEarnings,
                    ISNULL(v.Tax, 0) AS TaxDeduction,
                    ISNULL(v.NetTtl, 0) AS NetEarnings,
                    ISNULL(v.ShortTerm, 0) AS ShortTermAdvanceDeduction,
                    ISNULL(v.LongTerm, 0) AS LongTermLoanDeduction,
                    ISNULL(v.AdvSal, 0) AS AdvSalaryPaid,
                    ISNULL(v.UnionFund, 0) AS UnionFundDeduction,
                    ISNULL(v.Fine, 0) AS FineDeduction,
                    ISNULL(v.EOBI, 0) AS EOBIDeduction,
                    ISNULL(v.GPHrsAmt, 0) AS GPHrsDeduction,
                    ISNULL(v.Balance, 0) AS NetPayable,
                    ISNULL(v.Salary_Paid, 0) AS IsPaid,
                    ISNULL(v.PrevLTLoan, 0) AS PrevLTLoanBalance,
                    1 AS IsFinalized
                FROM VMonthlySalaries v
                LEFT JOIN Employees e ON v.EmpID = e.EmpID
                LEFT JOIN Departments d ON v.DeptID = d.DeptID
                WHERE MONTH(v.DT) = @Month AND YEAR(v.DT) = @Year AND v.IsForSA = @IsForSA";

            var parameters = new DynamicParameters();
            parameters.Add("Month", filter.Month);
            parameters.Add("Year", filter.Year);
            parameters.Add("IsForSA", filter.IsExternal ? 1 : 0);
            // Legacy stores ADays/Leaves/SDays in hours on the external sheet (HrsMultiple = 8)
            parameters.Add("HrsMultiple", filter.IsExternal ? 8 : 1);

            if (!string.IsNullOrEmpty(filter.DeptID) && filter.DeptID != "0")
            {
                sql += " AND v.DeptID = @DeptID";
                parameters.Add("DeptID", filter.DeptID);
            }

            if (!string.IsNullOrEmpty(filter.EmpID) && filter.EmpID != "0")
            {
                sql += " AND v.EmpID = @EmpID";
                parameters.Add("EmpID", filter.EmpID);
            }

            sql += " ORDER BY v.DeptID, v.EmpID ASC";

            var result = await db.QueryAsync<SalarySheetRowModel>(sql, parameters, commandTimeout: 180);
            return result.ToList();
        }

        public async Task<List<SalarySheetRowModel>> GetUnfinalizedSalarySheetAsync(SalarySheetFilterDto filter)
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            // Load client calculation profile from GeneralData ('Default', 'Metro', 'Wrangler', 'Tecno')
            SalarySheetProfile profile = await GetSalarySheetProfileAsync(db);

            // Fetch department name map to ensure DeptName is never blank
            const string deptSql = "SELECT DeptID, Name FROM Departments";
            var deptMap = (await db.QueryAsync<(string DeptID, string Name)>(deptSql, commandTimeout: 180))
                .ToDictionary(x => x.DeptID, x => x.Name, StringComparer.OrdinalIgnoreCase);

            DateTime targetDate = new DateTime(filter.Year, filter.Month, DateTime.DaysInMonth(filter.Year, filter.Month));

            string spName = (filter.DeptID != "0" && filter.EmpID == "0") ? "VAdvanceSalaryDeptwise" : "VAdvanceSalary";

            var parameters = new DynamicParameters();
            parameters.Add("@ParDate", targetDate);

            if (spName == "VAdvanceSalaryDeptwise")
            {
                parameters.Add("@DeptID", filter.DeptID);
            }
            else
            {
                parameters.Add("@EmpID", filter.EmpID == "0" ? "%" : filter.EmpID);
            }

            var rawRows = await db.QueryAsync<dynamic>(spName, parameters, commandType: CommandType.StoredProcedure, commandTimeout: 180);

            int monthDays = DateTime.DaysInMonth(filter.Year, filter.Month);
            DateTime monthStart = new DateTime(filter.Year, filter.Month, 1);

            // Pre-load all holiday days for this month in 1 query (eliminates per-employee DB round-trips)
            var monthHolidayDays = (await db.QueryAsync<int>(
                "SELECT DAY(DT) FROM Holidays WHERE DT >= @MonthStart AND DT <= @MonthEnd",
                new { MonthStart = monthStart, MonthEnd = targetDate },
                commandTimeout: 60)).ToList();

            // Metro profile: load Time Deduction (LateDeduction) flag per employee so short/late hours are not deducted when OFF
            var lateDeductionMap = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            if (profile == SalarySheetProfile.Metro)
            {
                const string lateDedSql = "SELECT EmpID, ISNULL(LateDeduction, 0) AS LateDeduction FROM VEmpSettings";
                var lateDedRows = await db.QueryAsync<(string EmpID, bool LateDeduction)>(lateDedSql, commandTimeout: 60);
                foreach (var item in lateDedRows)
                {
                    lateDeductionMap[item.EmpID] = item.LateDeduction;
                }
            }

            List<SalarySheetRowModel> list = new List<SalarySheetRowModel>();

            foreach (var r in rawRows)
            {
                var dict = (IDictionary<string, object>)r;

                string empId       = GetStringValue(dict, "EmpID", "EMPID");
                string empName     = GetStringValue(dict, "Name", "EmpName", "EMP_NAME", "EmployeeName");
                string deptId      = GetStringValue(dict, "DeptID", "DEPTID", "Dept_ID");
                string deptName    = GetStringValue(dict, "DeptName", "Department", "DEPTNAME", "Dept_Name");
                string designation = GetStringValue(dict, "Designation", "DESIGNATION");

                if (string.IsNullOrEmpty(deptName) && !string.IsNullOrEmpty(deptId) && deptMap.ContainsKey(deptId))
                {
                    deptName = deptMap[deptId];
                }

                // Legacy (frmSalarySheet.frm) computes Holidays in form code — the SP does NOT return it:
                // Sundays up to TotalSalDays + Holidays-table entries.
                // (Legacy's Sunday-absents adjustment is effectively always 0, so it is not ported.)
                DateTime? joinDate       = GetDateValue(dict, "JoinDate");
                DateTime? discontinuedOn = GetDateValue(dict, "DiscontinuedOn");

                int totalSalDays = monthDays;
                if (discontinuedOn.HasValue && discontinuedOn.Value.Year == filter.Year
                    && discontinuedOn.Value.Month == filter.Month && discontinuedOn.Value <= targetDate)
                {
                    totalSalDays = discontinuedOn.Value.Day;
                }

                bool joinedThisMonth = joinDate.HasValue
                    && joinDate.Value.Year == filter.Year && joinDate.Value.Month == filter.Month;

                int holidayStartDay = joinedThisMonth ? joinDate.Value.Day : 1;
                int holidayEndDay   = joinedThisMonth ? monthDays : totalSalDays;
                int holidayCount    = monthHolidayDays.Count(d => d >= holidayStartDay && d <= holidayEndDay);

                int totalSundays = TotalSundays(filter.Year, filter.Month, totalSalDays,
                    joinedThisMonth ? joinDate.Value.Day : 1);
                double holidays = totalSundays + holidayCount;
                int netMonthDays = Math.Max(1, monthDays - totalSundays);
                int daysToExclude = joinedThisMonth ? joinDate.Value.Day - 1 : 0;

                decimal basicSal = GetDecimalValue(dict, "StartingSalary", "BSal", "BasicSalary", "Salary");
                decimal calcDailyRate = profile == SalarySheetProfile.Default
                    ? basicSal / 30.0m
                    : basicSal / (decimal)monthDays;
                decimal dailyRate  = Math.Round(calcDailyRate, 2);
                decimal hourlyRate = profile == SalarySheetProfile.Default
                    ? dailyRate / 8.0m
                    : calcDailyRate / 8.0m;

                double presentDays      = GetDoubleValue(dict, "presentDays", "PresentDays", "Presents");
                double absAllowed       = GetDoubleValue(dict, "AbsAllowed", "AbsentAllowed");
                double leaves           = GetDoubleValue(dict, "Leaves", "TotalLeaves", "LeaveDays");
                double approvedLeaves   = GetDoubleValue(dict, "ApprovedLeaves");
                double wpLeaves         = GetDoubleValue(dict, "WPLeaves", "WithoutPayLeaves");
                double halfLeaves       = GetDoubleValue(dict, "HalfLeaves");
                double sickLeaves       = GetDoubleValue(dict, "SickLeaves", "SL");
                int empType             = (int)GetDoubleValue(dict, "Emp_Type", "EmpType");

                // Legacy: internal sheet counts APPROVED leaves only; external sheet counts all leaves.
                double leavesForCalc = filter.IsExternal ? leaves : approvedLeaves;

                double dPresentDays = presentDays + holidays + leavesForCalc - wpLeaves - halfLeaves;
                double dAbsentDays  = profile == SalarySheetProfile.Wrangler
                    ? netMonthDays - dPresentDays
                    : monthDays - dPresentDays;

                double dAbsDaysForSalCalc = dAbsentDays;
                bool deductionSpecialAbsents = GetBoolValue(dict, "DeductionSpecialAbsents");
                double spAbsentDays          = GetDoubleValue(dict, "SPAbsentDays", "SpecialAbsentDays");

                if (deductionSpecialAbsents)
                {
                    dPresentDays       -= spAbsentDays;
                    dAbsDaysForSalCalc += spAbsentDays;
                }
                if (profile == SalarySheetProfile.Wrangler && dPresentDays < 0)
                {
                    dPresentDays = 0;
                }

                bool payFullSalary = GetBoolValue(dict, "Pay_Full_Salary", "PayFullSalary");

                double otHrs  = GetDoubleValue(dict, "OverTimeHours", "OHrs", "OTHours");
                double otRate = GetDoubleValue(dict, "OTRate", "OverTimeRate");
                if (otRate == 0) otRate = 1.3333;

                double lateComingHrs      = GetDoubleValue(dict, "LateComingHrs", "lHrs", "LateHrs");
                double lateComingAdjusted = GetDoubleValue(dict, "LateComingHrs_Adjusted");
                double netLateComingHrs   = Math.Max(0, lateComingHrs - lateComingAdjusted);
                double gpHrs              = GetDoubleValue(dict, "GPHrs", "GatePassHours");

                double hrsWorked = GetDoubleValue(dict, "HrsWorked", "WorkedHrs", "HOURS", "SalHrs");
                double extraHrsToDeduct = GetDoubleValue(dict, "ExtraHrsToDeduct");
                double salHrs;
                if (hrsWorked > 0)
                {
                    salHrs = Math.Round(hrsWorked, 2) + (holidays * 8.0) + (leaves * 8.0) - (wpLeaves * 8.0) - extraHrsToDeduct;
                    // Wrangler: Labour (Emp_Type = 0) deducts 4 hrs per sick leave
                    if (profile == SalarySheetProfile.Wrangler && empType == 0)
                    {
                        salHrs -= sickLeaves * 4.0;
                    }
                    if (salHrs > monthDays * 8.0) salHrs = monthDays * 8.0;
                }
                else
                {
                    salHrs = (presentDays + holidays + absAllowed + leaves - wpLeaves) * 8.0;
                }
                if (deductionSpecialAbsents) salHrs -= spAbsentDays * 8.0;
                if (salHrs < 0) salHrs = 0;

                // Tecno profile: OT hours automatically offset Short SalHrs -> LateComingHrs -> GPHrs
                double lTotalEmpHrsMonth = (monthDays - daysToExclude) * 8.0;
                if (profile == SalarySheetProfile.Tecno && salHrs < lTotalEmpHrsMonth && otHrs > 0)
                {
                    double shortfall = lTotalEmpHrsMonth - salHrs;
                    double otAdjHrs;
                    if (shortfall > otHrs)
                    {
                        salHrs += otHrs;
                        otAdjHrs = otHrs;
                        otHrs = 0;
                    }
                    else
                    {
                        salHrs += shortfall;
                        otHrs -= shortfall;
                        otAdjHrs = Math.Round(shortfall, 4);
                    }

                    if (netLateComingHrs > 0)
                    {
                        netLateComingHrs = otAdjHrs >= netLateComingHrs
                            ? 0
                            : Math.Round(netLateComingHrs, 2) - Math.Round(otAdjHrs, 2);
                        if (netLateComingHrs < 0) netLateComingHrs = 0;
                    }

                    if (gpHrs > otHrs)
                    {
                        gpHrs -= otHrs;
                        otHrs = 0;
                    }
                    else
                    {
                        otHrs -= gpHrs;
                        gpHrs = 0;
                    }
                }

                // Earned Salary calculation per profile
                decimal earnedSalary = 0m;
                double earnedDays = dPresentDays;

                if (payFullSalary)
                {
                    earnedSalary = basicSal;
                    earnedDays   = dPresentDays;
                }
                else if (profile == SalarySheetProfile.Metro)
                {
                    earnedSalary = Math.Round((decimal)dPresentDays * calcDailyRate, 0);
                    earnedDays   = dPresentDays;
                }
                else if (profile == SalarySheetProfile.Wrangler)
                {
                    earnedSalary = RoundToMultiple((decimal)dPresentDays * calcDailyRate, 10m);
                    earnedDays   = dPresentDays;
                }
                else if (profile == SalarySheetProfile.ARI)
                {
                    earnedSalary = RoundToMultiple((decimal)salHrs * hourlyRate, 10m);
                    earnedDays   = dPresentDays;
                }
                else if (profile == SalarySheetProfile.Tecno)
                {
                    double absHrsForCalc = (monthDays * 8.0) - salHrs;
                    decimal rawSal = salHrs > absHrsForCalc
                        ? basicSal - (hourlyRate * (decimal)absHrsForCalc)
                        : hourlyRate * (decimal)salHrs;
                    earnedSalary = RoundToMultiple(rawSal, 5m);
                    earnedDays   = dPresentDays;
                }
                else // Default (MedKind)
                {
                    if (dPresentDays > dAbsDaysForSalCalc)
                    {
                        earnedSalary = Math.Round(basicSal - (calcDailyRate * (decimal)dAbsDaysForSalCalc), 0);
                        earnedDays   = 30.0 - dAbsDaysForSalCalc;
                    }
                    else
                    {
                        earnedSalary = Math.Round((decimal)dPresentDays * calcDailyRate, 0);
                        earnedDays   = dPresentDays;
                    }
                }

                decimal otAmt = Math.Round((decimal)otHrs * hourlyRate * (decimal)otRate, 0);

                decimal fixAllow = GetDecimalValue(dict, "FixAllowance", "FixAllow");
                decimal foodAllow;
                if (profile == SalarySheetProfile.Metro)
                {
                    decimal empLunchAmt = GetDecimalValue(dict, "EmpLunchAmt");
                    foodAllow = empLunchAmt > 0
                        ? Math.Floor((decimal)otHrs) * empLunchAmt
                        : GetDecimalValue(dict, "Food_Allowance", "FoodAllowance", "LunchAmt");
                }
                else if (profile == SalarySheetProfile.Wrangler)
                {
                    decimal empLunchAmt = GetDecimalValue(dict, "EmpLunchAmt");
                    foodAllow = empLunchAmt > 0
                        ? empLunchAmt
                        : GetDecimalValue(dict, "Food_Allowance", "FoodAllowance", "LunchAmt");
                }
                else if (profile == SalarySheetProfile.Tecno || profile == SalarySheetProfile.ARI)
                {
                    foodAllow = 0m; // Tecno & ARI add OTDinnerAmount directly to NetPayable
                }
                else
                {
                    foodAllow = GetDecimalValue(dict, "Food_Allowance", "FoodAllowance", "LunchAmt");
                }
                decimal totalAllowances = fixAllow + foodAllow;

                // Universal Fix: Late/Short hours properly subtract WPLeaves*8 and SPAbsentDays*8
                double baseMonthHrsForLate = profile == SalarySheetProfile.Wrangler
                    ? netMonthDays * 8.0
                    : monthDays * 8.0;
                double dLateHrs = baseMonthHrsForLate - salHrs - (wpLeaves * 8.0) - (dAbsentDays * 8.0) - lateComingAdjusted;
                if (deductionSpecialAbsents) dLateHrs -= spAbsentDays * 8.0;
                if (dLateHrs < 0) dLateHrs = 0;

                double dShortHrs = profile == SalarySheetProfile.Tecno
                    ? Math.Max(0, lTotalEmpHrsMonth - salHrs - netLateComingHrs)
                    : Math.Max(0, dLateHrs - netLateComingHrs);

                // Full-salary employees (and ARI, whose EarnedSalary is already pure SalHrs * HourlyRate) get no late/short deduction
                if (payFullSalary || profile == SalarySheetProfile.ARI)
                {
                    netLateComingHrs = 0;
                    dShortHrs        = 0;
                    dLateHrs         = 0;
                }

                // Universal Fix: Respect DeductionPercentage = 0 (do NOT override 0 -> 100%)
                decimal deductionPercentage = GetDecimalValue(dict, "DeductionPercentage");

                decimal lateAmt = Math.Round((decimal)netLateComingHrs * hourlyRate * (deductionPercentage / 100m), 0);
                if (profile == SalarySheetProfile.Tecno)
                {
                    lateAmt = RoundToMultiple((decimal)netLateComingHrs * hourlyRate * (deductionPercentage / 100m), 5m);
                }
                decimal shortAmt = Math.Round((decimal)dShortHrs * hourlyRate, 0);

                // Metro Policy: When Time Deduction (LateDeduction) is OFF in Attendance Category, do not deduct short or late hours
                // (Option A: deduction amounts = 0 while preserving actual ShortHrs / LateComingHrs for visibility/audit)
                if (profile == SalarySheetProfile.Metro
                    && lateDeductionMap.TryGetValue(empId, out bool isLateDeductionOn)
                    && !isLateDeductionOn)
                {
                    lateAmt  = 0m;
                    shortAmt = 0m;
                }

                decimal totalLateShortDed = lateAmt + shortAmt;

                // ── Legacy-layout values for MonthlySalaries persistence ────────
                double totalSalDaysDisp = totalSalDays;
                if (filter.IsExternal) totalSalDaysDisp -= holidays;

                double salDays = filter.IsExternal
                    ? presentDays + absAllowed
                    : presentDays + holidays + absAllowed;
                if (salDays > totalSalDaysDisp) salDays = totalSalDaysDisp;
                if (salDays < 0) salDays = 0;

                if (!filter.IsExternal) salDays -= Math.Max(0, leaves - approvedLeaves);

                string deductAbsentsRaw = GetStringValue(dict, "DeductAbsents");
                if (deductAbsentsRaw == "0" || deductAbsentsRaw.Equals("False", StringComparison.OrdinalIgnoreCase))
                {
                    salDays = totalSalDaysDisp - daysToExclude;
                }

                double displayAbsentDays = totalSalDaysDisp - salDays - daysToExclude;
                if (displayAbsentDays < 0) displayAbsentDays = 0;

                // Absent-allowed amount
                double netAbsAllowed = 0;
                if (displayAbsentDays > 0)
                {
                    netAbsAllowed = absAllowed - displayAbsentDays <= 0 ? absAllowed : absAllowed - displayAbsentDays;
                }
                decimal absentAllowedAmount = Math.Round((decimal)netAbsAllowed * dailyRate, 2);

                double legacySalHrs;
                if (filter.IsExternal)
                {
                    legacySalHrs = payFullSalary ? monthDays * 8.0 : salHrs;
                }
                else
                {
                    legacySalHrs = salDays - wpLeaves - (sickLeaves / 2.0);
                    if (legacySalHrs > monthDays) legacySalHrs = monthDays;
                    if (legacySalHrs < 0) legacySalHrs = 0;
                }

                double legacyLateHrs = baseMonthHrsForLate - legacySalHrs - (wpLeaves * 8.0)
                                     - (dAbsentDays * 8.0) - lateComingAdjusted;
                if (deductionSpecialAbsents) legacyLateHrs -= spAbsentDays * 8.0;
                if (payFullSalary) legacyLateHrs = 0;

                // Sunday OT per profile (ARI = 0; Wrangler & Tecno = 2x; Metro & Default = OTRate)
                double sundayOTHrs = GetDoubleValue(dict, "SundayOTHrs");
                double sundayOtMult = profile == SalarySheetProfile.ARI
                    ? 0.0
                    : (profile == SalarySheetProfile.Wrangler || profile == SalarySheetProfile.Tecno)
                        ? 2.0
                        : GetDoubleValue(dict, "OTRate", "OverTimeRate");
                double sundayOTAmt = sundayOTHrs * (double)hourlyRate * sundayOtMult;

                // Zero-Absent Bonus per profile (Wrangler uses tenure tiers 2/3/4+ yrs)
                decimal zeroAbsentBonus;
                if (profile == SalarySheetProfile.Wrangler)
                {
                    int joinYears = 0;
                    if (joinDate.HasValue)
                    {
                        int totalMonths = ((targetDate.Year - joinDate.Value.Year) * 12) + (targetDate.Month - joinDate.Value.Month);
                        joinYears = totalMonths / 12;
                    }
                    zeroAbsentBonus = joinYears >= 4 ? 1500m
                                    : joinYears >= 3 ? 1000m
                                    : joinYears >= 2 ? 500m
                                    : 0m;
                }
                else if (profile == SalarySheetProfile.Metro || profile == SalarySheetProfile.Tecno || profile == SalarySheetProfile.ARI)
                {
                    zeroAbsentBonus = 0m;
                }
                else
                {
                    zeroAbsentBonus = GetDecimalValue(dict, "ZeroAbsentBonus");
                }

                double netLateComingHrsRaw = payFullSalary ? 0 : Math.Round(lateComingHrs - lateComingAdjusted, 4);

                // Universal Fix: Include AbsentAllowedAmount, SundayOTAmt, and ZeroAbsentBonus in GrossEarnings
                // (Tecno does not deduct LateAmt/ShortAmt in Total since SalHrs already reflects short hours)
                decimal grossEarnings = profile == SalarySheetProfile.Tecno
                    ? earnedSalary + absentAllowedAmount + otAmt + (decimal)Math.Round(sundayOTAmt, 2) + totalAllowances + zeroAbsentBonus
                    : earnedSalary + absentAllowedAmount + otAmt + (decimal)Math.Round(sundayOTAmt, 2) + totalAllowances + zeroAbsentBonus - totalLateShortDed;
                if (profile == SalarySheetProfile.ARI)
                {
                    grossEarnings = RoundToMultiple(grossEarnings, 10m);
                }

                decimal tax         = GetDecimalValue(dict, "TaxAmt", "Tax", "TaxDeduction");
                decimal netEarnings = grossEarnings - tax;

                decimal stAdv = GetDecimalValue(dict, "Payed", "ShortTerm", "STAdv", "ShortTermAdvance");

                decimal lDedAmt = GetDecimalValue(dict, "DedAmt");
                decimal lTotAmt = GetDecimalValue(dict, "totamt");
                decimal lClsAmt = GetDecimalValue(dict, "ClsAmt");
                decimal remBal  = lTotAmt - lClsAmt;

                decimal ltLoan = 0;
                decimal amtToDeduct = GetDecimalValue(dict, "AmtToDeduct");
                if (amtToDeduct > 0)
                {
                    ltLoan = amtToDeduct;
                }
                else
                {
                    ltLoan = remBal <= 0 ? 0m : Math.Min(lDedAmt, remBal);
                }

                decimal advSalPaid = GetDecimalValue(dict, "AdvSalpaid", "AdvSal", "AdvanceSalary");
                decimal fine       = GetDecimalValue(dict, "TotalFine", "Fine", "FineDeduction");

                // EOBI per profile
                decimal eobi;
                if (profile == SalarySheetProfile.Metro || profile == SalarySheetProfile.Tecno)
                {
                    eobi = 0m;
                }
                else if (profile == SalarySheetProfile.Wrangler)
                {
                    bool oldAge = GetBoolValue(dict, "OldAge");
                    eobi = oldAge ? 200m : 0m;
                }
                else if (profile == SalarySheetProfile.ARI)
                {
                    bool oldAge = GetBoolValue(dict, "OldAge");
                    eobi = oldAge ? 90m : 0m;
                }
                else
                {
                    eobi = GetDecimalValue(dict, "EOBIAmt", "EOBI");
                }

                decimal gpHrsAmt = Math.Round((decimal)gpHrs * hourlyRate, 0);

                bool unionFundFlag = GetBoolValue(dict, "UnionFund");
                decimal unionFund  = unionFundFlag ? 20m : 0m;

                decimal otDinnerAmt = GetDecimalValue(dict, "LunchAmt", "OTDinnerAmount");

                // Universal Fix: NetPayable starts from netEarnings (GrossEarnings - Tax)!
                // Metro & Tecno subtract Fine; Wrangler & Default (MedKind) add signed Fine.
                decimal netPayable;
                if (profile == SalarySheetProfile.Metro)
                {
                    netPayable = Math.Round(netEarnings - (stAdv + ltLoan + advSalPaid + eobi + unionFund + gpHrsAmt + fine), 0);
                }
                else if (profile == SalarySheetProfile.Tecno)
                {
                    netPayable = RoundToMultiple(netEarnings + otDinnerAmt - (stAdv + ltLoan + advSalPaid + eobi + unionFund + gpHrsAmt + fine), 5m);
                }
                else if (profile == SalarySheetProfile.ARI)
                {
                    netPayable = RoundToMultiple(netEarnings + otDinnerAmt - (stAdv + ltLoan + advSalPaid + eobi + unionFund + gpHrsAmt + fine), 10m);
                }
                else // Default (MedKind) & Wrangler
                {
                    netPayable = Math.Round(netEarnings + fine - (stAdv + ltLoan + advSalPaid + eobi + unionFund + gpHrsAmt), 0);
                }

                list.Add(new SalarySheetRowModel
                {
                    EmpID                      = empId,
                    EmpName                    = !string.IsNullOrEmpty(empName) ? empName : empId,
                    DeptID                     = deptId,
                    DeptName                   = !string.IsNullOrEmpty(deptName) ? deptName : deptId,
                    Designation                = designation,
                    BasicSalary                = basicSal,
                    DailyRate                  = dailyRate,
                    MonthDays                  = monthDays,
                    PresentDays                = presentDays,
                    AbsentDays                 = dAbsDaysForSalCalc,
                    LeaveDays                  = leaves,
                    EarnedDays                 = earnedDays,
                    EarnedSalary               = earnedSalary,
                    OTHours                    = otHrs,
                    OTAmount                   = otAmt,
                    Allowances                 = totalAllowances,
                    ShortHours                 = dShortHrs + netLateComingHrs,
                    ShortHoursDeduction        = totalLateShortDed,
                    GrossEarnings              = grossEarnings,
                    TaxDeduction               = tax,
                    NetEarnings                = netEarnings,
                    ShortTermAdvanceDeduction = stAdv,
                    LongTermLoanDeduction      = ltLoan,
                    AdvSalaryPaid              = advSalPaid,
                    UnionFundDeduction         = unionFund,
                    FineDeduction              = fine,
                    EOBIDeduction              = eobi,
                    GPHrsDeduction             = gpHrsAmt,
                    NetPayable                 = netPayable,
                    IsPaid                     = false,
                    IsFinalized                = false,
                    PrevLTLoanBalance          = Math.Max(remBal, ltLoan),

                    // Complete 45-column MonthlySalaries fields (no calculation impact)
                    CasualLeaves               = GetDoubleValue(dict, "CasualLeaves", "CL"),
                    SickLeaves                 = GetDoubleValue(dict, "SickLeaves", "SL"),
                    AnnualLeaves               = GetDoubleValue(dict, "AnnualLeaves", "AL"),
                    CompensatoryLeaves         = GetDoubleValue(dict, "CompensatoryLeaves", "CPL"),
                    WPLeaves                   = wpLeaves,
                    MaternityLeaves            = GetDoubleValue(dict, "MaternityLeaves", "ML"),
                    AbsentAllowed              = absAllowed,
                    AbsentAllowedAmount        = absentAllowedAmount,
                    AbsentDeductionAmount      = Math.Round((decimal)displayAbsentDays * dailyRate, 0),
                    HrsPerDay                  = filter.IsExternal ? 8.0 : 1.0, // legacy HrsMultiple (frm:2004,2009)
                    TotalMonthHrs              = monthDays * 8,
                    FakeWorkingHrs             = monthDays * 8,
                    FakeRate                   = 0m,
                    FakeSalary                 = 0m,
                    SundayOTHrs                = sundayOTHrs,
                    SundayOTRate               = sundayOTAmt, // legacy stores the Sunday OT AMOUNT here (frm:2366)
                    FixAllowance               = fixAllow,
                    HoldSalaryAmt              = GetDecimalValue(dict, "HoldAmt", "HoldSalaryAmt"),
                    LateComingHrs              = netLateComingHrsRaw,
                    AmtPaid                    = GetDecimalValue(dict, "AmtPaid"), // legacy: SalaryAlreadyPaid only (frm:2519)
                    GPHrs                      = gpHrs,
                    OTDinnerCount              = (int)GetDoubleValue(dict, "DinnerCount", "OTDinnerCount"),
                    OTDinnerAmount             = otDinnerAmt,
                    DedOnePercent              = 0m, // legacy hardcodes 0 — 1% deduction is disabled (frm:2469)
                    ZeroAbsentBonus            = zeroAbsentBonus,
                    OTHrs_Original             = GetDoubleValue(dict, "OTHrs_Actual"),
                    LateHrs_Original           = GetDoubleValue(dict, "LateComingHrs_Actual"),
                    OTHrs_Net                  = otHrs,
                    LateHrs_Net                = GetDoubleValue(dict, "LateComingHrs_Actual") - lateComingAdjusted,

                    // Legacy-layout persistence values (used only by FinalizeSalarySheetAsync)
                    DisplayAbsentDays          = displayAbsentDays,
                    LegacySalHrs               = legacySalHrs,
                    LegacyLateHrs              = legacyLateHrs,
                    ShortHoursOnly             = dShortHrs,
                    LateAmount                 = lateAmt,
                    ShortAmount                = shortAmt
                });
            }

            return list;
        }

        // Port of legacy TotalSundays (Salaries.bas) — counts Sundays from startDay to endDay,
        // replicating the legacy quirk of comparing StartDay against the weekday number.
        private static int TotalSundays(int year, int month, int endDay, int startDay = 1)
        {
            int firstDay = (int)new DateTime(year, month, startDay).DayOfWeek + 1; // 1 = Sunday .. 7 = Saturday
            int firstSunday = startDay != firstDay ? startDay + (8 - firstDay) : startDay;

            int count = 0;
            for (int d = firstSunday; d <= endDay; d += 7) count++;
            return count;
        }

        // Port of legacy MinsToTime (PayrollFunctions.bas:27) — hours to 'HH:MM' string,
        // including the legacy negative quirk (e.g. -1.5333 hrs -> "-02:-32").
        private static string MinsToTime(double hours)
        {
            long minutes = (long)Math.Round(hours * 60.0, MidpointRounding.ToEven); // VB double->Long is banker's
            long hrs  = (long)Math.Floor(minutes / 60.0);                           // VB Int()
            long mins = minutes % 60;                                               // VB Mod keeps dividend sign
            return hrs.ToString("00") + ":" + mins.ToString("00");
        }

        private static DateTime? GetDateValue(IDictionary<string, object> dict, params string[] keys)
        {
            foreach (var key in keys)
            {
                var kvp = dict.FirstOrDefault(x => string.Equals(x.Key, key, StringComparison.OrdinalIgnoreCase));
                if (kvp.Key != null && kvp.Value != null && DateTime.TryParse(kvp.Value.ToString(), out DateTime val))
                {
                    return val;
                }
            }
            return null;
        }

        private static string GetStringValue(IDictionary<string, object> dict, params string[] keys)
        {
            foreach (var key in keys)
            {
                var kvp = dict.FirstOrDefault(x => string.Equals(x.Key, key, StringComparison.OrdinalIgnoreCase));
                if (kvp.Key != null && kvp.Value != null)
                {
                    return kvp.Value.ToString() ?? "";
                }
            }
            return "";
        }

        private static decimal GetDecimalValue(IDictionary<string, object> dict, params string[] keys)
        {
            foreach (var key in keys)
            {
                var kvp = dict.FirstOrDefault(x => string.Equals(x.Key, key, StringComparison.OrdinalIgnoreCase));
                if (kvp.Key != null && kvp.Value != null && decimal.TryParse(kvp.Value.ToString(), out decimal val))
                {
                    return val;
                }
            }
            return 0;
        }

        private static double GetDoubleValue(IDictionary<string, object> dict, params string[] keys)
        {
            foreach (var key in keys)
            {
                var kvp = dict.FirstOrDefault(x => string.Equals(x.Key, key, StringComparison.OrdinalIgnoreCase));
                if (kvp.Key != null && kvp.Value != null && double.TryParse(kvp.Value.ToString(), out double val))
                {
                    return val;
                }
            }
            return 0;
        }

        private static bool GetBoolValue(IDictionary<string, object> dict, params string[] keys)
        {
            foreach (var key in keys)
            {
                var kvp = dict.FirstOrDefault(x => string.Equals(x.Key, key, StringComparison.OrdinalIgnoreCase));
                if (kvp.Key != null && kvp.Value != null)
                {
                    if (bool.TryParse(kvp.Value.ToString(), out bool bVal)) return bVal;
                    if (int.TryParse(kvp.Value.ToString(), out int iVal)) return iVal != 0;
                }
            }
            return false;
        }

        public async Task FinalizeSalarySheetAsync(
            int year,
            int month,
            bool isExternal,
            List<SalarySheetRowModel> rows,
            string userName,
            string machineName)
        {
            var negativeRows = rows.Where(r => r.NetPayable < 0).ToList();
            if (negativeRows.Any())
            {
                string sample = string.Join(", ", negativeRows.Take(5).Select(r => $"{r.EmpID} ({r.NetPayable:N0})"));
                throw new InvalidOperationException(
                    $"Cannot finalize salary sheet: {negativeRows.Count} employee(s) have a negative Net Payable ({sample}).");
            }

            using IDbConnection db = new SqlConnection(_connectionString);
            if (db.State != ConnectionState.Open) db.Open();

            string stAccSql = "SELECT DataValue FROM GeneralData WHERE DataName = 'EmpShortTermAccNo'";
            string ltAccSql = "SELECT DataValue FROM GeneralData WHERE DataName = 'EmpLongTermAccNo'";
            string empShortTermAccNo = (await db.ExecuteScalarAsync<string>(stAccSql)) ?? "";
            string empLongTermAccNo  = (await db.ExecuteScalarAsync<string>(ltAccSql)) ?? "";

            using IDbTransaction trans = db.BeginTransaction();

            try
            {
                SalarySheetProfile profile = await GetSalarySheetProfileAsync(db, trans);
                bool requireOnePercentAcc = profile == SalarySheetProfile.Wrangler || profile == SalarySheetProfile.Default;
                DateTime dtMonthEnd = new DateTime(year, month, DateTime.DaysInMonth(year, month));

                // ── 0a. Prevent double-finalization ──────────────────────────
                int existingCount = await db.ExecuteScalarAsync<int>(
                    @"SELECT COUNT(*) FROM MonthlySalaries WITH (UPDLOCK, HOLDLOCK)
                      WHERE MONTH(DT) = @Month AND YEAR(DT) = @Year AND ISNULL(IsForSA, 0) = @IsForSA",
                    new { Month = month, Year = year, IsForSA = isExternal ? 1 : 0 },
                    transaction: trans);

                if (existingCount > 0)
                {
                    throw new InvalidOperationException($"Salary sheet for {month}/{year} has already been finalized.");
                }

                // ── 0b. Pre-validate Department & General Accounts before writing anything ──
                var deptGroups = rows
                    .Where(r => !string.IsNullOrWhiteSpace(r.DeptID))
                    .GroupBy(r => r.DeptID.Trim(), StringComparer.OrdinalIgnoreCase)
                    .ToList();

                var deptIds = deptGroups.Select(g => g.Key).ToList();
                var deptAccounts = (await db.QueryAsync<(string DeptID, string Name, string AccruedAccNo, string SalaryAccNo, string SchAccNo, string OnePercentAccNo, string AccruedUnionAccNo, string AccruedEOBIAccNo, string TaxAccNo)>(@"
                    SELECT
                        DeptID,
                        ISNULL(Name, '') AS Name,
                        ISNULL(AccruedAccNo, '') AS AccruedAccNo,
                        ISNULL(SalaryAccNo, '') AS SalaryAccNo,
                        ISNULL(SchAccNo, '') AS SchAccNo,
                        ISNULL(OnePercentAccNo, '') AS OnePercentAccNo,
                        ISNULL(AccruedUnionAccNo, '') AS AccruedUnionAccNo,
                        ISNULL(AccruedEOBIAccNo, '') AS AccruedEOBIAccNo,
                        ISNULL(TaxAccNo, '') AS TaxAccNo
                    FROM Departments
                    WHERE DeptID IN @DeptIds",
                    new { DeptIds = deptIds },
                    transaction: trans)).ToDictionary(d => d.DeptID.Trim(), StringComparer.OrdinalIgnoreCase);

                var missingAccountErrors = new List<string>();

                foreach (var grp in deptGroups)
                {
                    if (!deptAccounts.TryGetValue(grp.Key, out var dept))
                    {
                        missingAccountErrors.Add($"[{grp.Key}] Department not found");
                        continue;
                    }

                    var missingCols = new List<string>();
                    if (string.IsNullOrWhiteSpace(dept.AccruedAccNo)) missingCols.Add("AccruedAccNo");
                    if (string.IsNullOrWhiteSpace(dept.SalaryAccNo)) missingCols.Add("SalaryAccNo");
                    if (string.IsNullOrWhiteSpace(dept.SchAccNo)) missingCols.Add("SchAccNo");
                    if (requireOnePercentAcc && string.IsNullOrWhiteSpace(dept.OnePercentAccNo)) missingCols.Add("OnePercentAccNo");
                    if (grp.Any(r => r.OTAmount != 0) && string.IsNullOrWhiteSpace(dept.AccruedUnionAccNo)) missingCols.Add("AccruedUnionAccNo (OT)");
                    if (grp.Any(r => r.EOBIDeduction != 0) && string.IsNullOrWhiteSpace(dept.AccruedEOBIAccNo)) missingCols.Add("AccruedEOBIAccNo (EOBI)");
                    if (grp.Any(r => r.TaxDeduction > 0) && string.IsNullOrWhiteSpace(dept.TaxAccNo)) missingCols.Add("TaxAccNo (Tax)");

                    if (missingCols.Any())
                    {
                        missingAccountErrors.Add($"[{dept.DeptID}] {dept.Name.Trim()} ({string.Join(", ", missingCols)})");
                    }
                }

                if (rows.Any(r => r.ShortTermAdvanceDeduction != 0) && string.IsNullOrWhiteSpace(empShortTermAccNo))
                {
                    missingAccountErrors.Add("GeneralData: EmpShortTermAccNo");
                }
                if (rows.Any(r => r.LongTermLoanDeduction != 0) && string.IsNullOrWhiteSpace(empLongTermAccNo))
                {
                    missingAccountErrors.Add("GeneralData: EmpLongTermAccNo");
                }

                if (missingAccountErrors.Any())
                {
                    throw new InvalidOperationException(
                        "Cannot finalize salary sheet — missing account setup for: " + string.Join("; ", missingAccountErrors) + ". Please configure these accounts first.");
                }

                // Legacy layout (frmSalarySheet.frm finalize): external sheet stores hours
                // (HrsMultiple = 8), hourly rate and 'HH:MM' time strings; internal stores days.
                decimal hrsMultiple = isExternal ? 8m : 1m;

                // ── 1. Insert into MonthlySalaries ───────────────────────────
                const string insertSalSql = @"
                    INSERT INTO MonthlySalaries
                        (EmpID, DT, BSal, Rate, ADays, AAmt, AAllow, AAllowAmt, SDays, SAmt, Leaves, LeaveAmt, OHrs, OAmt,
                         LHrs, LAmt, Total, Tax, NetTtl, ShortTerm, LongTerm, AdvSal, Unionfund, Fine, Bonus, Lunch, EOBI, Balance,
                         PrevLTLoan, CasualLeaves, SickLeaves, AnnualLeaves, CompensatoryLeaves, WPLeaves, MaternityLeaves,
                         HrsPerDay, TotalMonthHrs, FakeWorkingHrs, FakeRate, FakeSalary, SundayOTHrs, SundayOTRate,
                         FixAllowance, HoldSalaryAmt, PresentDays, LeaveDays, LateComingHrs, ShortHrs, AmtPaid, GPHrs, GPHrsAmt,
                         DeptID, OTDinnerCount, OTDinnerAmount, DedOnePercent, ShortHrsAmt, ZeroAbsentBonus,
                         OTHrs_Original, LateHrs_Original, OTHrs_Net, LateHrs_Net, IsForSA, DTFinal, Salary_Paid)
                    VALUES
                        (@EmpID, @DT, @BSal, @Rate, @ADays, @AAmt, @AAllow, @AAllowAmt, @SDays, @SAmt, @Leaves, @LeaveAmt, @OHrs, @OAmt,
                         @LHrs, @LAmt, @Total, @Tax, @NetTtl, @ShortTerm, @LongTerm, @AdvSal, @Unionfund, @Fine, @Bonus, @Lunch, @EOBI, @Balance,
                         @PrevLTLoan, @CasualLeaves, @SickLeaves, @AnnualLeaves, @CompensatoryLeaves, @WPLeaves, @MaternityLeaves,
                         @HrsPerDay, @TotalMonthHrs, @FakeWorkingHrs, @FakeRate, @FakeSalary, @SundayOTHrs, @SundayOTRate,
                         @FixAllowance, @HoldSalaryAmt, @PresentDays, @LeaveDays, @LateComingHrs, @ShortHrs, @AmtPaid, @GPHrs, @GPHrsAmt,
                         @DeptID, @OTDinnerCount, @OTDinnerAmount, @DedOnePercent, @ShortHrsAmt, @ZeroAbsentBonus,
                         @OTHrs_Original, @LateHrs_Original, @OTHrs_Net, @LateHrs_Net, @IsForSA, CAST(GETDATE() AS DATE), 0)";

                foreach (var row in rows)
                {
                    await db.ExecuteAsync(insertSalSql, new
                    {
                        EmpID              = row.EmpID,
                        DT                 = dtMonthEnd,
                        BSal               = row.BasicSalary,
                        Rate               = Math.Round(row.DailyRate / hrsMultiple, 2, MidpointRounding.AwayFromZero),
                        ADays              = row.DisplayAbsentDays * (double)hrsMultiple,
                        AAmt               = row.AbsentDeductionAmount,
                        AAllow             = row.AbsentAllowed,
                        AAllowAmt          = row.AbsentAllowedAmount,
                        SDays              = row.LegacySalHrs,
                        SAmt               = row.EarnedSalary,
                        Leaves             = row.LeaveDays * (double)hrsMultiple,
                        LeaveAmt           = 0m,
                        OHrs               = MinsToTime(row.OTHours),
                        OAmt               = row.OTAmount,
                        LHrs               = MinsToTime(row.LegacyLateHrs),
                        LAmt               = row.LateAmount,
                        Total              = row.GrossEarnings,
                        Tax                = row.TaxDeduction,
                        NetTtl             = row.NetEarnings,
                        ShortTerm          = row.ShortTermAdvanceDeduction,
                        LongTerm           = row.LongTermLoanDeduction,
                        AdvSal             = row.AdvSalaryPaid,
                        Unionfund          = row.UnionFundDeduction,
                        Fine               = row.FineDeduction,
                        Bonus              = 0m,
                        Lunch              = 0m,
                        EOBI               = row.EOBIDeduction,
                        Balance            = row.NetPayable,
                        PrevLTLoan         = row.PrevLTLoanBalance,
                        CasualLeaves       = row.CasualLeaves,
                        SickLeaves         = row.SickLeaves,
                        AnnualLeaves       = row.AnnualLeaves,
                        CompensatoryLeaves = row.CompensatoryLeaves,
                        WPLeaves           = row.WPLeaves,
                        MaternityLeaves    = row.MaternityLeaves,
                        HrsPerDay          = row.HrsPerDay,
                        TotalMonthHrs      = row.TotalMonthHrs,
                        FakeWorkingHrs     = row.FakeWorkingHrs,
                        FakeRate           = row.FakeRate,
                        FakeSalary         = row.FakeSalary,
                        SundayOTHrs        = row.SundayOTHrs,
                        SundayOTRate       = row.SundayOTRate,
                        FixAllowance       = row.FixAllowance,
                        HoldSalaryAmt      = row.HoldSalaryAmt,
                        PresentDays        = row.EarnedDays - row.LeaveDays, // frm:2532
                        LeaveDays          = row.LeaveDays,
                        LateComingHrs      = row.LateComingHrs,
                        ShortHrs           = row.ShortHoursOnly,
                        AmtPaid            = row.AmtPaid,
                        GPHrs              = row.GPHrs,
                        GPHrsAmt           = row.GPHrsDeduction,
                        DeptID             = row.DeptID,
                        OTDinnerCount      = row.OTDinnerCount,
                        OTDinnerAmount     = row.OTDinnerAmount,
                        DedOnePercent      = row.DedOnePercent,
                        ShortHrsAmt        = row.ShortAmount,
                        ZeroAbsentBonus    = row.ZeroAbsentBonus,
                        OTHrs_Original     = row.OTHrs_Original,
                        LateHrs_Original   = row.LateHrs_Original,
                        OTHrs_Net          = row.OTHrs_Net,
                        LateHrs_Net        = row.LateHrs_Net,
                        IsForSA            = isExternal ? 1 : 0
                    }, transaction: trans);

                    // ── 2. Update AmtCleared for Long Term loans ─────────────
                    if (row.LongTermLoanDeduction > 0)
                    {
                        await db.ExecuteAsync("DELETE FROM AmtCleared WHERE EmpID = @EmpID AND DT = @DT", new { EmpID = row.EmpID, DT = dtMonthEnd }, transaction: trans);
                        await db.ExecuteAsync("INSERT INTO AmtCleared (EmpID, DT, AmtClrd) VALUES (@EmpID, @DT, @AmtClrd)", new { EmpID = row.EmpID, DT = dtMonthEnd, AmtClrd = row.LongTermLoanDeduction }, transaction: trans);
                    }
                }

                // ── 3. Update Short Term advances cleared ────────────────────
                const string updateSTAdvSql = @"
                    UPDATE Advances
                    SET Cleared = 1
                    WHERE MONTH(DeductionStartDT) = @Month AND YEAR(DeductionStartDT) = @Year AND Type = 0 AND Cleared = 0";

                await db.ExecuteAsync(updateSTAdvSql, new { Month = month, Year = year }, transaction: trans);

                // ── 4. Post Department Salary Journal Vouchers inside the SAME atomic transaction ──
                string totalAmtExpr = profile == SalarySheetProfile.Tecno
                    ? "SUM(ISNULL(SAmt,0))"
                    : (profile == SalarySheetProfile.Metro || profile == SalarySheetProfile.ARI)
                        ? "SUM(ISNULL(Total,0) - ISNULL(OAmt,0) - ISNULL(ZeroAbsentBonus,0))"
                        : "SUM(ISNULL(Total,0) - ISNULL(OAmt,0) - ISNULL(ZeroAbsentBonus,0) - ISNULL(GPHrsAmt,0))";
                string dedOnePercentExpr = (profile == SalarySheetProfile.Metro || profile == SalarySheetProfile.Tecno || profile == SalarySheetProfile.ARI)
                    ? "SUM(ISNULL(DedOnePercent,0))"
                    : "SUM(ISNULL(Fine,0))";
                string onePercentWhere = requireOnePercentAcc
                    ? " AND ISNULL(d.OnePercentAccNo, '') <> ''"
                    : "";

                string deptSummarySql = $@"
                    SELECT
                        d.Name,
                        ISNULL(d.AccruedAccNo, '') AS AccruedAccNo,
                        ISNULL(d.SalaryAccNo, '') AS SalaryAccNo,
                        ISNULL(d.AccruedFoodAccNo, '') AS AccruedFoodAccNo,
                        ISNULL(d.AccruedUnionAccNo, '') AS AccruedUnionAccNo,
                        ISNULL(d.SchAccNo, '') AS SchAccNo,
                        ISNULL(d.AccruedEOBIAccNo, '') AS AccruedEOBIAccNo,
                        ISNULL(d.TaxAccNo, '') AS TaxAccNo,
                        ISNULL(d.OnePercentAccNo, '') AS OnePercentAccNo,
                        t.DeptID,
                        t.TotalAmt,
                        t.SchAmt,
                        t.LunchAmt,
                        t.UnionAmt,
                        t.BalanceAmt,
                        t.ShortAmt,
                        t.LongAmt,
                        t.EOBIAmt,
                        t.TaxAmt,
                        t.OTAmt,
                        t.DedOnePercentAmt,
                        t.ZeroAbsentBonus,
                        t.GPHrsAmt
                    FROM (
                        SELECT
                            DeptID,
                            {totalAmtExpr} AS TotalAmt,
                            SUM(ISNULL(Bonus,0)) AS SchAmt,
                            SUM(ISNULL(Lunch,0)) AS LunchAmt,
                            SUM(ISNULL(UnionFund,0)) AS UnionAmt,
                            SUM(ISNULL(Balance,0)) AS BalanceAmt,
                            SUM(ISNULL(ShortTerm,0)) AS ShortAmt,
                            SUM(ISNULL(LongTerm,0)) AS LongAmt,
                            SUM(ISNULL(EOBI,0)) AS EOBIAmt,
                            SUM(ISNULL(Tax,0)) AS TaxAmt,
                            SUM(ISNULL(OAmt,0)) AS OTAmt,
                            {dedOnePercentExpr} AS DedOnePercentAmt,
                            SUM(ISNULL(ZeroAbsentBonus,0)) AS ZeroAbsentBonus,
                            SUM(ISNULL(GPHrsAmt,0)) AS GPHrsAmt
                        FROM VMonthlySalaries
                        WHERE MONTH(DT) = @Month AND YEAR(DT) = @Year
                        GROUP BY DeptID
                    ) t
                    INNER JOIN Departments d ON t.DeptID = d.DeptID
                    WHERE ISNULL(d.AccruedAccNo, '') <> ''
                      AND ISNULL(d.SalaryAccNo, '') <> ''
                      AND ISNULL(d.SchAccNo, '') <> ''{onePercentWhere}";

                var summaries = (await db.QueryAsync<DepartmentSalaryVoucherSummaryDto>(
                    deptSummarySql, new { Month = month, Year = year }, transaction: trans)).ToList();

                DateTime voucherDate = dtMonthEnd;
                if (voucherDate.DayOfWeek == DayOfWeek.Sunday)
                {
                    voucherDate = voucherDate.AddDays(-1);
                }

                foreach (var deptRow in summaries)
                {
                    if (deptRow.TotalAmt <= 0)
                        continue;

                    long nextSNo = await _vouchersDataAccess.GetNextSNo(voucherDate, "Vouchers", db, trans);
                    string desc = $"Salary Of  [{deptRow.DeptID}] {deptRow.Name}";

                    var voucher = new VoucherViewModel
                    {
                        VchrNo              = "JV-000", // InsertVoucherHead_SP extracts "JV" and generates sequential JV-yyMMdd-NNN under UPDLOCK
                        DT                  = voucherDate,
                        UserName            = userName,
                        MachineName         = machineName,
                        Notes               = desc,
                        JVType              = 0,
                        PostedThroughJVForm = false,
                        LineItems           = new List<VoucherLineItemViewModel>()
                    };

                    void AddLine(string accNo, decimal debit, decimal credit)
                    {
                        if (debit == 0 && credit == 0) return;
                        if (string.IsNullOrWhiteSpace(accNo)) return;
                        voucher.LineItems.Add(new VoucherLineItemViewModel
                        {
                            SNo         = nextSNo++,
                            VDate       = voucherDate,
                            AccNo       = accNo,
                            AccTitle    = string.Empty,
                            Description = desc,
                            Debit       = Math.Round(debit, 2),
                            Credit      = Math.Round(credit, 2),
                            Balance     = 0,
                            CSNo        = 0
                        });
                    }

                    if (deptRow.TaxAmt > 0) AddLine(deptRow.TaxAccNo, 0, deptRow.TaxAmt);
                    if (deptRow.TotalAmt > 0) AddLine(deptRow.SalaryAccNo, deptRow.TotalAmt, 0);
                    if (deptRow.OTAmt != 0) AddLine(deptRow.AccruedUnionAccNo, deptRow.OTAmt, 0);
                    if (deptRow.ZeroAbsentBonus != 0) AddLine(deptRow.SchAccNo, deptRow.ZeroAbsentBonus, 0);
                    if (deptRow.ShortAmt != 0) AddLine(empShortTermAccNo, 0, deptRow.ShortAmt);
                    if (deptRow.LongAmt != 0) AddLine(empLongTermAccNo, 0, deptRow.LongAmt);
                    if (deptRow.EOBIAmt != 0) AddLine(deptRow.AccruedEOBIAccNo, 0, deptRow.EOBIAmt);
                    if (deptRow.DedOnePercentAmt < 0)
                        AddLine(deptRow.OnePercentAccNo, 0, Math.Abs(deptRow.DedOnePercentAmt));
                    else if (deptRow.DedOnePercentAmt > 0)
                        AddLine(deptRow.OnePercentAccNo, deptRow.DedOnePercentAmt, 0);

                    decimal totalDebits  = voucher.LineItems.Sum(x => x.Debit);
                    decimal totalCredits = voucher.LineItems.Sum(x => x.Credit);
                    decimal accruedPayableAmt = totalDebits - totalCredits;
                    if (accruedPayableAmt > 0)
                        AddLine(deptRow.AccruedAccNo, 0, accruedPayableAmt);
                    else if (accruedPayableAmt < 0)
                        AddLine(deptRow.AccruedAccNo, Math.Abs(accruedPayableAmt), 0);

                    if (voucher.LineItems.Any())
                    {
                        await _vouchersDataAccess.ExecuteVoucherSave(voucher, db, trans);
                    }
                }

                trans.Commit();
            }
            catch
            {
                trans.Rollback();
                throw;
            }
        }

        public async Task UpdateSalaryPaidStatusAsync(string empId, int year, int month, bool isPaid, string userName, string machineName)
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            const string sql = @"
                UPDATE MonthlySalaries
                SET Salary_Paid = @IsPaid,
                    Salary_Paid_UserName = @UserName,
                    Salary_Paid_MachineName = @MachineName,
                    Salary_Paid_DTEntry = GETDATE()
                WHERE EmpID = @EmpID AND MONTH(DT) = @Month AND YEAR(DT) = @Year";

            await db.ExecuteAsync(sql, new
            {
                IsPaid      = isPaid ? 1 : 0,
                UserName    = userName,
                MachineName = machineName,
                EmpID       = empId,
                Month       = month,
                Year        = year
            });
        }

        public async Task UpdateLongTermDeductionOverrideAsync(string empId, DateTime monthDate, decimal amount, string userName, string machineName)
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            const string updateSql = @"
                UPDATE LongTermDeductionsMonthly
                SET AmtToDeduct = @Amount, DTEntry = GETDATE(), UserName = @UserName, MachineName = @MachineName
                WHERE EmpID = @EmpID AND DedMonth = @DedMonth";

            int rows = await db.ExecuteAsync(updateSql, new
            {
                Amount      = amount,
                UserName    = userName,
                MachineName = machineName,
                EmpID       = empId,
                DedMonth    = monthDate.Date
            });

            if (rows == 0)
            {
                const string insertSql = @"
                    INSERT INTO LongTermDeductionsMonthly (DedMonth, EmpID, AmtToDeduct, UserName, MachineName)
                    VALUES (@DedMonth, @EmpID, @Amount, @UserName, @MachineName)";

                await db.ExecuteAsync(insertSql, new
                {
                    DedMonth    = monthDate.Date,
                    EmpID       = empId,
                    Amount      = amount,
                    UserName    = userName,
                    MachineName = machineName
                });
            }
        }

        public async Task TransferNegativeSalaryAsync(string empId, decimal amountToAdjust, DateTime monthDate)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            if (db.State != ConnectionState.Open) db.Open();
            using IDbTransaction trans = db.BeginTransaction();

            try
            {
                decimal amountLeft = amountToAdjust;
                int month = monthDate.Month;
                int year = monthDate.Year;

                const string selectSql = @"
                    SELECT EntryID, Amount 
                    FROM Advances 
                    WHERE EmpID = @EmpID 
                      AND MONTH(DeductionStartDT) = @Month 
                      AND YEAR(DeductionStartDT) = @Year 
                      AND Type = 0 
                    ORDER BY Amount DESC";

                var advances = (await db.QueryAsync<(long EntryID, decimal Amount)>(
                    selectSql, 
                    new { EmpID = empId, Month = month, Year = year }, 
                    transaction: trans)).ToList();

                foreach (var adv in advances)
                {
                    decimal tempAmt;
                    if (adv.Amount >= amountLeft)
                    {
                        tempAmt = amountLeft;
                        amountLeft = 0;
                    }
                    else
                    {
                        tempAmt = adv.Amount;
                        amountLeft -= tempAmt;
                    }

                    decimal remain = adv.Amount - tempAmt;
                    string desc = $"Amount Adjusted for Negative Salary, Orignal Amt={adv.Amount}, Amt Transferred={tempAmt} Remain={remain}";

                    const string updateSql = @"
                        UPDATE Advances 
                        SET Amount = @NewAmount, SoftwareDescription = @Desc 
                        WHERE EntryID = @EntryID";

                    await db.ExecuteAsync(updateSql, new { NewAmount = remain, Desc = desc, EntryID = adv.EntryID }, transaction: trans);

                    if (amountLeft == 0)
                        break;
                }

                DateTime nextMonth = new DateTime(year, month, 1).AddMonths(1);
                decimal transferredAmt = amountToAdjust - amountLeft;

                const string insertSql = @"
                    INSERT INTO Advances (EmpID, DT, Type, Description, Amount, DAmount, AmountCleared, AccVoucherNo, DeductionStartDT)
                    VALUES (@EmpID, @DT, 0, 'Negative Salary Adjustment Entry', @Amount, 0, 0, '', @DT)";

                await db.ExecuteAsync(insertSql, new { EmpID = empId, DT = nextMonth, Amount = transferredAmt }, transaction: trans);

                trans.Commit();
            }
            catch
            {
                trans.Rollback();
                throw;
            }
        }

        public async Task<List<DepartmentSalaryVoucherSummaryDto>> GetDepartmentSalaryVoucherSummariesAsync(int year, int month)
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            const string sql = @"
                SELECT
                    d.Name,
                    ISNULL(d.AccruedAccNo, '') AS AccruedAccNo,
                    ISNULL(d.SalaryAccNo, '') AS SalaryAccNo,
                    ISNULL(d.AccruedFoodAccNo, '') AS AccruedFoodAccNo,
                    ISNULL(d.AccruedUnionAccNo, '') AS AccruedUnionAccNo,
                    ISNULL(d.SchAccNo, '') AS SchAccNo,
                    ISNULL(d.AccruedEOBIAccNo, '') AS AccruedEOBIAccNo,
                    ISNULL(d.TaxAccNo, '') AS TaxAccNo,
                    ISNULL(d.OnePercentAccNo, '') AS OnePercentAccNo,
                    t.DeptID,
                    t.TotalAmt,
                    t.SchAmt,
                    t.LunchAmt,
                    t.UnionAmt,
                    t.BalanceAmt,
                    t.ShortAmt,
                    t.LongAmt,
                    t.EOBIAmt,
                    t.TaxAmt,
                    t.OTAmt,
                    t.DedOnePercentAmt,
                    t.ZeroAbsentBonus,
                    t.GPHrsAmt
                FROM (
                    SELECT
                        DeptID,
                        SUM(ISNULL(Total,0) - ISNULL(OAmt,0) - ISNULL(ZeroAbsentBonus,0) - ISNULL(GPHrsAmt,0)) AS TotalAmt,
                        SUM(ISNULL(Bonus,0)) AS SchAmt,
                        SUM(ISNULL(Lunch,0)) AS LunchAmt,
                        SUM(ISNULL(UnionFund,0)) AS UnionAmt,
                        SUM(ISNULL(Balance,0)) AS BalanceAmt,
                        SUM(ISNULL(ShortTerm,0)) AS ShortAmt,
                        SUM(ISNULL(LongTerm,0)) AS LongAmt,
                        SUM(ISNULL(EOBI,0)) AS EOBIAmt,
                        SUM(ISNULL(Tax,0)) AS TaxAmt,
                        SUM(ISNULL(OAmt,0)) AS OTAmt,
                        SUM(ISNULL(Fine,0)) AS DedOnePercentAmt,
                        SUM(ISNULL(ZeroAbsentBonus,0)) AS ZeroAbsentBonus,
                        SUM(ISNULL(GPHrsAmt,0)) AS GPHrsAmt
                    FROM VMonthlySalaries
                    WHERE MONTH(DT) = @Month AND YEAR(DT) = @Year
                    GROUP BY DeptID
                ) t
                INNER JOIN Departments d ON t.DeptID = d.DeptID
                WHERE ISNULL(d.AccruedAccNo, '') <> ''
                  AND ISNULL(d.SalaryAccNo, '') <> ''
                  AND ISNULL(d.SchAccNo, '') <> ''
                  AND ISNULL(d.OnePercentAccNo, '') <> ''";

            var list = await db.QueryAsync<DepartmentSalaryVoucherSummaryDto>(sql, new { Month = month, Year = year });
            return list.AsList();
        }

        public async Task<(string ShortTermAccNo, string LongTermAccNo)> GetSalaryVoucherGeneralAccountsAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            string stAccSql = "SELECT ISNULL(DataValue, '') FROM GeneralData WHERE DataName = 'EmpShortTermAccNo'";
            string ltAccSql = "SELECT ISNULL(DataValue, '') FROM GeneralData WHERE DataName = 'EmpLongTermAccNo'";
            string stAccNo = (await db.ExecuteScalarAsync<string>(stAccSql)) ?? "";
            string ltAccNo = (await db.ExecuteScalarAsync<string>(ltAccSql)) ?? "";
            return (stAccNo, ltAccNo);
        }

        public async Task PopulatePrintSalaryTableAsync(int year, int month, bool isExternal, List<SalarySheetRowModel> rows)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            if (db.State != ConnectionState.Open) db.Open();

            DateTime dtMonthStart = new DateTime(year, month, 1);
            decimal hrsMultiple = isExternal ? 8m : 1m;

            using IDbTransaction trans = db.BeginTransaction();
            try
            {
                await db.ExecuteAsync("DELETE FROM PrintSalary", transaction: trans, commandTimeout: 180);

                if (rows != null && rows.Count > 0)
                {
                    const string insertSql = @"
                        INSERT INTO PrintSalary
                            (EmpID, EmpName, BSal, Rate, ADays, AAmt, AAllow, AAllowAmt, SDays, SAmt, Leaves, LeaveAmt,
                             OHrs, OAmt, LHrs, LAmt, Total, Tax, NetTtl, Paid, LongTerm, AdvSal, SocialAmt, Fine, Bonus,
                             Balance, AdvPer, DT, PrevLTLoan, CasualLeaves, SickLeaves, AnnualLeaves, CompensatoryLeaves,
                             WPLeaves, MaternityLeaves, HrsPerDay, EOBI, SundayOTHrs, SundayOTRate, FixAllowance,
                             HoldSalaryAmt, PresentDays, LeaveDays, LateComingHrs, ShortHrs, AmtPaid, GPHrs, GPHrsAmt,
                             DeptID, OTDinnerCount, OTDinnerAmount, DedOnePercent, PerformanceDedAmt, RejectionDedAmt,
                             ShortHrsAmt, ZeroAbsentBonus, OTHrs_Original, LateHrs_Original, OTHrs_Net, LateHrs_Net)
                        VALUES
                            (@EmpID, @EmpName, @BSal, @Rate, @ADays, @AAmt, @AAllow, @AAllowAmt, @SDays, @SAmt, @Leaves, @LeaveAmt,
                             @OHrs, @OAmt, @LHrs, @LAmt, @Total, @Tax, @NetTtl, @Paid, @LongTerm, @AdvSal, @SocialAmt, @Fine, @Bonus,
                             @Balance, @AdvPer, @DT, @PrevLTLoan, @CasualLeaves, @SickLeaves, @AnnualLeaves, @CompensatoryLeaves,
                             @WPLeaves, @MaternityLeaves, @HrsPerDay, @EOBI, @SundayOTHrs, @SundayOTRate, @FixAllowance,
                             @HoldSalaryAmt, @PresentDays, @LeaveDays, @LateComingHrs, @ShortHrs, @AmtPaid, @GPHrs, @GPHrsAmt,
                             @DeptID, @OTDinnerCount, @OTDinnerAmount, @DedOnePercent, @PerformanceDedAmt, @RejectionDedAmt,
                             @ShortHrsAmt, @ZeroAbsentBonus, @OTHrs_Original, @LateHrs_Original, @OTHrs_Net, @LateHrs_Net)";

                    foreach (var row in rows)
                    {
                        await db.ExecuteAsync(insertSql, new
                        {
                            EmpID = row.EmpID,
                            EmpName = row.EmpName,
                            BSal = (double)row.BasicSalary,
                            Rate = (double)Math.Round(row.DailyRate / hrsMultiple, 2, MidpointRounding.AwayFromZero),
                            ADays = row.DisplayAbsentDays != 0 ? row.DisplayAbsentDays * (double)hrsMultiple : row.AbsentDays * (double)hrsMultiple,
                            AAmt = (double)row.AbsentDeductionAmount,
                            AAllow = (double)row.AbsentAllowed,
                            AAllowAmt = (double)row.AbsentAllowedAmount,
                            SDays = row.LegacySalHrs != 0 ? row.LegacySalHrs : row.EarnedDays,
                            SAmt = (double)row.EarnedSalary,
                            Leaves = (row.LeaveDays * (double)hrsMultiple).ToString(),
                            LeaveAmt = 0.0,
                            OHrs = MinsToTime(row.OTHours),
                            OAmt = (double)row.OTAmount,
                            LHrs = MinsToTime(row.LegacyLateHrs != 0 ? row.LegacyLateHrs : row.LateComingHrs),
                            LAmt = (double)row.LateAmount,
                            Total = (double)row.GrossEarnings,
                            Tax = (double)row.TaxDeduction,
                            NetTtl = (double)row.NetEarnings,
                            Paid = (double)row.ShortTermAdvanceDeduction,
                            LongTerm = (double)row.LongTermLoanDeduction,
                            AdvSal = (double)row.AdvSalaryPaid,
                            SocialAmt = 0.0,
                            Fine = (double)row.FineDeduction,
                            Bonus = 0.0,
                            Balance = (double)row.NetPayable,
                            AdvPer = 0.0,
                            DT = dtMonthStart,
                            PrevLTLoan = (double)row.PrevLTLoanBalance,
                            CasualLeaves = (byte)row.CasualLeaves,
                            SickLeaves = (byte)row.SickLeaves,
                            AnnualLeaves = (byte)row.AnnualLeaves,
                            CompensatoryLeaves = (byte)row.CompensatoryLeaves,
                            WPLeaves = (byte)row.WPLeaves,
                            MaternityLeaves = (byte)row.MaternityLeaves,
                            HrsPerDay = (float)row.HrsPerDay,
                            EOBI = (double)row.EOBIDeduction,
                            SundayOTHrs = (float)row.SundayOTHrs,
                            SundayOTRate = (float)row.SundayOTRate,
                            FixAllowance = (int)row.FixAllowance,
                            HoldSalaryAmt = (int)row.HoldSalaryAmt,
                            PresentDays = (float)(row.EarnedDays - row.LeaveDays),
                            LeaveDays = (float)row.LeaveDays,
                            LateComingHrs = (float)row.LateComingHrs,
                            ShortHrs = (float)row.ShortHoursOnly,
                            AmtPaid = (int)row.AmtPaid,
                            GPHrs = (float)row.GPHrs,
                            GPHrsAmt = (float)row.GPHrsDeduction,
                            DeptID = row.DeptID,
                            OTDinnerCount = row.OTDinnerCount,
                            OTDinnerAmount = (int)row.OTDinnerAmount,
                            DedOnePercent = (int)row.DedOnePercent,
                            PerformanceDedAmt = 0,
                            RejectionDedAmt = 0,
                            ShortHrsAmt = (float)row.ShortAmount,
                            ZeroAbsentBonus = (int)row.ZeroAbsentBonus,
                            OTHrs_Original = (float)row.OTHrs_Original,
                            LateHrs_Original = (float)row.LateHrs_Original,
                            OTHrs_Net = (float)row.OTHrs_Net,
                            LateHrs_Net = (float)row.LateHrs_Net
                        }, transaction: trans, commandTimeout: 180);
                    }
                }

                trans.Commit();
            }
            catch
            {
                trans.Rollback();
                throw;
            }
        }
    }
}
