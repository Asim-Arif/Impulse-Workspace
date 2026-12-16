using Dapper;
using DataAccessLibrary.Interface.Payroll;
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
    public class EmployeeDashboardDataAccess : IEmployeeDashboardDataAccess
    {
        private readonly string _connectionString;

        public EmployeeDashboardDataAccess(IConfiguration config)
        {
            _connectionString = config.GetConnectionString("DefaultConnection") ?? string.Empty;
        }

        public async Task<EmployeeDashboardFactorySummary> GetFactorySummaryAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var today = DateTime.Today;

            const string sql = @"
                SELECT
                    (SELECT COUNT(EmpID) FROM dbo.Employees WHERE ISNULL(Active, 0) = 1) AS ActiveEmployees,
                    (SELECT COUNT(Attendance) FROM dbo.AttendanceSheet WHERE CAST(DT AS DATE) = @Today AND Attendance = 1) AS PresentToday,
                    (SELECT ISNULL(SUM(CAST(StartingSalary AS DECIMAL(18,2))), 0) FROM dbo.Employees WHERE ISNULL(Active, 0) = 1) AS TotalMonthlySalary,
                    (SELECT ISNULL(SUM(CAST(Amount AS DECIMAL(18,2))), 0) FROM dbo.Advances WHERE Type = 0 AND MONTH(DT) = @CurMonth AND YEAR(DT) = @CurYear) AS TotalTempLoan,
                    (
                        (SELECT ISNULL(SUM(CAST(Amount AS DECIMAL(18,2))), 0) FROM dbo.Advances WHERE Type = 1)
                        -
                        (SELECT ISNULL(SUM(CAST(AmtClrd AS DECIMAL(18,2))), 0) FROM dbo.AmtCleared)
                    ) AS TotalPermanentLoan;";

            return await db.QueryFirstOrDefaultAsync<EmployeeDashboardFactorySummary>(sql, new
            {
                Today = today,
                CurMonth = today.Month,
                CurYear = today.Year
            }) ?? new EmployeeDashboardFactorySummary();
        }

        public async Task<List<EmployeeDashboardLookupItem>> GetEmployeesAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);

            const string sql = @"
                SELECT
                    ISNULL(empid, '') AS EmpID,
                    ISNULL(name, '') AS Name,
                    ISNULL(fname, '') AS FName,
                    ISNULL(Designation, '') AS Designation,
                    ISNULL(DeptName, '') AS DeptName,
                    ISNULL(Active, 0) AS Active
                FROM dbo.VEmp
                WHERE empid IS NOT NULL AND LTRIM(RTRIM(empid)) <> ''
                ORDER BY empid;";

            return (await db.QueryAsync<EmployeeDashboardLookupItem>(sql)).AsList();
        }

        public async Task<EmployeeDashboardProfile?> GetEmployeeDashboardAsync(string empId, int year, int month)
        {
            if (string.IsNullOrWhiteSpace(empId))
                return null;

            using IDbConnection db = new SqlConnection(_connectionString);
            var today = DateTime.Today;
            var monthStart = new DateTime(year, month, 1);
            var monthEnd = monthStart.AddMonths(1).AddDays(-1);

            const string sql = @"
                -- 1. Core profile
                SELECT TOP (1)
                    ISNULL(empid, '') AS EmpID,
                    ISNULL(name, '') AS Name,
                    ISNULL(fname, '') AS FName,
                    ISNULL(Designation, '') AS Designation,
                    ISNULL(DeptName, '') AS DeptName,
                    ISNULL(Phone1, '') AS Phone1,
                    ISNULL(Phone2, '') AS Phone2,
                    JoinDate,
                    ISNULL(CAST(StartingSalary AS DECIMAL(18,2)), 0) AS StartingSalary,
                    ISNULL(Address, '') AS Address,
                    ISNULL(Active, 0) AS Active,
                    EmpPic
                FROM dbo.VEmp
                WHERE empid = @EmpID;

                -- 2. Last salary & OT
                SELECT TOP (1)
                    ISNULL(CAST(Total AS DECIMAL(18,2)), 0) - ISNULL(CAST(OAmt AS DECIMAL(18,2)), 0) AS LastSalary,
                    ISNULL(CAST(OAmt AS DECIMAL(18,2)), 0) AS LastOverTime
                FROM dbo.MonthlySalaries
                WHERE EmpID = @EmpID
                ORDER BY EntryID DESC;

                -- 3. Today's attendance status
                SELECT TOP (1) Attendance
                FROM dbo.AttendanceSheet
                WHERE EmpID = @EmpID AND CAST(DT AS DATE) = @Today;

                -- 4. Loans summary
                SELECT
                    (SELECT ISNULL(SUM(CAST(Amount AS DECIMAL(18,2))), 0) FROM dbo.Advances WHERE EmpID = @EmpID AND Type = 1)
                    -
                    (SELECT ISNULL(SUM(CAST(AmtClrd AS DECIMAL(18,2))), 0) FROM dbo.AmtCleared WHERE EmpID = @EmpID) AS LoanBalance,
                    ISNULL((SELECT TOP (1) CAST(DAmount AS DECIMAL(18,2)) FROM dbo.Advances WHERE EmpID = @EmpID AND Type = 1 ORDER BY EntryID DESC), 0) AS LoanRepayment,
                    ISNULL((SELECT SUM(CAST(Amount AS DECIMAL(18,2))) FROM dbo.Advances WHERE EmpID = @EmpID AND Type = 0 AND MONTH(DT) = @Month AND YEAR(DT) = @Year), 0) AS TempLoan;

                -- 5. Guarantor
                SELECT TOP (1)
                    ISNULL(g.strFullName, '') AS GuarantorName,
                    ISNULL(g.strPhoneNo, '') AS GuarantorPhone,
                    ISNULL(g.strCellNo, '') AS GuarantorCell,
                    ISNULL(g.strKnownBy, '') AS GuarantorKnownBy
                FROM dbo.Employees e
                INNER JOIN dbo.GuarantorList_Imported g ON e.intGuarantorID = g.intGuarantorId
                WHERE e.EmpID = @EmpID;

                -- 6. Latest Review
                SELECT TOP (1) DT AS LatestReviewDate, ISNULL(Review, '') AS LatestReview
                FROM dbo.EmpReviews
                WHERE EmpID = @EmpID
                ORDER BY EntryID DESC;

                -- 7. Notices
                SELECT DT, ISNULL(Notice, '') AS Notice
                FROM dbo.EmpNotices
                WHERE EmpID = @EmpID
                ORDER BY DT DESC, EntryID DESC;

                -- 8. Salary History
                SELECT DT, ISNULL(CAST(Salary AS DECIMAL(18,2)), 0) AS Salary
                FROM dbo.VSalaryLedger
                WHERE empid = @EmpID
                ORDER BY DT ASC;

                -- 9. Holidays in selected month
                SELECT CAST(DT AS DATE) AS DT
                FROM dbo.Holidays
                WHERE MONTH(DT) = @Month AND YEAR(DT) = @Year;

                -- 10. Attendance times in selected month
                SELECT CAST(DT AS DATE) AS DT, ISNULL(FirstInTime, '') AS FirstInTime, ISNULL(SecondOutTime, '') AS SecondOutTime, ISNULL(OTHrs, 0) AS OTHrs
                FROM dbo.VEmpTimes2
                WHERE empid = @EmpID AND MONTH(DT) = @Month AND YEAR(DT) = @Year;

                -- 11. Monthly KPI aggregates
                SELECT
                    (SELECT COUNT(Attendance) FROM dbo.AttendanceSheet WHERE EmpID = @EmpID AND MONTH(DT) = @Month AND YEAR(DT) = @Year AND Attendance = 1) AS Presents,
                    (SELECT COUNT(EmpID) FROM dbo.Leaves WHERE EmpID = @EmpID AND MONTH(DT) = @Month AND YEAR(DT) = @Year) AS Leaves,
                    ISNULL((SELECT SUM(CAST(LateHours AS FLOAT)) FROM dbo.AttendanceSheet WHERE EmpID = @EmpID AND MONTH(DT) = @Month AND YEAR(DT) = @Year), 0) AS TotalLateHours,
                    ISNULL((SELECT SUM(CAST(PayableHrs AS FLOAT)) FROM dbo.EmpTimes WHERE ISNULL(OverTime, 0) = 1 AND EmpID = @EmpID AND MONTH(DT) = @Month AND YEAR(DT) = @Year), 0) AS TotalOverTimeHours;";

            using var multi = await db.QueryMultipleAsync(sql, new
            {
                EmpID = empId,
                Today = today,
                Month = month,
                Year = year
            });

            var profile = await multi.ReadFirstOrDefaultAsync<EmployeeDashboardProfile>();
            if (profile == null)
                return null;

            var lastSal = await multi.ReadFirstOrDefaultAsync<(decimal LastSalary, decimal LastOverTime)?>();
            if (lastSal.HasValue)
            {
                profile.LastSalary = lastSal.Value.LastSalary;
                profile.LastOverTime = lastSal.Value.LastOverTime;
            }

            var attToday = await multi.ReadFirstOrDefaultAsync<byte?>();
            profile.TodayStatus = attToday switch
            {
                1 => "Present",
                2 => "On Leave",
                _ => "Absent"
            };

            var loans = await multi.ReadFirstOrDefaultAsync<(decimal LoanBalance, decimal LoanRepayment, decimal TempLoan)?>();
            if (loans.HasValue)
            {
                profile.LoanBalance = loans.Value.LoanBalance;
                profile.LoanRepayment = loans.Value.LoanRepayment;
                profile.TempLoan = loans.Value.TempLoan;
            }

            var guarantor = await multi.ReadFirstOrDefaultAsync<(string GuarantorName, string GuarantorPhone, string GuarantorCell, string GuarantorKnownBy)?>();
            if (guarantor.HasValue)
            {
                profile.GuarantorName = guarantor.Value.GuarantorName;
                profile.GuarantorPhone = guarantor.Value.GuarantorPhone;
                profile.GuarantorCell = guarantor.Value.GuarantorCell;
                profile.GuarantorKnownBy = guarantor.Value.GuarantorKnownBy;
            }

            var review = await multi.ReadFirstOrDefaultAsync<(DateTime? LatestReviewDate, string LatestReview)?>();
            if (review.HasValue)
            {
                profile.LatestReviewDate = review.Value.LatestReviewDate;
                profile.LatestReview = review.Value.LatestReview;
            }

            profile.Notices = (await multi.ReadAsync<EmployeeDashboardNoticeRow>()).AsList();
            profile.SalaryHistory = (await multi.ReadAsync<EmployeeDashboardSalaryHistoryRow>()).AsList();

            var holidays = (await multi.ReadAsync<DateTime>()).Select(d => d.Date).ToHashSet();
            var timeRows = (await multi.ReadAsync<(DateTime DT, string FirstInTime, string SecondOutTime, double OTHrs)>())
                .GroupBy(x => x.DT.Date)
                .ToDictionary(g => g.Key, g => g.First());

            var days = new List<EmployeeDashboardAttendanceRow>();
            for (var d = monthStart; d <= monthEnd; d = d.AddDays(1))
            {
                timeRows.TryGetValue(d, out var t);
                days.Add(new EmployeeDashboardAttendanceRow
                {
                    DT = d,
                    IsHoliday = holidays.Contains(d),
                    FirstInTime = t.FirstInTime ?? string.Empty,
                    SecondOutTime = t.SecondOutTime ?? string.Empty,
                    OTHrs = Math.Round(t.OTHrs, 1)
                });
            }
            profile.AttendanceDays = days;

            var kpi = await multi.ReadFirstOrDefaultAsync<(int Presents, int Leaves, double TotalLateHours, double TotalOverTimeHours)>();
            profile.Presents = kpi.Presents;
            profile.Leaves = kpi.Leaves;
            profile.TotalLateHours = kpi.TotalLateHours;
            profile.TotalOverTimeHours = Math.Round(kpi.TotalOverTimeHours, 4);

            // Absent calculation matching frmEmpDashBoard.frm
            int daysInMonth = DateTime.DaysInMonth(year, month);
            if (today < monthEnd && today.Year == year && today.Month == month)
            {
                int sundaysUpToToday = CountSundays(year, month, today.Day);
                int holidaysUpToToday = holidays.Count(h => h.Day <= today.Day);
                profile.Absents = Math.Max(0, today.Day - (profile.Presents + holidaysUpToToday + sundaysUpToToday));
            }
            else if (monthStart > today)
            {
                profile.Absents = 0;
            }
            else
            {
                int totalSundays = CountSundays(year, month, daysInMonth);
                profile.Absents = Math.Max(0, daysInMonth - (profile.Presents + holidays.Count + totalSundays));
            }

            return profile;
        }

        private static int CountSundays(int year, int month, int upToDay)
        {
            int count = 0;
            for (int day = 1; day <= upToDay; day++)
            {
                if (new DateTime(year, month, day).DayOfWeek == DayOfWeek.Sunday)
                    count++;
            }
            return count;
        }
    }
}
