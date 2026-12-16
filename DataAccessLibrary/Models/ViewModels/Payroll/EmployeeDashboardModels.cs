using System;
using System.Collections.Generic;

namespace DataAccessLibrary.Models.ViewModels.Payroll
{
    public class EmployeeDashboardFactorySummary
    {
        public int ActiveEmployees { get; set; }
        public int PresentToday { get; set; }
        public int AbsentToday => Math.Max(0, ActiveEmployees - PresentToday);
        public decimal TotalMonthlySalary { get; set; }
        public decimal TotalTempLoan { get; set; }
        public decimal TotalPermanentLoan { get; set; }
    }

    public class EmployeeDashboardLookupItem
    {
        public string EmpID { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string FName { get; set; } = string.Empty;
        public string Designation { get; set; } = string.Empty;
        public string DeptName { get; set; } = string.Empty;
        public bool Active { get; set; } = true;
    }

    public class EmployeeDashboardProfile
    {
        public string EmpID { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string FName { get; set; } = string.Empty;
        public string Designation { get; set; } = string.Empty;
        public string DeptName { get; set; } = string.Empty;
        public string Phone1 { get; set; } = string.Empty;
        public string Phone2 { get; set; } = string.Empty;
        public DateTime? JoinDate { get; set; }
        public decimal StartingSalary { get; set; }
        public string Address { get; set; } = string.Empty;
        public bool Active { get; set; }
        public byte[]? EmpPic { get; set; }

        public decimal LastSalary { get; set; }
        public decimal LastOverTime { get; set; }
        public string TodayStatus { get; set; } = "Absent";

        public decimal LoanBalance { get; set; }
        public decimal LoanRepayment { get; set; }
        public decimal TempLoan { get; set; }

        public string GuarantorName { get; set; } = string.Empty;
        public string GuarantorPhone { get; set; } = string.Empty;
        public string GuarantorCell { get; set; } = string.Empty;
        public string GuarantorKnownBy { get; set; } = string.Empty;

        public DateTime? LatestReviewDate { get; set; }
        public string LatestReview { get; set; } = string.Empty;

        public List<EmployeeDashboardNoticeRow> Notices { get; set; } = new();
        public List<EmployeeDashboardSalaryHistoryRow> SalaryHistory { get; set; } = new();
        public List<EmployeeDashboardAttendanceRow> AttendanceDays { get; set; } = new();

        public int Presents { get; set; }
        public int Absents { get; set; }
        public int Leaves { get; set; }
        public double TotalLateHours { get; set; }
        public double TotalOverTimeHours { get; set; }
    }

    public class EmployeeDashboardNoticeRow
    {
        public DateTime? DT { get; set; }
        public string Notice { get; set; } = string.Empty;
    }

    public class EmployeeDashboardSalaryHistoryRow
    {
        public DateTime? DT { get; set; }
        public decimal Salary { get; set; }
    }

    public class EmployeeDashboardAttendanceRow
    {
        public DateTime DT { get; set; }
        public string DayLabel => DT.ToString("dd-dddd");
        public bool IsSunday => DT.DayOfWeek == DayOfWeek.Sunday;
        public bool IsHoliday { get; set; }
        public string FirstInTime { get; set; } = string.Empty;
        public string SecondOutTime { get; set; } = string.Empty;
        public double OTHrs { get; set; }
    }
}
