using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Impulse.Components.Payroll;
using Impulse.Constants;
using Impulse.Services;
using Impulse.Services.Payroll;
using Impulse.Shared.Components;
using Microsoft.AspNetCore.Components;
using Radzen;

namespace Impulse.Pages.Payroll.Reports
{
    public partial class PayrollReportsDashboard : ComponentBase
    {
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;
        [Inject] private NotificationService NotificationService { get; set; } = default!;
        [Inject] private NavigationManager NavigationManager { get; set; } = default!;
        [Inject] private IDBHelperService DbHelper { get; set; } = default!;

        [Parameter, SupplyParameterFromQuery]
        public string? ReturnUrl { get; set; }

        private string SearchText { get; set; } = string.Empty;
        private bool ShowSSEOBIFilter { get; set; } = false;
        private bool FilterSocialSecurityOnly { get; set; } = false;
        private bool FilterEobiOnly { get; set; } = false;
        private List<PayrollReportCardItem> ReportItems { get; set; } = new();

        // Criteria Modal State
        private bool IsCriteriaModalOpen { get; set; } = false;
        private string CriteriaModalTitle { get; set; } = "Report Filter Criteria";
        private PayrollReportCardItem? ActiveReportItem { get; set; }

        // Monthly Attendance Register Modal State
        private bool IsMonthlyRegisterModalOpen { get; set; } = false;

        // Shared Date Modals Reference
        private DateRangeModal DateRangeModalRef { get; set; } = default!;
        private DateSingleModal DateSingleModalRef { get; set; } = default!;

        protected override async Task OnInitializedAsync()
        {
            try
            {
                string? val = await DbHelper.getGeneralDataValueAsync("ShowSSEOBIFilterOnPayrollReports");
                ShowSSEOBIFilter = string.Equals(val?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(val?.Trim(), "1", StringComparison.Ordinal);
            }
            catch
            {
                ShowSSEOBIFilter = false;
            }
        }

        protected override void OnInitialized()
        {
            ReportItems = new List<PayrollReportCardItem>
            {
                new PayrollReportCardItem
                {
                    Id = "emp-list-with-salary",
                    Title = "Employee List (With Salary)",
                    Description = "Prints complete roster of active employees with full salary figures.",
                    Category = "Employee Master Reports",
                    Icon = "fas fa-users-rectangle",
                    BadgeText = "rptEmpList.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.EmpList,
                    SelectionFormula = "{VEmp.Active}=True  AND {VEmp.TempDept}=False",
                    SocialField = "{VEmp.social}",
                    OldAgeField = "{VEmp.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "emp-list-without-salary",
                    Title = "Employee List (Without Salary)",
                    Description = "Prints complete roster of active employees excluding confidential salary information.",
                    Category = "Employee Master Reports",
                    Icon = "fas fa-address-book",
                    BadgeText = "rptEmpListWithoutSal.rpt",
                    BadgeClass = "bg-info text-dark",
                    ReportName = ReportNames.Payroll.EmpListWithoutSal,
                    SelectionFormula = "{VEmp.Active}=true  AND {VEmp.TempDept}=False",
                    SocialField = "{VEmp.social}",
                    OldAgeField = "{VEmp.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "terminated-employees",
                    Title = "Terminated Employees",
                    Description = "Report of employees terminated / inactivated within specified date range.",
                    Category = "Employee Master Reports",
                    Icon = "fas fa-user-times",
                    BadgeText = "TerminatedEmployees.rpt",
                    BadgeClass = "bg-danger text-white",
                    ReportName = ReportNames.Payroll.TerminatedEmployees,
                    RequiresDateRangeModal = true,
                    SocialField = "{Employees.social}",
                    OldAgeField = "{Employees.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "new-hired",
                    Title = "New Hired",
                    Description = "Report of newly hired employees joined within specified date range.",
                    Category = "Employee Master Reports",
                    Icon = "fas fa-user-plus",
                    BadgeText = "NewHiredEmployees.rpt",
                    BadgeClass = "bg-success text-white",
                    ReportName = ReportNames.Payroll.NewHiredEmployees,
                    RequiresDateRangeModal = true,
                    SocialField = "{Employees.social}",
                    OldAgeField = "{Employees.oldage}"
                },

                new PayrollReportCardItem
                {
                    Id = "salary-ledger",
                    Title = "Salary Ledger",
                    Description = "Detailed employee salary ledger statement by date range and department/employee.",
                    Category = "Salary Reports",
                    Icon = "fas fa-book-journal-whills",
                    BadgeText = "EmpSalaryLedger.rpt",
                    BadgeClass = "bg-warning text-dark",
                    ReportName = ReportNames.Payroll.EmpSalaryLedger,
                    RequiresFilterModal = true,
                    SocialField = "{VEmp.social}",
                    OldAgeField = "{VEmp.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "daily-attendance",
                    Title = "Daily Attendance",
                    Description = "Daily employee attendance report for a selected date.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-clipboard-user",
                    BadgeText = "DailyAttendance.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.DailyAttendanceByDate,
                    RequiresSingleDateModal = true,
                    SocialField = "{VEmpTimes2.Social}",
                    OldAgeField = "{VEmpTimes2.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "monthly-attendance-register",
                    Title = "Monthly Attendance Register",
                    Description = "Monthly attendance register by department, month, and year.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-calendar-alt",
                    BadgeText = "MonthlyAttendanceRegister.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.MonthlyAttendanceRegister,
                    SocialField = "{VPrintAttReg.Social}",
                    OldAgeField = "{VPrintAttReg.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "monthly-overtime-register",
                    Title = "Monthly Overtime Register",
                    Description = "Monthly overtime register by department, month, and year.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-clock",
                    BadgeText = "OverTimeMonthlyRegister.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.OverTimeMonthlyRegister,
                    SocialField = "{VPrintAttReg.Social}",
                    OldAgeField = "{VPrintAttReg.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "attendance-status",
                    Title = "Attendance Status",
                    Description = "Monthly employee attendance status summary report.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-calendar-check",
                    BadgeText = "MonthlyAttendanceStatus.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.MonthlyAttendanceStatus,
                    RequiresFilterModal = true,
                    SocialField = "{MonthlyAttendanceStatus_SP;1.Social}",
                    OldAgeField = "{MonthlyAttendanceStatus_SP;1.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "employee-wise-leaves",
                    Title = "Employee wise Leaves",
                    Description = "Detailed employee leave log by date range and department/employee.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-plane-departure",
                    BadgeText = "LeavesList.rpt",
                    BadgeClass = "bg-success text-white",
                    ReportName = ReportNames.Payroll.LeavesList,
                    RequiresFilterModal = true,
                    SocialField = "{Employees.social}",
                    OldAgeField = "{Employees.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "missing-outtime",
                    Title = "Missing Outtime",
                    Description = "Employee attendance records with missing out time or single time entries.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-user-clock",
                    BadgeText = "MissingAttendance.rpt",
                    BadgeClass = "bg-danger text-white",
                    ReportName = ReportNames.Payroll.MissingAttendance,
                    RequiresFilterModal = true,
                    SocialField = "{Employees.social}",
                    OldAgeField = "{Employees.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "late-attendance",
                    Title = "Late Attendance",
                    Description = "Department-wise employee late attendance report and details.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-user-clock",
                    BadgeText = "LateAttReportDeptwise.rpt",
                    BadgeClass = "bg-warning text-dark",
                    ReportName = ReportNames.Payroll.LateAttReportDeptwise,
                    RequiresFilterModal = true,
                    SocialField = "{Employees.social}",
                    OldAgeField = "{Employees.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "employee-targets",
                    Title = "Employee Targets",
                    Description = "Employee targets and performance report by date range and employee.",
                    Category = "Performance & Targets",
                    Icon = "fas fa-bullseye",
                    BadgeText = "Employees_Targets_Performance.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.EmployeesTargetsPerformance,
                    RequiresFilterModal = true,
                    SocialField = "{Employees_Targets_Report_SP;1.Social}",
                    OldAgeField = "{Employees_Targets_Report_SP;1.oldage}"
                },


                new PayrollReportCardItem
                {
                    Id = "absent-sheet",
                    Title = "Absent Sheet",
                    Description = "Monthly employee attendance absent sheet report and details.",
                    Category = "Attendance & Absents",
                    Icon = "fas fa-user-slash",
                    NavigationUrl = "/payroll/absent-sheet?returnUrl=/payroll/reports"
                },
                new PayrollReportCardItem
                {
                    Id = "social-security",
                    Title = "Social Security",
                    Description = "Monthly social security contributions and forms.",
                    Category = "Statutory & Government",
                    Icon = "fas fa-shield-alt",
                    NavigationUrl = "/payroll/social-security?returnUrl=/payroll/reports"
                },
                new PayrollReportCardItem
                {
                    Id = "eobi-sheet",
                    Title = "Old Age",
                    Description = "EOBI monthly old age benefit contribution report.",
                    Category = "Statutory & Government",
                    Icon = "fas fa-building-user",
                    NavigationUrl = "/payroll/eobi?returnUrl=/payroll/reports"
                },
                new PayrollReportCardItem
                {
                    Id = "emp-loan-balance",
                    Title = "Employees Loan Balance",
                    Description = "Current outstanding loan and advance balances for active employees.",
                    Category = "Loans & Advances",
                    Icon = "fas fa-hand-holding-usd",
                    BadgeText = "rptEmpLoanBalance.rpt",
                    BadgeClass = "bg-primary",
                    ReportName = ReportNames.Payroll.EmpLoanBalance,
                    SocialField = "{VLongTermBalance.social}",
                    OldAgeField = "{VLongTermBalance.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "emp-loan-balance-date",
                    Title = "Employees Loan Balance (Date)",
                    Description = "Active employee loan and advance balances as of a selected date.",
                    Category = "Loans & Advances",
                    Icon = "fas fa-calendar-day",
                    BadgeText = "rptEmpLoanBalance.rpt",
                    BadgeClass = "bg-info text-dark",
                    ReportName = ReportNames.Payroll.EmpLoanBalance,
                    RequiresSingleDateModal = true,
                    SocialField = "{VLongTermBalance.social}",
                    OldAgeField = "{VLongTermBalance.oldage}"
                },
                new PayrollReportCardItem
                {
                    Id = "emp-loan-balance-terminated",
                    Title = "Loan Balance (Terminated)",
                    Description = "Outstanding loan and advance balances for terminated / inactive employees.",
                    Category = "Loans & Advances",
                    Icon = "fas fa-user-minus",
                    BadgeText = "rptEmpLoanBalanceTerminated.rpt",
                    BadgeClass = "bg-danger text-white",
                    ReportName = ReportNames.Payroll.EmpLoanBalanceTerminated,
                    SocialField = "{VLongTermBalance.social}",
                    OldAgeField = "{VLongTermBalance.oldage}"
                }
            };
        }

        private IEnumerable<PayrollReportCardItem> FilteredReports =>
            string.IsNullOrWhiteSpace(SearchText)
                ? ReportItems
                : ReportItems.Where(r => r.Title.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                                         r.Description.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                                         r.Category.Contains(SearchText, StringComparison.OrdinalIgnoreCase));

        private async Task ExecuteReportAsync(PayrollReportCardItem item)
        {
            if (!string.IsNullOrEmpty(item.NavigationUrl))
            {
                NavigationManager.NavigateTo(item.NavigationUrl);
                return;
            }

            if (item.Id is "monthly-attendance-register" or "monthly-overtime-register")
            {
                ActiveReportItem = item;
                IsMonthlyRegisterModalOpen = true;
                StateHasChanged();
                return;
            }

            if (item.Id == "daily-attendance")
            {
                var res = await DateSingleModalRef.Show();
                if (!res.Success) return;

                try
                {
                    var request = new ReportRequest
                    {
                        ReportName = item.ReportName,
                        SelectionFormula = ApplyBenefitSelectionFormula(string.Empty, item),
                        Parameters = new Dictionary<string, object>
                        {
                            { "@DT", res.Date }
                        }
                    };

                    await ReportNavigationService.PrintReportAsync(request);
                }
                catch (Exception ex)
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Error,
                        Summary = "Report Execution Error",
                        Detail = ex.Message,
                        Duration = 5000
                    });
                }
                return;
            }

            if (item.Id is "emp-loan-balance" or "emp-loan-balance-date" or "emp-loan-balance-terminated")
            {
                bool isInactive = item.Id == "emp-loan-balance-terminated";
                bool pickDate = item.RequiresSingleDateModal;
                await PrintLoanBalanceAsync(isInactive, pickDate, item);
                return;
            }

            if (item.RequiresDateRangeModal)
            {
                var res = await DateRangeModalRef.Show();
                if (!res.Success) return;

                try
                {
                    string strSelection = item.Id == "new-hired"
                        ? $"{{Employees.JoinDate}} in Date({res.DateFrom.Year}, {res.DateFrom.Month}, {res.DateFrom.Day}) to Date({res.DateTo.Year}, {res.DateTo.Month}, {res.DateTo.Day})"
                        : $"{{VEmpLastInActiveDate.InActiveDT}} in Date({res.DateFrom.Year}, {res.DateFrom.Month}, {res.DateFrom.Day}) to Date({res.DateTo.Year}, {res.DateTo.Month}, {res.DateTo.Day})";
                    var request = new ReportRequest
                    {
                        ReportName = item.ReportName,
                        SelectionFormula = ApplyBenefitSelectionFormula(strSelection, item),
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "MainHeading", $"'{res.DateFrom:dd-MMM-yyyy} To {res.DateTo:dd-MMM-yyyy}'" }
                        }
                    };

                    await ReportNavigationService.PrintReportAsync(request);

                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Info,
                        Summary = "Generating Report",
                        Detail = $"Generating '{item.Title}'...",
                        Duration = 3000
                    });
                }
                catch (Exception ex)
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Error,
                        Summary = "Report Execution Error",
                        Detail = ex.Message,
                        Duration = 5000
                    });
                }
                return;
            }

            if (item.RequiresFilterModal)
            {
                ActiveReportItem = item;
                CriteriaModalTitle = $"{item.Title} Criteria";
                IsCriteriaModalOpen = true;
                StateHasChanged();
                return;
            }

            try
            {
                var request = new ReportRequest
                {
                    ReportName = item.ReportName,
                    SelectionFormula = ApplyBenefitSelectionFormula(item.SelectionFormula, item)
                };

                await ReportNavigationService.PrintReportAsync(request);

                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Info,
                    Summary = "Generating Report",
                    Detail = $"Generating '{item.Title}'...",
                    Duration = 3000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Execution Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
        }

        private async Task PrintLoanBalanceAsync(bool isInactive, bool pickDate, PayrollReportCardItem item)
        {
            DateTime targetDate = DateTime.Today;

            if (pickDate)
            {
                var res = await DateSingleModalRef.Show();
                if (!res.Success) return;
                targetDate = res.Date;
            }

            try
            {
                var request = new ReportRequest
                {
                    ReportName = isInactive
                        ? ReportNames.Payroll.EmpLoanBalanceTerminated
                        : ReportNames.Payroll.EmpLoanBalance,
                    SelectionFormula = ApplyBenefitSelectionFormula(string.Empty, item),
                    Parameters = new Dictionary<string, object>
                    {
                        { "@DT", targetDate },
                        { "@InActive", isInactive }
                    }
                };

                await ReportNavigationService.PrintReportAsync(request);

                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Info,
                    Summary = "Generating Report",
                    Detail = $"Generating '{item.Title}'...",
                    Duration = 3000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Execution Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
        }

        private async Task HandleCriteriaModalSubmitAsync(EmpIdAndDateRangeSelection selection)
        {
            if (ActiveReportItem == null) return;

            try
            {
                ReportRequest request;

                if (ActiveReportItem.Id == "attendance-status")
                {
                    var dtFrom = new DateTime(selection.DateFrom.Year, selection.DateFrom.Month, 1);
                    var dtTo = new DateTime(selection.DateFrom.Year, selection.DateFrom.Month, DateTime.DaysInMonth(selection.DateFrom.Year, selection.DateFrom.Month));

                    request = new ReportRequest
                    {
                        ReportName = ActiveReportItem.ReportName,
                        Parameters = new Dictionary<string, object>
                        {
                            { "@DTFrom", dtFrom },
                            { "@DTTo", dtTo },
                            { "@DeptID", selection.DeptID }
                        },
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "DateRange", $"'{dtFrom:dd-MMM-yyyy} to {dtTo:dd-MMM-yyyy}'" }
                        }
                    };
                }
                else if (ActiveReportItem.Id == "employee-wise-leaves")
                {
                    string strSelection = $"{{Employees.TempDept}}=False AND {{Leaves.DT}} in Date({selection.DateFrom.Year}, {selection.DateFrom.Month}, {selection.DateFrom.Day}) to Date({selection.DateTo.Year}, {selection.DateTo.Month}, {selection.DateTo.Day})";
                    if (selection.EmpID != "0")
                    {
                        strSelection += $" AND {{Employees.EmpID}}='{selection.EmpID}'";
                    }
                    else if (selection.DeptID != "0")
                    {
                        strSelection += $" AND {{Employees.DeptID}}='{selection.DeptID}'";
                    }

                    request = new ReportRequest
                    {
                        ReportName = ActiveReportItem.ReportName,
                        SelectionFormula = strSelection,
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "MainHeading", $"'{selection.DateFrom:dd-MMM-yyyy} to {selection.DateTo:dd-MMM-yyyy}'" }
                        }
                    };
                }
                else if (ActiveReportItem.Id == "missing-outtime")
                {
                    string strSelection = $"{{EmpTimes.DT}} in Date({selection.DateFrom.Year}, {selection.DateFrom.Month}, {selection.DateFrom.Day}) to Date({selection.DateTo.Year}, {selection.DateTo.Month}, {selection.DateTo.Day})";
                    if (selection.EmpID != "0")
                    {
                        strSelection += $" AND {{Employees.EmpID}}='{selection.EmpID}'";
                    }
                    else if (selection.DeptID != "0")
                    {
                        strSelection += $" AND {{Employees.DeptID}}='{selection.DeptID}'";
                    }

                    request = new ReportRequest
                    {
                        ReportName = ActiveReportItem.ReportName,
                        SelectionFormula = strSelection,
                        GroupSelectionFormula = "IsNull({EmpTimes.OutTime})=True OR Count({EmpTimes.EmpID}, {Employees.empid})=1",
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "MainHeading", $"'{selection.DateFrom:dd-MMM-yyyy} to {selection.DateTo:dd-MMM-yyyy}'" }
                        }
                    };
                }
                else if (ActiveReportItem.Id == "late-attendance")
                {
                    string strSelection = $"{{AttendanceSheet.DT}} in Date({selection.DateFrom.Year}, {selection.DateFrom.Month}, {selection.DateFrom.Day}) to Date({selection.DateTo.Year}, {selection.DateTo.Month}, {selection.DateTo.Day})";
                    if (selection.EmpID != "0")
                    {
                        strSelection += $" AND {{Employees.EmpID}}='{selection.EmpID}'";
                    }
                    else if (selection.DeptID != "0")
                    {
                        strSelection += $" AND {{Employees.DeptID}}='{selection.DeptID}'";
                    }

                    request = new ReportRequest
                    {
                        ReportName = ActiveReportItem.ReportName,
                        SelectionFormula = strSelection,
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "MainHeading", $"'{selection.DateFrom:dd-MMM-yyyy} To {selection.DateTo:dd-MMM-yyyy}'" }
                        }
                    };
                }
                else if (ActiveReportItem.Id == "employee-targets")
                {
                    string strSelection = string.Empty;
                    if (selection.EmpID != "0")
                    {
                        strSelection = $"{{Employees_Targets_Report_SP;1.EmpID}}='{selection.EmpID}'";
                    }

                    request = new ReportRequest
                    {
                        ReportName = ActiveReportItem.ReportName,
                        SelectionFormula = strSelection,
                        Parameters = new Dictionary<string, object>
                        {
                            { "@DTFrom", selection.DateFrom },
                            { "@DTTo", selection.DateTo }
                        }
                    };
                }
                else
                {
                    string strCondition = $"{{MonthlySalaries.DT}} in Date({selection.DateFrom.Year}, {selection.DateFrom.Month}, {selection.DateFrom.Day}) to Date({selection.DateTo.Year}, {selection.DateTo.Month}, {selection.DateTo.Day})";
                    if (selection.EmpID != "0")
                    {
                        strCondition += $" AND {{VEmp.EmpID}}='{selection.EmpID}'";
                    }
                    else if (selection.DeptID != "0")
                    {
                        strCondition += $" AND {{VEmp.DeptID}}='{selection.DeptID}'";
                    }

                    request = new ReportRequest
                    {
                        ReportName = ActiveReportItem.ReportName,
                        SelectionFormula = strCondition
                    };
                }

                request.SelectionFormula = ApplyBenefitSelectionFormula(request.SelectionFormula, ActiveReportItem);

                IsCriteriaModalOpen = false;
                StateHasChanged();

                await ReportNavigationService.PrintReportAsync(request);

                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Info,
                    Summary = "Generating Report",
                    Detail = $"Generating '{ActiveReportItem.Title}'...",
                    Duration = 3000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Execution Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
        }

        private async Task HandleMonthlyRegisterSubmitAsync(MonthlyAttendanceRegisterSelection selection)
        {
            try
            {
                var dtFrom = new DateTime(selection.Year, selection.Month, 1);
                var dtTo = dtFrom.AddMonths(1).AddDays(-1);

                ReportRequest request;
                if (ActiveReportItem?.Id == "monthly-overtime-register")
                {
                    request = new ReportRequest
                    {
                        ReportName = ReportNames.Payroll.OverTimeMonthlyRegister,
                        SelectionFormula = ApplyBenefitSelectionFormula(string.Empty, ActiveReportItem),
                        Parameters = new Dictionary<string, object>
                        {
                            { "@DTFrom", dtFrom },
                            { "@DTTo", dtTo },
                            { "@AttGate", "" },
                            { "@ReportType", 0 },
                            { "@MainUnit", "" },
                            { "@DeptID", selection.DeptID == "0" ? "" : selection.DeptID },
                            { "@EmpID", "" }
                        },
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "ForMonth", $"'{dtFrom:MMM,yyyy}'" }
                        }
                    };
                }
                else
                {
                    request = new ReportRequest
                    {
                        ReportName = ReportNames.Payroll.MonthlyAttendanceRegister,
                        SelectionFormula = ApplyBenefitSelectionFormula(string.Empty, ActiveReportItem),
                        Parameters = new Dictionary<string, object>
                        {
                            { "@DTFrom", dtFrom },
                            { "@DTTo", dtTo },
                            { "@DeptID", selection.DeptID }
                        },
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "ForMonth", $"'{dtFrom:MMM, yyyy}'" }
                        }
                    };
                }

                IsMonthlyRegisterModalOpen = false;
                StateHasChanged();

                await ReportNavigationService.PrintReportAsync(request);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Execution Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
        }

        private string ApplyBenefitSelectionFormula(string? existingFormula, PayrollReportCardItem? item)
        {
            string baseFormula = existingFormula ?? string.Empty;
            if (!ShowSSEOBIFilter || item == null) return baseFormula;
            if (!FilterSocialSecurityOnly && !FilterEobiOnly) return baseFormula;

            var extraConditions = new List<string>();
            if (FilterSocialSecurityOnly && !string.IsNullOrWhiteSpace(item.SocialField))
            {
                extraConditions.Add($"{item.SocialField}=True");
            }
            if (FilterEobiOnly && !string.IsNullOrWhiteSpace(item.OldAgeField))
            {
                extraConditions.Add($"{item.OldAgeField}=True");
            }

            if (!extraConditions.Any()) return baseFormula;

            string benefitClause = string.Join(" AND ", extraConditions);
            return string.IsNullOrWhiteSpace(baseFormula)
                ? benefitClause
                : $"({baseFormula}) AND {benefitClause}";
        }

        private void GoBack()
        {
            if (!string.IsNullOrEmpty(ReturnUrl))
            {
                NavigationManager.NavigateTo(ReturnUrl);
            }
            else
            {
                NavigationManager.NavigateTo("/payroll/dashboard");
            }
        }
    }

    public class PayrollReportCardItem
    {
        public string Id { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string Category { get; set; } = "General";
        public string Icon { get; set; } = "fas fa-file-pdf";
        public string BadgeText { get; set; } = string.Empty;
        public string BadgeClass { get; set; } = "bg-secondary";
        public string ReportName { get; set; } = string.Empty;
        public string SelectionFormula { get; set; } = string.Empty;
        public string NavigationUrl { get; set; } = string.Empty;
        public bool RequiresFilterModal { get; set; } = false;
        public bool RequiresDateRangeModal { get; set; } = false;
        public bool RequiresSingleDateModal { get; set; } = false;
        public string SocialField { get; set; } = string.Empty;
        public string OldAgeField { get; set; } = string.Empty;
    }
}

