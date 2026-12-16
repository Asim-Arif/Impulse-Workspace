using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Constants;
using Impulse.Services;
using Microsoft.AspNetCore.Components;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Pages.Payroll.EmployeeDashboard
{
    public partial class EmployeeDashboard : ComponentBase
    {
        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        [SupplyParameterFromQuery(Name = "empId")]
        public string? QueryEmpId { get; set; }

        private EmployeeDashboardFactorySummary FactorySummary { get; set; } = new();
        private List<EmployeeDashboardLookupItem> Employees { get; set; } = new();
        private EmployeeDashboardLookupItem? SelectedEmployee { get; set; }
        private EmployeeDashboardProfile? Profile { get; set; }

        private int SelectedYear { get; set; } = DateTime.Today.Year;
        private int SelectedMonth { get; set; } = DateTime.Today.Month;
        private string SelectedMonthValue => $"{SelectedYear:D4}-{SelectedMonth:D2}";

        private bool IsLoadingProfile { get; set; } = false;
        private string? PhotoDataUri { get; set; }

        protected override async Task OnInitializedAsync()
        {
            try
            {
                var summaryTask = DashboardService.GetFactorySummaryAsync();
                var employeesTask = DashboardService.GetEmployeesAsync();
                await Task.WhenAll(summaryTask, employeesTask);

                FactorySummary = summaryTask.Result;
                Employees = employeesTask.Result;

                if (!string.IsNullOrWhiteSpace(QueryEmpId))
                {
                    SelectedEmployee = Employees.FirstOrDefault(e =>
                        string.Equals(e.EmpID, QueryEmpId.Trim(), StringComparison.OrdinalIgnoreCase));
                    if (SelectedEmployee != null)
                    {
                        await RefreshDashboardAsync();
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Initialization Error", ex.Message);
            }
        }

        private Task<IEnumerable<EmployeeDashboardLookupItem>> SearchEmployeesAsync(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<EmployeeDashboardLookupItem>>(Employees);

            var term = searchText.Trim();
            var matches = Employees.Where(e =>
                e.EmpID.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                e.Name.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                e.FName.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                e.Designation.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                e.DeptName.Contains(term, StringComparison.OrdinalIgnoreCase));

            return Task.FromResult(matches);
        }

        private void OnMonthChanged(ChangeEventArgs e)
        {
            var val = e.Value?.ToString();
            if (!string.IsNullOrWhiteSpace(val) && DateTime.TryParse($"{val}-01", out var parsed))
            {
                SelectedYear = parsed.Year;
                SelectedMonth = parsed.Month;
            }
        }

        private async Task RefreshDashboardAsync()
        {
            if (SelectedEmployee == null || string.IsNullOrWhiteSpace(SelectedEmployee.EmpID))
            {
                NotificationService.ShowWarning("Employee Required", "Please select an employee.");
                return;
            }

            IsLoadingProfile = true;
            await InvokeAsync(StateHasChanged);

            try
            {
                var profileTask = DashboardService.GetEmployeeDashboardAsync(SelectedEmployee.EmpID, SelectedYear, SelectedMonth);
                var summaryTask = DashboardService.GetFactorySummaryAsync();
                await Task.WhenAll(profileTask, summaryTask);

                Profile = profileTask.Result;
                FactorySummary = summaryTask.Result;

                if (Profile?.EmpPic != null && Profile.EmpPic.Length > 0)
                {
                    PhotoDataUri = $"data:image/jpeg;base64,{Convert.ToBase64String(Profile.EmpPic)}";
                }
                else
                {
                    PhotoDataUri = null;
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Load Error", ex.Message);
            }
            finally
            {
                IsLoadingProfile = false;
                await InvokeAsync(StateHasChanged);
            }
        }

        private async Task PrintProductivityReportAsync()
        {
            if (SelectedEmployee == null || string.IsNullOrWhiteSpace(SelectedEmployee.EmpID))
            {
                NotificationService.ShowWarning("Employee Required", "Please select an employee first.");
                return;
            }

            try
            {
                var dtFrom = new DateTime(SelectedYear, SelectedMonth, 1);
                var dtTo = dtFrom.AddMonths(1).AddDays(-1);
                string empId = SelectedEmployee.EmpID.Replace("'", "''");

                var req = new ReportRequest
                {
                    ReportName = "EmployeeProductivityReport.rpt",
                    SelectionFormula = $"{{VEmpProductivityReport.EmpID}}='{empId}' AND {{VEmpProductivityReport.DTOnly}} in Date({dtFrom:yyyy,MM,dd}) to Date({dtTo:yyyy,MM,dd})",
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "SubHeading", $"'{dtFrom:dd-MMM-yyyy} to {dtTo:dd-MMM-yyyy}'" }
                    }
                };

                await ReportNavigation.PrintReportAsync(req);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Report Error", ex.Message);
            }
        }

        private async Task PrintSalaryLedgerAsync()
        {
            if (SelectedEmployee == null || string.IsNullOrWhiteSpace(SelectedEmployee.EmpID))
            {
                NotificationService.ShowWarning("Employee Required", "Please select an employee first.");
                return;
            }

            try
            {
                string empId = SelectedEmployee.EmpID.Replace("'", "''");

                var req = new ReportRequest
                {
                    ReportName = ReportNames.Payroll.EmpSalaryLedger,
                    SelectionFormula = $"{{VEmp.EmpID}}='{empId}'"
                };

                await ReportNavigation.PrintReportAsync(req);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Report Error", ex.Message);
            }
        }

        private void GoBack()
        {
            if (!string.IsNullOrWhiteSpace(ReturnUrl))
            {
                NavigationManager.NavigateTo(ReturnUrl);
            }
        }

        private static string FormatHoursMinutes(double totalHours)
        {
            if (totalHours <= 0)
                return "00:00";

            int totalMinutes = (int)Math.Round(totalHours * 60);
            int hrs = totalMinutes / 60;
            int mins = totalMinutes % 60;
            return $"{hrs:D2}:{mins:D2}";
        }

        private static string GetStatusBadgeClass(string status) => status switch
        {
            "Present" => "bg-success",
            "On Leave" => "bg-warning text-dark",
            _ => "bg-danger"
        };
    }
}
