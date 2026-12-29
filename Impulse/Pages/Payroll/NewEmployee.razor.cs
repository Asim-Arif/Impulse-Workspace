using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Components;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Payroll;

namespace Impulse.Pages.Payroll
{
    public partial class NewEmployee
    {
        [Parameter]
        public string? EmployeeId { get; set; }

        [Parameter]
        [SupplyParameterFromQuery(Name = "tempEmp")]
        public bool IsTempEmp { get; set; } = false;

        [Parameter]
        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        [Inject]
        public IEmployeeService EmployeeService { get; set; } = default!;

        [Inject]
        public IDepartmentService DepartmentService { get; set; } = default!;

        [Inject]
        public IPayrollSettingsService PayrollSettingsService { get; set; } = default!;

        [Inject]
        public NavigationManager NavigationManager { get; set; } = default!;

        [Inject]
        public Radzen.NotificationService NotificationService { get; set; } = default!;

        [Inject]
        public Impulse.Services.Common.IEntityAttachmentService AttachmentService { get; set; } = default!;

        public EmployeeDto Employee { get; set; } = new EmployeeDto();
        public List<DepartmentModel> Departments { get; set; } = new List<DepartmentModel>();
        public List<string> Designations { get; set; } = new List<string>();
        public List<ProcessLookupModel> Processes { get; set; } = new List<ProcessLookupModel>();
        public List<GroupLookupModel> Groups { get; set; } = new List<GroupLookupModel>();

        public string ActiveTab { get; set; } = "PersonalInfo";
        public bool IsSaving { get; set; } = false;
        public int AttachmentCount { get; set; } = 0;

        public DepartmentModel? SelectedDepartment { get; set; }

        public bool ExemptSettingsHelper
        {
            get => Employee.ExemptSettings ?? false;
            set
            {
                Employee.ExemptSettings = value;
                if (!value && ActiveTab == "PayrollSettings")
                {
                    ActiveTab = "PersonalInfo";
                }
            }
        }

        private async Task OnExemptChangedAsync(ChangeEventArgs e)
        {
            bool isExempt = e.Value is bool b
                ? b
                : string.Equals(e.Value?.ToString(), "true", StringComparison.OrdinalIgnoreCase);

            ExemptSettingsHelper = isExempt;

            if (isExempt && !string.IsNullOrWhiteSpace(Employee.DeptID) && (Employee.Settings.EmpAttCat_RefID ?? 0) <= 0)
            {
                try
                {
                    var deptSettings = await PayrollSettingsService.GetSettingsByDeptAsync(Employee.DeptID);
                    if (deptSettings != null)
                    {
                        Employee.Settings.EnterTime = deptSettings.EnterTime;
                        Employee.Settings.ExitTime = deptSettings.ExitTime;
                        Employee.Settings.LunchInTime = deptSettings.LunchInTime;
                        Employee.Settings.LunchOutTime = deptSettings.LunchOutTime;
                        Employee.Settings.FridayBreakStartTime = deptSettings.FridayBreakStartTime;
                        Employee.Settings.FridayBreakEndTime = deptSettings.FridayBreakEndTime;
                        Employee.Settings.FridayCheckOut = deptSettings.FridayCheckOut;
                        Employee.Settings.LunchTime = (float)deptSettings.LunchTime;
                        Employee.Settings.WorkingHrs = (float)deptSettings.WorkingHrs;
                        Employee.Settings.AbsAllowed = (float)deptSettings.AbsAllowed;
                        Employee.Settings.TotalAbsAllowed = (float)deptSettings.TotalAbsAllowed;
                        Employee.Settings.TimeAllowed = (float)deptSettings.TimeAllowed;
                        Employee.Settings.NTimes = (float)deptSettings.NTimes;
                        Employee.Settings.OverTime = (float)deptSettings.OverTime;
                        Employee.Settings.SocialAmt = (float)deptSettings.SocialAmt;
                        Employee.Settings.DinnerAmt = (float)deptSettings.DinnerAmt;
                        Employee.Settings.ShortTermPer = (float)deptSettings.ShortTermPer;
                        Employee.Settings.AdvSalPer = (float)deptSettings.AdvSalPer;
                        Employee.Settings.LongTermTime = (float)deptSettings.LongTermTime;
                        Employee.Settings.LongTermLimit = deptSettings.LongTermLimit;
                        Employee.Settings.BGHoliday = deptSettings.BGHoliday;
                        Employee.Settings.AGHoliday = deptSettings.AGHoliday;
                        Employee.Settings.BPHoliday = deptSettings.BPHoliday;
                        Employee.Settings.APHoliday = deptSettings.APHoliday;
                        Employee.Settings.DeductAbsents = deptSettings.DeductAbsents;
                        Employee.Settings.DeductLHrs = deptSettings.DeductLHrs;
                        if (deptSettings.EmpAttCat_RefID > 0)
                        {
                            Employee.Settings.EmpAttCat_RefID = deptSettings.EmpAttCat_RefID;
                        }
                    }
                }
                catch
                {
                    // Fallback silently; user can still edit fields manually
                }
            }

            StateHasChanged();
        }

        protected override async Task OnInitializedAsync()
        {
            await LoadLookups();

            if (!string.IsNullOrEmpty(EmployeeId))
            {
                var emp = await EmployeeService.GetEmployeeByIdAsync(EmployeeId);
                if (emp != null)
                {
                    Employee = emp;
                    SelectedDepartment = Departments.FirstOrDefault(d => d.DeptID == Employee.DeptID);
                    if (!string.IsNullOrEmpty(Employee.EmpID))
                    {
                        AttachmentCount = await AttachmentService.GetCountAsync("Employee", Employee.EmpID, Employee.DeptID);
                    }
                }
                else
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Error,
                        Summary = "Error",
                        Detail = $"Employee not found.",
                        Duration = 4000
                    });
                }
            }
            else
            {
                // Default values
                Employee.JoinDate = DateTime.Today;
                Employee.Active = true;
                Employee.ExemptSettings = false;
                Employee.TempEmp = IsTempEmp;

                try
                {
                    Employee.EmpID = await EmployeeService.GetNextEmpIDAsync(Employee.DeptID ?? "", IsTempEmp);
                }
                catch
                {
                    // Fallback to be generated when department is selected
                }
            }
        }

        private async Task LoadLookups()
        {
            try
            {
                Departments = await DepartmentService.GetDepartmentsListAsync(!string.IsNullOrEmpty(EmployeeId));
                Designations = new List<string> { "Manager", "Supervisor", "Staff", "Worker" };
                Processes = await EmployeeService.GetProcessesAsync();
                Groups = await EmployeeService.GetGroupsAsync();

                if (!string.IsNullOrEmpty(Employee.DeptID))
                {
                    SelectedDepartment = Departments.FirstOrDefault(d => d.DeptID == Employee.DeptID);
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Failed to load lookup data: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        private async Task OnDepartmentSelected(DepartmentModel? dept)
        {
            await InvokeAsync(async () =>
            {
                SelectedDepartment = dept;
                if (dept != null)
                {
                    Employee.DeptID = dept.DeptID;
                    await HandleDepartmentChanged(dept.DeptID);
                }
                else
                {
                    Employee.DeptID = string.Empty;
                }
                StateHasChanged();
            });
        }

        private async Task<IEnumerable<DepartmentModel>> SearchDepartments(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Departments;
            return await Task.FromResult(Departments.Where(d => d.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList());
        }

        private async Task HandleDepartmentChanged(string deptId)
        {
            if (string.IsNullOrEmpty(Employee.EmpID))
            {
                try
                {
                    var newEmpId = await EmployeeService.GetNextEmpIDAsync(deptId ?? "", IsTempEmp);
                    await InvokeAsync(() =>
                    {
                        Employee.EmpID = newEmpId;
                        StateHasChanged();
                    });
                }
                catch (Exception ex)
                {
                    await InvokeAsync(() =>
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Error,
                            Summary = "Error",
                            Detail = $"Failed to generate Employee ID: {ex.Message}",
                            Duration = 4000
                        });
                        StateHasChanged();
                    });
                }
            }
        }

        private void ChangeTab(string tabName)
        {
            ActiveTab = tabName;
        }

        private void OnAttachmentCountChanged(int count)
        {
            AttachmentCount = count;
            StateHasChanged();
        }

        private async Task HandleValidSubmit()
        {
            if (IsSaving) return;

            if (string.IsNullOrWhiteSpace(Employee.EmpID))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Employee ID is required.",
                    Duration = 4000
                });
                return;
            }

            if (string.IsNullOrWhiteSpace(Employee.Name))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Employee Name is required.",
                    Duration = 4000
                });
                return;
            }

            IsSaving = true;
            try
            {
                bool isAdd = string.IsNullOrEmpty(EmployeeId);
                await EmployeeService.SaveEmployeeAsync(Employee, isAdd);

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Success",
                    Detail = "Employee saved successfully.",
                    Duration = 4000
                });

                NavigationManager.NavigateTo(GetReturnUrl());
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Failed to save employee: {ex.Message}",
                    Duration = 4000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }

        public bool _showCopyTargetsModal = false;

        public void HandleTargetsCopied((List<EmpDailyTargetDto> Targets, bool ReplaceExisting) args)
        {
            if (args.Targets == null || args.Targets.Count == 0) return;

            if (args.ReplaceExisting)
            {
                Employee.DailyTargets.Clear();
                Employee.DailyTargets.AddRange(args.Targets);
            }
            else
            {
                foreach (var t in args.Targets)
                {
                    bool exists = Employee.DailyTargets.Any(x => x.ProcessID == t.ProcessID && x.GroupID == t.GroupID && x.OverTime == t.OverTime);
                    if (!exists)
                    {
                        Employee.DailyTargets.Add(t);
                    }
                }
            }

            NotificationService.Notify(new Radzen.NotificationMessage
            {
                Severity = Radzen.NotificationSeverity.Success,
                Summary = "Targets Copied",
                Detail = args.ReplaceExisting
                    ? $"Replaced current targets with {args.Targets.Count} copied target(s)."
                    : $"Appended targets to list successfully.",
                Duration = 4000
            });

            StateHasChanged();
        }

        private string GetReturnUrl()
        {
            if (!string.IsNullOrWhiteSpace(ReturnUrl))
                return ReturnUrl;

            return (IsTempEmp || Employee.TempEmp == true)
                ? "/payroll/employeelist?contractorsOnly=true"
                : "/payroll/employeelist";
        }

        private void Cancel()
        {
            NavigationManager.NavigateTo(GetReturnUrl());
        }
    }
}
