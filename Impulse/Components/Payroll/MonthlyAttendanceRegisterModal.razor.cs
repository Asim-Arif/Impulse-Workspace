using DataAccessLibrary.Models.ViewModels.Payroll;
using Microsoft.AspNetCore.Components;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Components.Payroll
{
    public class MonthlyAttendanceRegisterSelection
    {
        public string DeptID { get; set; } = "0";
        public int Month { get; set; } = DateTime.Today.Month;
        public int Year { get; set; } = DateTime.Today.Year;
    }

    public partial class MonthlyAttendanceRegisterModal : ComponentBase
    {
        [Parameter] public string Title { get; set; } = "Monthly Attendance Register";
        [Parameter] public bool IsOpen { get; set; } = false;
        [Parameter] public EventCallback<bool> IsOpenChanged { get; set; }
        [Parameter] public EventCallback<MonthlyAttendanceRegisterSelection> OnSubmit { get; set; }

        private bool IsProcessing = false;

        private static readonly DepartmentListItemModel AllDepartmentsItem = new() { DeptID = "0", Name = "<All Departments>" };

        private List<DepartmentListItemModel> Departments = new();
        private DepartmentListItemModel SelectedDepartment { get; set; } = AllDepartmentsItem;

        private int SelectedMonth { get; set; } = DateTime.Today.Month;
        private int SelectedYear { get; set; } = DateTime.Today.Year;

        private readonly List<(int Number, string Name)> Months = new()
        {
            (1, "Jan"), (2, "Feb"), (3, "Mar"), (4, "Apr"),
            (5, "May"), (6, "Jun"), (7, "Jul"), (8, "Aug"),
            (9, "Sep"), (10, "Oct"), (11, "Nov"), (12, "Dec")
        };

        private List<int> Years { get; set; } = new();

        protected override void OnInitialized()
        {
            int currentYear = DateTime.Today.Year;
            Years = Enumerable.Range(2002, Math.Max(1, currentYear - 2002 + 1))
                              .OrderByDescending(y => y)
                              .ToList();
        }

        protected override async Task OnParametersSetAsync()
        {
            if (IsOpen && !Departments.Any())
            {
                await LoadDepartmentsAsync();
            }
        }

        private async Task LoadDepartmentsAsync()
        {
            try
            {
                var depts = await OverTimeAuthService.GetDepartmentsAsync();
                Departments = new List<DepartmentListItemModel> { AllDepartmentsItem };
                Departments.AddRange(depts);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading departments: {ex.Message}");
            }
        }

        private Task<IEnumerable<DepartmentListItemModel>> SearchDepartments(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<DepartmentListItemModel>>(Departments);

            var filtered = Departments.Where(d =>
                d.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase)
            ).ToList();

            return Task.FromResult<IEnumerable<DepartmentListItemModel>>(filtered);
        }

        private void OnDepartmentChanged(DepartmentListItemModel dept)
        {
            SelectedDepartment = dept ?? AllDepartmentsItem;
        }

        private async Task SubmitAsync()
        {
            IsProcessing = true;
            try
            {
                var selection = new MonthlyAttendanceRegisterSelection
                {
                    DeptID = SelectedDepartment?.DeptID ?? "0",
                    Month = SelectedMonth,
                    Year = SelectedYear
                };

                await OnSubmit.InvokeAsync(selection);
            }
            finally
            {
                IsProcessing = false;
            }
        }

        private async Task CloseModal()
        {
            IsOpen = false;
            await IsOpenChanged.InvokeAsync(false);
        }
    }
}
