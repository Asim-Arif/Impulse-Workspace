using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Payroll;
using Microsoft.AspNetCore.Components;

namespace Impulse.Components.Payroll.NewEmployeeTabs
{
    public partial class PayrollSettingsTab : ComponentBase
    {
        [Inject]
        private IPayrollSettingsService SettingsService { get; set; } = default!;

        [Parameter]
        public EmployeeDto Employee { get; set; } = default!;

        private List<EmpAttCategoryModel> Categories { get; set; } = new();
        private List<CategoryRuleItem> CategoryRules { get; set; } = new();
        private bool IsLoadingCategories { get; set; } = false;
        private int? _lastLoadedCategoryId;

        protected override async Task OnInitializedAsync()
        {
            IsLoadingCategories = true;
            try
            {
                Categories = await SettingsService.GetAttendanceCategoriesAsync();

                if ((Employee.Settings.EmpAttCat_RefID ?? 0) <= 0 && Categories.Any())
                {
                    Employee.Settings.EmpAttCat_RefID = Categories.First().EntryID;
                }

                await LoadCategoryRulesIfNeededAsync();
            }
            finally
            {
                IsLoadingCategories = false;
            }
        }

        protected override async Task OnParametersSetAsync()
        {
            if (Categories.Any())
            {
                await LoadCategoryRulesIfNeededAsync();
            }
        }

        private async Task LoadCategoryRulesIfNeededAsync()
        {
            int? activeCatId = Employee?.Settings?.EmpAttCat_RefID;
            if (activeCatId.HasValue && activeCatId.Value > 0 && activeCatId != _lastLoadedCategoryId)
            {
                _lastLoadedCategoryId = activeCatId;
                CategoryRules = await SettingsService.GetCategoryRulesByIdAsync(activeCatId.Value);
            }
            else if (!activeCatId.HasValue || activeCatId.Value <= 0)
            {
                _lastLoadedCategoryId = null;
                CategoryRules = new List<CategoryRuleItem>();
            }
        }

        private async Task OnCategoryChangedAsync(ChangeEventArgs e)
        {
            if (int.TryParse(Convert.ToString(e.Value), out int catId) && catId > 0)
            {
                Employee.Settings.EmpAttCat_RefID = catId;
                _lastLoadedCategoryId = catId;
                CategoryRules = await SettingsService.GetCategoryRulesByIdAsync(catId);
                StateHasChanged();
            }
        }
    }
}
