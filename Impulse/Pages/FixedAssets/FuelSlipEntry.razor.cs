using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.FixedAssets;
using Impulse.Services;
using Impulse.Services.FixedAssets;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.FixedAssets
{
    public partial class FuelSlipEntry : ComponentBase
    {
        [Inject] private IFixedAssetMaintenanceService MaintenanceService { get; set; } = null!;
        [Inject] private INotificationService NotificationService { get; set; } = null!;
        [Inject] private NavigationManager NavigationManager { get; set; } = null!;

        [Parameter]
        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        private static readonly string[] fuelTypes = new[] { "Super", "Diesel", "Lubrication", "Other" };

        private bool isLoadingLookups = true;
        private bool isLoadingHistory = false;
        private bool isSaving = false;

        private List<FixedAssetMaintenanceAssetItem> assets = new();
        private List<FixedAssetEmployeeLookupItem> employees = new();
        private List<FixedAssetFuelSlipListItem> shortHistory = new();

        private FixedAssetMaintenanceAssetItem? selectedAsset;
        private FixedAssetEmployeeLookupItem? selectedEmployee;
        private FixedAssetFuelSlipDto model = new();

        protected override async Task OnInitializedAsync()
        {
            isLoadingLookups = true;
            try
            {
                var assetsTask = MaintenanceService.GetAssetsLookupAsync();
                var employeesTask = MaintenanceService.GetEmployeesLookupAsync();
                await Task.WhenAll(assetsTask, employeesTask);

                assets = assetsTask.Result;
                employees = employeesTask.Result;
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error Loading Lookups", ex.Message);
            }
            finally
            {
                isLoadingLookups = false;
            }
        }

        private Task<IEnumerable<FixedAssetMaintenanceAssetItem>> SearchAssets(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return Task.FromResult<IEnumerable<FixedAssetMaintenanceAssetItem>>(assets);

            string term = text.Trim();
            var filtered = assets.Where(a =>
                a.AssetID.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                a.Description.Contains(term, StringComparison.OrdinalIgnoreCase));

            return Task.FromResult(filtered);
        }

        private Task<IEnumerable<FixedAssetEmployeeLookupItem>> SearchEmployees(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return Task.FromResult<IEnumerable<FixedAssetEmployeeLookupItem>>(employees);

            string term = text.Trim();
            var filtered = employees.Where(e =>
                (e.EmpID?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                (e.Name?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                (e.FName?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                (e.Designation?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false));

            return Task.FromResult(filtered);
        }

        private async Task OnAssetSelected(FixedAssetMaintenanceAssetItem? asset)
        {
            selectedAsset = asset;
            model.AssetID = asset?.AssetID ?? string.Empty;
            shortHistory.Clear();

            if (asset == null || string.IsNullOrWhiteSpace(asset.AssetID))
                return;

            isLoadingHistory = true;
            try
            {
                shortHistory = await MaintenanceService.GetRecentFuelSlipsForAssetAsync(asset.AssetID, 10);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("History Error", ex.Message);
            }
            finally
            {
                isLoadingHistory = false;
            }
        }

        private void OnEmployeeSelected(FixedAssetEmployeeLookupItem? emp)
        {
            selectedEmployee = emp;
            model.EmpID = emp?.EmpID ?? string.Empty;
        }

        private async Task SaveAsync(bool closeAfterSave)
        {
            if (isSaving) return;

            if (selectedAsset == null || string.IsNullOrWhiteSpace(model.AssetID))
            {
                NotificationService.ShowWarning("Validation", "Please select an Asset.");
                return;
            }

            if (string.IsNullOrWhiteSpace(model.Fuel))
            {
                NotificationService.ShowWarning("Validation", "Please select a Fuel Type.");
                return;
            }

            if (model.Qty <= 0)
            {
                NotificationService.ShowWarning("Validation", "Please enter a valid Quantity greater than zero.");
                return;
            }

            if (selectedEmployee == null || string.IsNullOrWhiteSpace(model.EmpID))
            {
                NotificationService.ShowWarning("Validation", "Please select an Employee.");
                return;
            }

            isSaving = true;
            StateHasChanged();
            try
            {
                int newId = await MaintenanceService.InsertFuelSlipAsync(model);
                NotificationService.ShowSuccess("Fuel Slip Saved", $"Fuel Slip #{newId} saved successfully.");

                if (closeAfterSave)
                {
                    NavigateBack();
                }
                else
                {
                    // Refresh short history for the same asset and reset entry fields
                    string currentAssetId = model.AssetID;
                    model = new FixedAssetFuelSlipDto
                    {
                        AssetID = currentAssetId,
                        DT = DateTime.Today,
                        Fuel = model.Fuel
                    };
                    selectedEmployee = null;

                    if (!string.IsNullOrWhiteSpace(currentAssetId))
                    {
                        shortHistory = await MaintenanceService.GetRecentFuelSlipsForAssetAsync(currentAssetId, 10);
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Save Failed", ex.Message);
            }
            finally
            {
                isSaving = false;
            }
        }

        private void Cancel() => NavigateBack();

        private void NavigateBack()
        {
            string target = string.IsNullOrWhiteSpace(ReturnUrl) ? "/fixedassets/fuel-slips" : ReturnUrl;
            NavigationManager.NavigateTo(target);
        }
    }
}
