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
    public partial class RepairLogEntry : ComponentBase
    {
        [Inject] private IFixedAssetMaintenanceService MaintenanceService { get; set; } = null!;
        [Inject] private INotificationService NotificationService { get; set; } = null!;
        [Inject] private NavigationManager NavigationManager { get; set; } = null!;

        [Parameter]
        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        private bool isLoadingLookups = true;
        private bool isSaving = false;

        private List<FixedAssetMaintenanceAssetItem> assets = new();
        private FixedAssetMaintenanceAssetItem? selectedAsset;
        private FixedAssetRepairLogDto model = new();

        protected override async Task OnInitializedAsync()
        {
            isLoadingLookups = true;
            try
            {
                assets = await MaintenanceService.GetAssetsLookupAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error Loading Assets", ex.Message);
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

        private void OnAssetSelected(FixedAssetMaintenanceAssetItem? asset)
        {
            selectedAsset = asset;
            model.AssetID = asset?.AssetID ?? string.Empty;
        }

        private async Task SaveAsync(bool closeAfterSave)
        {
            if (isSaving) return;

            if (selectedAsset == null || string.IsNullOrWhiteSpace(model.AssetID))
            {
                NotificationService.ShowWarning("Validation", "Please select an Asset.");
                return;
            }

            if (model.ScheduleDT.Date < model.DT.Date)
            {
                NotificationService.ShowWarning("Validation", "Next Schedule Date cannot be earlier than the Repair Date.");
                return;
            }

            if (string.IsNullOrWhiteSpace(model.Remarks))
            {
                NotificationService.ShowWarning("Validation", "Please enter Parts and Labor Details in Remarks.");
                return;
            }

            isSaving = true;
            try
            {
                int newId = await MaintenanceService.InsertRepairLogAsync(model);
                NotificationService.ShowSuccess("Repair Log Saved", $"Repair Log #{newId} saved successfully.");

                if (closeAfterSave)
                {
                    NavigateBack();
                }
                else
                {
                    string currentAssetId = model.AssetID;
                    model = new FixedAssetRepairLogDto
                    {
                        AssetID = currentAssetId,
                        DT = DateTime.Today,
                        ScheduleDT = DateTime.Today.AddDays(7)
                    };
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
            string target = string.IsNullOrWhiteSpace(ReturnUrl) ? "/fixedassets/repair-logs" : ReturnUrl;
            NavigationManager.NavigateTo(target);
        }
    }
}
