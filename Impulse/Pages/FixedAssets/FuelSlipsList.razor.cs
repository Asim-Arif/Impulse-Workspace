using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using BlazorContextMenu;
using DataAccessLibrary.Models.ViewModels.FixedAssets;
using Impulse.Services;
using Impulse.Services.FixedAssets;
using Impulse.Shared.Components;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;

namespace Impulse.Pages.FixedAssets
{
    public partial class FuelSlipsList : ComponentBase
    {
        [Inject] private IFixedAssetMaintenanceService MaintenanceService { get; set; } = null!;
        [Inject] private IReportNavigationService ReportNavigation { get; set; } = null!;
        [Inject] private INotificationService NotificationService { get; set; } = null!;
        [Inject] private NavigationManager NavigationManager { get; set; } = null!;
        [Inject] private IBlazorContextMenuService BlazorContextMenuService { get; set; } = null!;

        private bool isLoading = true;
        private List<FixedAssetMaintenanceAssetItem> assets = new();
        private FixedAssetMaintenanceAssetItem? selectedAsset;

        private string selectedPreset = "30";
        private DateTime dtFrom = DateTime.Today.AddDays(-30);
        private DateTime dtTo = DateTime.Today;
        private string searchText = string.Empty;

        private List<FixedAssetFuelSlipListItem> slips = new();
        private FixedAssetFuelSlipListItem? selectedSlip;
        private readonly TableSortState sortState = new();

        private IEnumerable<FixedAssetFuelSlipListItem> FilteredSlips
        {
            get
            {
                IEnumerable<FixedAssetFuelSlipListItem> query = slips;

                if (!string.IsNullOrWhiteSpace(searchText))
                {
                    string term = searchText.Trim();
                    query = query.Where(x =>
                        (x.AssetID?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                        (x.Description?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                        (x.Fuel?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                        (x.EmpID?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                        (x.Name?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false) ||
                        (x.Remarks?.Contains(term, StringComparison.OrdinalIgnoreCase) ?? false));
                }

                return query.ApplySort(sortState);
            }
        }

        protected override async Task OnInitializedAsync()
        {
            try
            {
                assets = await MaintenanceService.GetAssetsLookupAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error Loading Assets", ex.Message);
            }

            await LoadSlipsAsync();
        }

        private async Task LoadSlipsAsync()
        {
            isLoading = true;
            try
            {
                string? assetId = selectedAsset != null && !string.IsNullOrWhiteSpace(selectedAsset.AssetID)
                    ? selectedAsset.AssetID
                    : null;

                slips = await MaintenanceService.GetFuelSlipsAsync(dtFrom, dtTo, assetId);
                selectedSlip = null;
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error Loading Fuel Slips", ex.Message);
            }
            finally
            {
                isLoading = false;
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

        private async Task OnAssetFilterChanged(FixedAssetMaintenanceAssetItem? asset)
        {
            selectedAsset = asset;
            await LoadSlipsAsync();
        }

        private async Task OnPresetChanged(ChangeEventArgs e)
        {
            selectedPreset = e.Value?.ToString() ?? "30";
            dtTo = DateTime.Today;

            switch (selectedPreset)
            {
                case "today":
                    dtFrom = DateTime.Today;
                    break;
                case "15":
                    dtFrom = DateTime.Today.AddDays(-15);
                    break;
                case "30":
                    dtFrom = DateTime.Today.AddDays(-30);
                    break;
                case "60":
                    dtFrom = DateTime.Today.AddDays(-60);
                    break;
                case "90":
                    dtFrom = DateTime.Today.AddDays(-90);
                    break;
                case "180":
                    dtFrom = DateTime.Today.AddDays(-180);
                    break;
                case "custom":
                    return;
            }

            await LoadSlipsAsync();
        }

        private void OnFromDateChanged(ChangeEventArgs e)
        {
            if (DateTime.TryParse(e.Value?.ToString(), out var parsed))
            {
                dtFrom = parsed;
                selectedPreset = "custom";
            }
        }

        private void OnToDateChanged(ChangeEventArgs e)
        {
            if (DateTime.TryParse(e.Value?.ToString(), out var parsed))
            {
                dtTo = parsed;
                selectedPreset = "custom";
            }
        }

        private async Task OpenOptionsMenu(MouseEventArgs e)
        {
            await BlazorContextMenuService.ShowMenu("optionsBarMenu", (int)e.ClientX, (int)e.ClientY + 15);
        }

        private void NavigateToNewSlip()
        {
            string returnUrl = Uri.EscapeDataString("/fixedassets/fuel-slips");
            NavigationManager.NavigateTo($"/fixedassets/fuel-slips/new?returnUrl={returnUrl}");
        }

        private async Task PrintSlipAsync(FixedAssetFuelSlipListItem slip)
        {
            try
            {
                var request = new ReportRequest
                {
                    ReportName = "FixedAssets_FuelSlip.rpt",
                    SelectionFormula = $"{{FixedAssets_RepairLog.EntryID}}={slip.EntryID}"
                };

                await ReportNavigation.PrintReportAsync(request);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Print Error", ex.Message);
            }
        }
    }
}
