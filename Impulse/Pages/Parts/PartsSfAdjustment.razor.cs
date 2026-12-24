using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Constants;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;

namespace Impulse.Pages.Parts
{
    public partial class PartsSfAdjustment : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;

        [SupplyParameterFromQuery(Name = "orderNo")]
        public string? QueryOrderNo { get; set; }

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsLoadingLots { get; set; }
        protected bool IsSaving { get; set; }
        protected string ActiveTab { get; set; } = "adjust";

        protected List<string> Customers { get; set; } = new();
        protected string? SelectedCustomer { get; set; }
        protected string? OrderNoFilter { get; set; }

        protected List<PartsProductionWorkOrderPartRow> WoParts { get; set; } = new();
        protected List<PartsSfAdjustmentHistoryRow> History { get; set; } = new();

        protected bool ShowAdjustModal { get; set; }
        protected PartsProductionWorkOrderPartRow? TargetWoPart { get; set; }
        protected List<SfAllocationLine> ShelfAllocations { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> TargetPartProcesses { get; set; } = new();
        protected int TargetProcessId { get; set; }

        private string _currentUser = "System";

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";
            if (!string.IsNullOrWhiteSpace(QueryOrderNo))
                OrderNoFilter = QueryOrderNo;

            Customers = await PartsService.GetCustomersLookupAsync();
            await LoadAllAsync();
        }

        protected async Task LoadAllAsync()
        {
            IsLoading = true;
            try
            {
                WoParts = await PartsService.GetWorkOrderPartsReadyForProductionAsync(SelectedCustomer, OrderNoFilter);
                History = await PartsService.GetSfAdjustmentHistoryAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load adjustment data: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected async Task ClearFiltersAsync()
        {
            SelectedCustomer = null;
            OrderNoFilter = null;
            await LoadAllAsync();
        }

        protected Task<IEnumerable<string>> SearchCustomersAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<string>>(Customers);
            return Task.FromResult(Customers.Where(c => c.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected async Task OpenAdjustModalAsync(PartsProductionWorkOrderPartRow row)
        {
            TargetWoPart = row;
            ShowAdjustModal = true;
            IsLoadingLots = true;
            ShelfAllocations.Clear();
            TargetPartProcesses.Clear();
            TargetProcessId = 0;

            try
            {
                TargetPartProcesses = await PartsService.GetPartProcessesLookupAsync(row.ItemID_Part);
                if (TargetPartProcesses.Count == 0)
                    TargetPartProcesses = await PartsService.GetPartsProcessesLookupAsync();
                TargetProcessId = TargetPartProcesses.FirstOrDefault().ProcessID;

                var lots = await PartsService.GetAvailableSfPlacementsForPartAsync(row.ItemID_Part);
                int need = Math.Max(0, row.RemainingToStart);
                foreach (var l in lots)
                {
                    int pull = Math.Min(l.NetQty, need);
                    need = Math.Max(0, need - pull);
                    ShelfAllocations.Add(new SfAllocationLine
                    {
                        MtsfpRefId = l.EntryID,
                        StoreName = l.StoreName,
                        RackNo = l.RackNo,
                        ShelfNo = l.ShelfNo,
                        ProcessName = l.ProcessName,
                        DT = l.DT,
                        NetQty = l.NetQty,
                        PullQty = pull
                    });
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load semi-finish shelf lots: " + ex.Message);
            }
            finally
            {
                IsLoadingLots = false;
            }
        }

        protected async Task ConfirmAdjustmentAsync()
        {
            if (IsSaving || TargetWoPart == null) return;
            var allocs = ShelfAllocations.Where(x => x.PullQty > 0).Select(x => (x.MtsfpRefId, x.PullQty)).ToList();
            if (allocs.Count == 0)
            {
                NotificationService.ShowWarning("Validation", "Enter a pull quantity for at least one shelf lot.");
                return;
            }

            if (TargetProcessId <= 0)
            {
                NotificationService.ShowWarning("Validation", "Please select the target Process to issue the pulled Semi-Finish parts to.");
                return;
            }

            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveSfToProductionAdjustmentAsync(
                    TargetWoPart.EntryID, allocs, _currentUser, Environment.MachineName, TargetProcessId);
                if (ok)
                {
                    NotificationService.ShowSuccess("SF Adjusted", msg);
                    ShowAdjustModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Adjustment failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task PrintSemiFinishStockAsync()
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.PartsWithSemiFinishStock,
                SelectionFormula = "{VItemSFStock.NetQty}>0"
            });
        }

        public class SfAllocationLine
        {
            public int MtsfpRefId { get; set; }
            public string StoreName { get; set; } = string.Empty;
            public string RackNo { get; set; } = string.Empty;
            public string ShelfNo { get; set; } = string.Empty;
            public string ProcessName { get; set; } = string.Empty;
            public DateTime? DT { get; set; }
            public int NetQty { get; set; }
            public int PullQty { get; set; }
        }
    }
}
