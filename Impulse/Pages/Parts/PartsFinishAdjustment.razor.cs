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
    public partial class PartsFinishAdjustment : ComponentBase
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
        protected bool IsSaving { get; set; }
        protected string ActiveTab { get; set; } = "open";
        protected string? SearchText { get; set; }

        protected List<PartsMainItemForAdjustmentRow> PendingItems { get; set; } = new();
        protected List<PartsMainItemAdjustmentHistoryRow> History { get; set; } = new();
        protected List<PartsWorkOrderItemForFinishAdjRow> WoFinishItems { get; set; } = new();
        protected List<PartsWoFinishAdjHistoryRow> WoFinishHistory { get; set; } = new();

        protected bool ShowModal { get; set; }
        protected PartsMainItemForAdjustmentRow? TargetItem { get; set; }
        protected int QtyClosed { get; set; }
        protected int QtyStock { get; set; }
        protected DateTime AdjDate { get; set; } = DateTime.Today;

        // Pull Finish Stock to WO Modal (frmParts_Finish_Adjustment)
        protected bool ShowWoPullModal { get; set; }
        protected bool IsLoadingWoLots { get; set; }
        protected PartsWorkOrderItemForFinishAdjRow? TargetWoItem { get; set; }
        protected List<WoFinishAllocationLine> WoFinishAllocations { get; set; } = new();

        private string _currentUser = "System";

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";
            if (!string.IsNullOrWhiteSpace(QueryOrderNo))
                SearchText = QueryOrderNo;

            await LoadAllAsync();
        }

        protected async Task LoadAllAsync()
        {
            IsLoading = true;
            try
            {
                PendingItems = await PartsService.GetMainItemsForAdjustmentAsync(SearchText);
                History = await PartsService.GetMainItemAdjustmentHistoryAsync();
                WoFinishItems = await PartsService.GetWorkOrderItemsForFinishAdjustmentAsync(SearchText);
                WoFinishHistory = await PartsService.GetWoFinishAdjustmentHistoryAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load finish adjustments: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected void OpenAdjustModal(PartsMainItemForAdjustmentRow item)
        {
            TargetItem = item;
            QtyClosed = item.BalanceQty;
            QtyStock = 0;
            AdjDate = DateTime.Today;
            ShowModal = true;
        }

        protected async Task ConfirmAdjustAsync()
        {
            if (TargetItem == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveMainItemAdjustmentAsync(
                    TargetItem.EntryID, QtyClosed, QtyStock, AdjDate, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Adjustment Saved", msg);
                    ShowModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to save adjustment: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task OpenWoPullModalAsync(PartsWorkOrderItemForFinishAdjRow row)
        {
            TargetWoItem = row;
            ShowWoPullModal = true;
            IsLoadingWoLots = true;
            WoFinishAllocations.Clear();

            try
            {
                var lots = await PartsService.GetFinishStockShelfwiseAsync(row.ItemID);
                int need = Math.Max(0, row.RemainingQty);
                foreach (var l in lots)
                {
                    int pull = Math.Min(l.NetQty, need);
                    need = Math.Max(0, need - pull);
                    WoFinishAllocations.Add(new WoFinishAllocationLine
                    {
                        PmiaspRefId = l.EntryID,
                        StoreName = l.StoreName,
                        RackNo = l.RackNo,
                        ShelfNo = l.ShelfNo,
                        DT = l.DT,
                        NetQty = l.NetQty,
                        PullQty = pull
                    });
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load Finish Store shelves: " + ex.Message);
            }
            finally { IsLoadingWoLots = false; }
        }

        protected async Task ConfirmWoPullAsync()
        {
            if (TargetWoItem == null) return;
            var allocs = WoFinishAllocations.Where(x => x.PullQty > 0).Select(x => (x.PmiaspRefId, x.PullQty)).ToList();
            if (allocs.Count == 0)
            {
                NotificationService.ShowWarning("Validation", "Enter a pull quantity for at least one shelf lot.");
                return;
            }

            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveFinishToWorkOrderAdjustmentAsync(
                    TargetWoItem.PWOI_RefID, allocs, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Finish Stock Pulled", msg);
                    ShowWoPullModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Pull adjustment failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task PrintFinishStockAsync()
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.PartsWithFinishStock,
                SelectionFormula = "{VItemSFStock.NetQty}>0"
            });
        }

        public class WoFinishAllocationLine
        {
            public int PmiaspRefId { get; set; }
            public string StoreName { get; set; } = string.Empty;
            public string RackNo { get; set; } = string.Empty;
            public string ShelfNo { get; set; } = string.Empty;
            public DateTime? DT { get; set; }
            public int NetQty { get; set; }
            public int PullQty { get; set; }
        }
    }
}
