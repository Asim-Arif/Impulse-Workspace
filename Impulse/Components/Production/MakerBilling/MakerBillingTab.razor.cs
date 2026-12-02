using BlazorContextMenu;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Production;
using Impulse.Shared.Components;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.JSInterop;
using Radzen;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Components.Production.MakerBilling
{
    public partial class MakerBillingTab : ComponentBase
    {
        [Inject] private IMakerBillingService BillingService { get; set; } = default!;
        [Inject] private Radzen.NotificationService NotificationService { get; set; } = default!;
        [Inject] private Microsoft.JSInterop.IJSRuntime JSRuntime { get; set; } = default!;

        [Parameter] public List<MakerBillingLotItem> Lots { get; set; } = new List<MakerBillingLotItem>();
        [Parameter] public bool IsLoading { get; set; } = false;
        [Parameter] public bool ShowPicture { get; set; } = false;
        [Parameter] public bool CanEditRate { get; set; } = false;

        [Parameter] public EventCallback OnStateUpdated { get; set; }
        [Parameter] public EventCallback<MakerBillingLotItem> OnHideLot { get; set; }
        [Parameter] public EventCallback<MakerBillingLotItem> OnPrintPTC { get; set; }

        // Local Filter & State
        public string SearchLotText { get; set; } = string.Empty;
        public bool IsAllSelected { get; set; } = false;
        public long EditingLotId { get; set; } = 0;
        public decimal EditingRate { get; set; } = 0;
        public string HoveredImage { get; set; } = string.Empty;
        public MakerBillingLotItem? ContextRowItem { get; set; } = null;
        public TableSortState SortState { get; } = new();

        // Computed Properties
        public IEnumerable<MakerBillingLotItem> FilteredLots => (string.IsNullOrWhiteSpace(SearchLotText)
            ? Lots
            : Lots.Where(x => x.LotNo.Contains(SearchLotText, StringComparison.OrdinalIgnoreCase) ||
                              x.ItemCode.Contains(SearchLotText, StringComparison.OrdinalIgnoreCase) ||
                              x.ItemName.Contains(SearchLotText, StringComparison.OrdinalIgnoreCase) ||
                              x.InternalRefNo.Contains(SearchLotText, StringComparison.OrdinalIgnoreCase) ||
                              x.CustCode.Contains(SearchLotText, StringComparison.OrdinalIgnoreCase) ||
                              x.Lot_Current_Process.Contains(SearchLotText, StringComparison.OrdinalIgnoreCase)))
            .ApplySort(SortState);

        public List<MakerBillingLotItem> SelectedLots => Lots.Where(x => x.IsSelected).ToList();

        private static string GetLotProcessKey(MakerBillingLotItem lot)
        {
            string lotNo = (lot.LotNo ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(lotNo) || lotNo == "0")
                return string.Empty;
            return $"{lotNo.ToUpperInvariant()}|{lot.ProcessID}";
        }

        public HashSet<string> DuplicateLotKeys => Lots
            .Select(GetLotProcessKey)
            .Where(k => !string.IsNullOrEmpty(k))
            .GroupBy(k => k, StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Count() > 1)
            .Select(g => g.Key)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        public int DuplicateLotGroupCount => DuplicateLotKeys.Count;

        public bool IsDuplicateLot(MakerBillingLotItem lot)
        {
            string key = GetLotProcessKey(lot);
            return !string.IsNullOrEmpty(key) && DuplicateLotKeys.Contains(key);
        }

        public void SelectAll()
        {
            foreach (var item in Lots) item.IsSelected = true;
            IsAllSelected = true;
            OnStateUpdated.InvokeAsync();
        }

        public void UnselectAll()
        {
            foreach (var item in Lots) item.IsSelected = false;
            IsAllSelected = false;
            OnStateUpdated.InvokeAsync();
        }

        public void SelectAudited()
        {
            foreach (var item in Lots) item.IsSelected = item.Audited;
            IsAllSelected = Lots.Any() && Lots.All(x => x.IsSelected);
            OnStateUpdated.InvokeAsync();
        }

        public void ToggleSelectAll(ChangeEventArgs e)
        {
            IsAllSelected = (bool)(e.Value ?? false);
            foreach (var item in Lots) item.IsSelected = IsAllSelected;
            OnStateUpdated.InvokeAsync();
        }

        public void OnSelectionChanged()
        {
            IsAllSelected = Lots.Any() && Lots.All(x => x.IsSelected);
            OnStateUpdated.InvokeAsync();
        }

        public async Task MarkAsAudited()
        {
            var selectedIds = SelectedLots.Select(x => x.EntryID).ToList();
            if (!selectedIds.Any()) return;

            try
            {
                await BillingService.MarkLotsAsAuditedAsync(selectedIds, true);
                foreach (var lot in SelectedLots) lot.Audited = true;

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Marked Audited",
                    Detail = $"{selectedIds.Count} lot(s) marked as audited.",
                    Duration = 3000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Update Failed",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public async Task UnmarkAudited()
        {
            var selectedIds = SelectedLots.Select(x => x.EntryID).ToList();
            if (!selectedIds.Any()) return;

            try
            {
                await BillingService.MarkLotsAsAuditedAsync(selectedIds, false);
                foreach (var lot in SelectedLots) lot.Audited = false;

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Info,
                    Summary = "Unmarked Audited",
                    Detail = $"{selectedIds.Count} lot(s) unmarked.",
                    Duration = 3000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Update Failed",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public void StartRateEdit(MakerBillingLotItem lot)
        {
            if (!CanEditRate)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Permission Denied",
                    Detail = "You do not have permission to edit rates in Maker Billing.",
                    Duration = 3500
                });
                return;
            }

            EditingLotId = lot.EntryID;
            EditingRate = lot.Rate;
            StateHasChanged();
        }

        public void CancelRateEdit()
        {
            EditingLotId = 0;
        }

        public async Task SaveRate(MakerBillingLotItem lot)
        {
            if (!CanEditRate)
            {
                EditingLotId = 0;
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Permission Denied",
                    Detail = "You do not have permission to edit rates in Maker Billing.",
                    Duration = 3500
                });
                return;
            }

            if (EditingRate <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid Rate",
                    Detail = "Rate must be greater than zero.",
                    Duration = 3000
                });
                return;
            }

            try
            {
                await BillingService.UpdateLotRateAsync(lot.VI_EntryID, EditingRate);
                lot.Rate = EditingRate;

                // Recalculate strictly from actual RcvdQty (never fall back to IssQty on un-authorized rows)
                lot.RcvdValue = Math.Round(lot.RcvdQty * EditingRate, 2);
                lot.BalValue = Math.Round(lot.RcvdValue - lot.UnAuthValue - lot.RepairAmt, 2);

                EditingLotId = 0;

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Rate Updated",
                    Detail = $"Rate for Lot #{lot.LotNo} updated to {EditingRate:N2}, Rcvd Value recalculated to {lot.RcvdValue:N2}.",
                    Duration = 3000
                });

                await OnStateUpdated.InvokeAsync();
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Rate Update Failed",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public async Task OnRateKeyDown(KeyboardEventArgs e, MakerBillingLotItem lot)
        {
            if (e.Key == "Enter")
            {
                await SaveRate(lot);
            }
            else if (e.Key == "Escape")
            {
                CancelRateEdit();
            }
        }

        public async Task ShowImagePreview(string? itemCode)
        {
            if (ShowPicture && !string.IsNullOrWhiteSpace(itemCode))
            {
                HoveredImage = await BillingService.GetItemPicBase64Async(itemCode) ?? string.Empty;
            }
        }

        public void HideImagePreview()
        {
            // Do not clear immediately on mouseleave so user can view while selecting
        }

        public void ContextEditRate(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (ContextRowItem != null)
            {
                StartRateEdit(ContextRowItem);
            }
        }

        public async Task ContextHideLot(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (ContextRowItem != null)
            {
                await OnHideLot.InvokeAsync(ContextRowItem);
            }
        }

        public async Task ContextPrintPTC(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (ContextRowItem != null)
            {
                await OnPrintPTC.InvokeAsync(ContextRowItem);
            }
        }

        private void ResolveRowItem(ItemClickEventArgs args)
        {
            if (args.Data is MakerBillingLotItem item)
            {
                ContextRowItem = item;
            }
            else
            {
                ContextRowItem = null;
            }
        }

        public MakerBillingLotItem? ActiveLot { get; set; } = null;

        protected override void OnParametersSet()
        {
            if (ActiveLot != null && !Lots.Contains(ActiveLot))
            {
                ActiveLot = FilteredLots.FirstOrDefault();
            }
            else if (ActiveLot == null && FilteredLots.Any())
            {
                ActiveLot = FilteredLots.FirstOrDefault();
            }
        }

        public string GetRowClass(MakerBillingLotItem lot)
        {
            var classes = new List<string>();
            if (lot == ActiveLot)
            {
                classes.Add("table-row-active");
            }
            if (IsDuplicateLot(lot))
            {
                classes.Add("table-danger");
            }
            else if (lot.Audited)
            {
                classes.Add("table-primary text-primary");
            }
            else if (lot.IsSelected)
            {
                classes.Add("table-light");
            }
            return string.Join(" ", classes);
        }

        public async Task OnRowClicked(MakerBillingLotItem lot)
        {
            ActiveLot = lot;
            await ShowImagePreview(lot.ItemCode);
        }

        public async Task HandleKeyDown(KeyboardEventArgs e)
        {
            var currentLots = FilteredLots.ToList();
            if (!currentLots.Any()) return;

            if (EditingLotId != 0) return;

            int currentIndex = ActiveLot != null ? currentLots.IndexOf(ActiveLot) : -1;

            if (e.Key == "ArrowDown")
            {
                int newIndex = currentIndex < currentLots.Count - 1 ? currentIndex + 1 : currentLots.Count - 1;
                if (newIndex >= 0 && newIndex < currentLots.Count)
                {
                    ActiveLot = currentLots[newIndex];
                    await ScrollRowIntoView($"maker-lot-{ActiveLot.EntryID}");
                    await ShowImagePreview(ActiveLot.ItemCode);
                }
            }
            else if (e.Key == "ArrowUp")
            {
                int newIndex = currentIndex > 0 ? currentIndex - 1 : 0;
                if (newIndex >= 0 && newIndex < currentLots.Count)
                {
                    ActiveLot = currentLots[newIndex];
                    await ScrollRowIntoView($"maker-lot-{ActiveLot.EntryID}");
                    await ShowImagePreview(ActiveLot.ItemCode);
                }
            }
            else if (e.Key == " " || e.Code == "Space")
            {
                if (ActiveLot != null)
                {
                    ActiveLot.IsSelected = !ActiveLot.IsSelected;
                    OnSelectionChanged();
                }
                else if (currentLots.Any())
                {
                    ActiveLot = currentLots[0];
                    ActiveLot.IsSelected = !ActiveLot.IsSelected;
                    OnSelectionChanged();
                }
            }
            else if (e.Key == "Home")
            {
                ActiveLot = currentLots[0];
                await ScrollRowIntoView($"maker-lot-{ActiveLot.EntryID}");
                await ShowImagePreview(ActiveLot.ItemCode);
            }
            else if (e.Key == "End")
            {
                ActiveLot = currentLots[currentLots.Count - 1];
                await ScrollRowIntoView($"maker-lot-{ActiveLot.EntryID}");
                await ShowImagePreview(ActiveLot.ItemCode);
            }
            else if (e.Key == "Enter")
            {
                if (ActiveLot != null && EditingLotId == 0)
                {
                    StartRateEdit(ActiveLot);
                }
            }
        }

        private async Task ScrollRowIntoView(string rowId)
        {
            try
            {
                await JSRuntime.InvokeVoidAsync("scrollElementIntoView", rowId);
            }
            catch
            {
                // Ignored if DOM element not present
            }
        }
    }
}
