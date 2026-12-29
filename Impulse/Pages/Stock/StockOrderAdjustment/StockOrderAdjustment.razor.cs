using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Claims;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Http;
using Radzen;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services;
using Impulse.Services.Stock;

namespace Impulse.Pages.Stock.StockOrderAdjustment
{
    public partial class StockOrderAdjustment : ComponentBase
    {
        [Inject] public IPpcStockAdjustmentService PpcStockAdjustmentService { get; set; } = default!;
        [Inject] public NavigationManager NavigationManager { get; set; } = default!;
        [Inject] public Radzen.NotificationService NotificationService { get; set; } = default!;
        [Inject] public AuthenticationStateProvider AuthenticationStateProvider { get; set; } = default!;
        [Inject] public IHttpContextAccessor HttpContextAccessor { get; set; } = default!;
        [Inject] public IDBHelperService DbHelper { get; set; } = default!;

        [Parameter] public string? OrderNo { get; set; }
        [SupplyParameterFromQuery(Name = "orderNo")] public string? QueryOrderNo { get; set; }
        [SupplyParameterFromQuery(Name = "returnUrl")] public string? ReturnUrl { get; set; }

        public string? EffectiveOrderNo => !string.IsNullOrWhiteSpace(OrderNo) ? OrderNo : QueryOrderNo;

        public bool IsLoading { get; set; } = true;
        public bool IsSaving { get; set; } = false;
        public bool HideCustomerName { get; set; } = false;

        public string GetDisplayOrderRef(PpcStockAdjustmentOrderHeaderModel? ord)
        {
            if (ord == null) return string.Empty;
            if (HideCustomerName)
            {
                return !string.IsNullOrWhiteSpace(ord.CustPONo) ? ord.CustPONo : "(No Internal Ref)";
            }
            return ord.OrderNo;
        }

        public string GetDisplayCustomer(PpcStockAdjustmentOrderHeaderModel? ord)
        {
            if (ord == null) return string.Empty;
            return HideCustomerName ? ord.CustomerCode : ord.CustomerName;
        }

        public DateTime AdjustmentDate { get; set; } = DateTime.Today;

        public PpcStockAdjustmentOrderHeaderModel? OrderHeader { get; set; }
        public List<PpcStockAdjustmentPlannedItemModel> PlannedItems { get; set; } = new();

        public List<PpcStockAdjustmentOrderHeaderModel> ActiveOrdersWithStock { get; set; } = new();
        public PpcStockAdjustmentOrderHeaderModel? SelectedOrderLookup { get; set; }

        public string CurrentUserName { get; set; } = "InventorySupervisor";
        public string CurrentMachineName { get; set; } = "WEB-CLIENT";

        // Modal States
        public bool IsShelfModalOpen { get; set; } = false;
        public PpcStockAdjustmentPlannedItemModel? ModalItem { get; set; }
        public int ModalItemAllocatedSum => ModalItem?.Allocations?.Sum(a => a.AllocatedQty) ?? 0;

        public bool IsResultModalOpen { get; set; } = false;
        public PpcStockAdjustmentResultModel? LastResult { get; set; }

        protected override async Task OnInitializedAsync()
        {
            try
            {
                IsLoading = true;

                var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                var user = authState.User;
                if (user.Identity?.IsAuthenticated == true)
                {
                    CurrentUserName = user.Identity.Name ?? "InventorySupervisor";
                }

                CurrentMachineName = HttpContextAccessor.HttpContext?.Connection?.RemoteIpAddress?.ToString() ?? Environment.MachineName;

                try
                {
                    string? hideVal = await DbHelper.getGeneralDataValueAsync("HideCustomerName");
                    HideCustomerName = string.Equals(hideVal?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                    || string.Equals(hideVal?.Trim(), "1", StringComparison.Ordinal);
                }
                catch
                {
                    HideCustomerName = false;
                }

                ActiveOrdersWithStock = await PpcStockAdjustmentService.GetActiveOrdersWithStockPlanningAsync();

                if (!string.IsNullOrWhiteSpace(EffectiveOrderNo))
                {
                    await LoadOrderDataAsync(EffectiveOrderNo);
                }
                else if (ActiveOrdersWithStock.Any())
                {
                    var firstPending = ActiveOrdersWithStock.FirstOrDefault(o => o.TotalRemainingStockQty > 0)
                                      ?? ActiveOrdersWithStock.First();
                    await LoadOrderDataAsync(firstPending.OrderNo);
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Initialization Error",
                    Detail = ex.Message,
                    Duration = 6000
                });
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected override async Task OnParametersSetAsync()
        {
            if (!string.IsNullOrWhiteSpace(EffectiveOrderNo) &&
                (OrderHeader == null || !string.Equals(OrderHeader.OrderNo, EffectiveOrderNo, StringComparison.OrdinalIgnoreCase)))
            {
                await LoadOrderDataAsync(EffectiveOrderNo);
            }
        }

        public async Task LoadOrderDataAsync(string orderNo)
        {
            try
            {
                IsLoading = true;
                StateHasChanged();

                OrderHeader = await PpcStockAdjustmentService.GetOrderHeaderAsync(orderNo);
                SelectedOrderLookup = ActiveOrdersWithStock.FirstOrDefault(o => o.OrderNo == orderNo) ?? OrderHeader;

                if (OrderHeader != null)
                {
                    PlannedItems = await PpcStockAdjustmentService.GetPlannedStockItemsAsync(orderNo);
                }
                else
                {
                    PlannedItems = new List<PpcStockAdjustmentPlannedItemModel>();
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Error Loading Order",
                    Detail = ex.Message,
                    Duration = 6000
                });
            }
            finally
            {
                IsLoading = false;
                StateHasChanged();
            }
        }

        public async Task<IEnumerable<PpcStockAdjustmentOrderHeaderModel>> SearchOrdersAsync(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
            {
                return await Task.FromResult(ActiveOrdersWithStock.Take(25));
            }

            var query = HideCustomerName
                ? ActiveOrdersWithStock.Where(o =>
                    o.CustPONo.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                    o.CustomerCode.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                : ActiveOrdersWithStock.Where(o =>
                    o.OrderNo.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                    o.CustomerName.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                    o.CustPONo.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                    o.CustomerCode.Contains(searchText, StringComparison.OrdinalIgnoreCase));

            return await Task.FromResult(query.Take(25));
        }

        public async Task OnOrderSelected(PpcStockAdjustmentOrderHeaderModel? selected)
        {
            SelectedOrderLookup = selected;
            if (selected != null)
            {
                if (!HideCustomerName)
                {
                    NavigationManager.NavigateTo($"/stock/stock-order-adjustment?orderNo={selected.OrderNo}");
                }
                await LoadOrderDataAsync(selected.OrderNo);
            }
        }

        public async Task AutoAllocateAllStock()
        {
            foreach (var item in PlannedItems.Where(i => i.RemainingQtyToIssue > 0))
            {
                await PpcStockAdjustmentService.AutoAllocateStockAsync(item);
            }

            NotificationService.Notify(new NotificationMessage
            {
                Severity = NotificationSeverity.Info,
                Summary = "Auto-Allocation Complete",
                Detail = "Available in-hand stock has been allocated FIFO across items.",
                Duration = 3000
            });
            StateHasChanged();
        }

        public void ClearAllQuantities()
        {
            foreach (var item in PlannedItems.Where(i => i.RemainingQtyToIssue > 0))
            {
                item.AdjQty = 0;
                item.Allocations.Clear();
            }

            NotificationService.Notify(new NotificationMessage
            {
                Severity = NotificationSeverity.Info,
                Summary = "Quantities Cleared",
                Detail = "Cleared all issue quantities. Click Edit on the specific items you want to issue.",
                Duration = 3000
            });
            StateHasChanged();
        }

        // Modal Allocation Management
        public void OpenShelfAllocationModal(PpcStockAdjustmentPlannedItemModel item)
        {
            ModalItem = item;
            if (ModalItem.Allocations == null) ModalItem.Allocations = new List<PpcStockShelfAllocationModel>();
            IsShelfModalOpen = true;
        }

        public void CloseShelfAllocationModal()
        {
            if (ModalItem != null)
            {
                ModalItem.AdjQty = ModalItem.Allocations?.Sum(a => a.AllocatedQty) ?? 0;
            }
            IsShelfModalOpen = false;
            ModalItem = null;
            StateHasChanged();
        }

        public void OnShelfAllocQtyChanged(PpcStockShelfAllocationModel lot, ChangeEventArgs e)
        {
            if (ModalItem == null) return;

            string? raw = e.Value?.ToString();
            int enteredQty = 0;
            if (!string.IsNullOrWhiteSpace(raw) && !int.TryParse(raw, out enteredQty))
            {
                return;
            }

            if (enteredQty < 0) enteredQty = 0;

            int maxIssuable = Math.Max(0, Math.Min(ModalItem.RemainingQtyToIssue, (int)ModalItem.AvailableInHandQty));
            int currentOthers = ModalItem.Allocations
                .Where(a => !(a.Shelf_RefID == lot.Shelf_RefID && a.LotNo == lot.LotNo))
                .Sum(a => a.AllocatedQty);
            int maxByPlanned = Math.Max(0, maxIssuable - currentOthers);
            int maxAllowedForLot = Math.Min((int)lot.NetAvailableQty, maxByPlanned);

            if (enteredQty > maxAllowedForLot)
            {
                enteredQty = maxAllowedForLot;
                if (currentOthers + enteredQty >= maxIssuable)
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "Exceeded Maximum Issuable Qty",
                        Detail = $"Total allocated qty cannot exceed {maxIssuable} pcs (Remaining Planned / In-Hand).",
                        Duration = 4000
                    });
                }
            }

            var existing = ModalItem.Allocations.FirstOrDefault(a => a.Shelf_RefID == lot.Shelf_RefID && a.LotNo == lot.LotNo);
            if (existing != null)
            {
                if (enteredQty > 0)
                {
                    existing.AllocatedQty = enteredQty;
                }
                else
                {
                    ModalItem.Allocations.Remove(existing);
                }
            }
            else if (enteredQty > 0)
            {
                ModalItem.Allocations.Add(new PpcStockShelfAllocationModel
                {
                    Shelf_RefID = lot.Shelf_RefID,
                    StoreName = lot.StoreName,
                    RackNo = lot.RackNo,
                    ShelfNo = lot.ShelfNo,
                    LotNo = lot.LotNo,
                    Batch_No = lot.Batch_No,
                    Mill_Certificate_No = lot.Mill_Certificate_No,
                    RCV_ISD_RefID = lot.RCV_ISD_RefID,
                    NetAvailableQty = lot.NetAvailableQty,
                    AllocatedQty = enteredQty
                });
            }

            ModalItem.AdjQty = ModalItem.Allocations.Sum(a => a.AllocatedQty);
            StateHasChanged();
        }

        public void SetMaxShelfAlloc(PpcStockShelfAllocationModel lot)
        {
            if (ModalItem == null) return;

            int maxIssuable = Math.Max(0, Math.Min(ModalItem.RemainingQtyToIssue, (int)ModalItem.AvailableInHandQty));
            int currentOthers = ModalItem.Allocations
                .Where(a => !(a.Shelf_RefID == lot.Shelf_RefID && a.LotNo == lot.LotNo))
                .Sum(a => a.AllocatedQty);

            int remainingNeeded = Math.Max(0, maxIssuable - currentOthers);
            int take = Math.Min(remainingNeeded, (int)lot.NetAvailableQty);

            var existing = ModalItem.Allocations.FirstOrDefault(a => a.Shelf_RefID == lot.Shelf_RefID && a.LotNo == lot.LotNo);
            if (existing != null)
            {
                if (take > 0)
                {
                    existing.AllocatedQty = take;
                }
                else
                {
                    ModalItem.Allocations.Remove(existing);
                }
            }
            else if (take > 0)
            {
                ModalItem.Allocations.Add(new PpcStockShelfAllocationModel
                {
                    Shelf_RefID = lot.Shelf_RefID,
                    StoreName = lot.StoreName,
                    RackNo = lot.RackNo,
                    ShelfNo = lot.ShelfNo,
                    LotNo = lot.LotNo,
                    Batch_No = lot.Batch_No,
                    Mill_Certificate_No = lot.Mill_Certificate_No,
                    RCV_ISD_RefID = lot.RCV_ISD_RefID,
                    NetAvailableQty = lot.NetAvailableQty,
                    AllocatedQty = take
                });
            }

            ModalItem.AdjQty = ModalItem.Allocations.Sum(a => a.AllocatedQty);
            StateHasChanged();
        }

        public async Task AutoAllocateCurrentModalItem()
        {
            if (ModalItem != null)
            {
                await PpcStockAdjustmentService.AutoAllocateStockAsync(ModalItem, resetToMax: true);
                StateHasChanged();
            }
        }

        public void ClearCurrentModalAllocations()
        {
            if (ModalItem != null)
            {
                ModalItem.Allocations.Clear();
                ModalItem.AdjQty = 0;
                StateHasChanged();
            }
        }

        public async Task SaveStockAdjustmentAsync()
        {
            if (IsSaving) return;

            if (OrderHeader == null || !PlannedItems.Any()) return;

            var itemsToSave = PlannedItems.Where(i => i.AdjQty > 0).ToList();
            if (!itemsToSave.Any())
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Warning,
                    Summary = "No Quantities Entered",
                    Detail = "Please enter an issuance quantity for at least one planned item.",
                    Duration = 4000
                });
                return;
            }

            // Validation check
            foreach (var item in itemsToSave)
            {
                if (!item.IsAllocationValid)
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Error,
                        Summary = "Validation Failed",
                        Detail = $"Item {item.ItemID} has an allocation mismatch ({item.TotalAllocatedQty} vs {item.AdjQty}) or missing target process.",
                        Duration = 6000
                    });
                    return;
                }
            }

            try
            {
                IsSaving = true;

                var submission = new PpcStockAdjustmentSubmissionModel
                {
                    OrderNo = OrderHeader.OrderNo,
                    AdjustmentDate = AdjustmentDate,
                    UserName = CurrentUserName,
                    MachineName = CurrentMachineName,
                    Items = itemsToSave
                };

                var result = await PpcStockAdjustmentService.SaveStockAdjustmentAsync(submission);

                if (result.Success)
                {
                    LastResult = result;
                    IsResultModalOpen = true;

                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Success,
                        Summary = "Stock Issued Successfully",
                        Detail = HideCustomerName
                            ? $"Stock successfully adjusted for Internal Ref #{GetDisplayOrderRef(OrderHeader)}."
                            : $"Stock successfully adjusted for Order #{OrderHeader.OrderNo}.",
                        Duration = 5000
                    });

                    // Refresh active orders list and current order data
                    ActiveOrdersWithStock = await PpcStockAdjustmentService.GetActiveOrdersWithStockPlanningAsync();
                    await LoadOrderDataAsync(OrderHeader.OrderNo);
                }
                else
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Error,
                        Summary = "Save Failed",
                        Detail = result.ErrorMessage,
                        Duration = 8000
                    });
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Save Error",
                    Detail = ex.Message,
                    Duration = 8000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }

        public void CloseResultModal()
        {
            IsResultModalOpen = false;
            LastResult = null;
        }

        public void NavigateBack()
        {
            if (!string.IsNullOrWhiteSpace(ReturnUrl))
            {
                NavigationManager.NavigateTo(ReturnUrl);
            }
            else
            {
                NavigationManager.NavigateTo("/stock/finish-stock-issuance");
            }
        }
    }
}
