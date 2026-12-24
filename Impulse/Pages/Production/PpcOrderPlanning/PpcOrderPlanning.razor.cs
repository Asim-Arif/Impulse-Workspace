using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Claims;
using System.Threading;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services;
using Impulse.Services.Production;
using Impulse.Services.Setup;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Components.Web;
using Radzen;

namespace Impulse.Pages.Production.PpcOrderPlanning
{
    public partial class PpcOrderPlanning : ComponentBase, IDisposable
    {
        [Inject] public IPpcOrderPlanningService PpcPlanningService { get; set; } = default!;
        [Inject] public NavigationManager NavigationManager { get; set; } = default!;
        [Inject] public AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] public Radzen.NotificationService NotificationService { get; set; } = default!;
        [Inject] public IDBHelperService DbHelper { get; set; } = default!;
        [Inject] public IUserPermissionService PermissionService { get; set; } = default!;
        [Inject] public IUserService UserService { get; set; } = default!;

        [Parameter] public string? OrderNoParam { get; set; }
        [SupplyParameterFromQuery(Name = "orderNo")] public string? OrderNoQuery { get; set; }

        public List<PpcOrderSummaryListItem> AuthorizedOrders { get; set; } = new();
        public string OrderFilterMode { get; set; } = "All"; // All | ActionNeeded | Planned
        public PpcOrderSummaryListItem? SelectedOrderItem { get; set; }
        public string SelectedOrderNo { get; set; } = string.Empty;
        public PpcOrderHeaderDto? OrderHeader { get; set; }
        public string PlanningNotes { get; set; } = string.Empty;
        private string _initialPlanningNotes = string.Empty;

        public string ActiveTab { get; set; } = "ToPlan"; // ToPlan | Planned
        public bool ShowAwaitingAuthSection { get; set; } = false;
        private readonly HashSet<string> _unlockedRevisionItemIds = new(StringComparer.OrdinalIgnoreCase);

        // ── Item Search State (Debounced for 100+ item orders) ────────────────
        public string ItemSearchInput { get; set; } = string.Empty;
        public string AppliedItemSearch { get; private set; } = string.Empty;
        private CancellationTokenSource? _searchDebounceCts;
        private bool _isDisposed = false;
        public bool HasActiveItemSearch => !string.IsNullOrWhiteSpace(AppliedItemSearch);

        public bool IsLoading { get; set; } = false;
        public bool IsSaving { get; set; } = false;

        // ── Customer-Scoped Access Restriction (GeneralData: RestrictByUserCustomers) ──
        public bool IsCustomerRestricted { get; private set; } = false;
        private readonly HashSet<string> _allowedCustCodes = new(StringComparer.OrdinalIgnoreCase);
        public int AllowedCustomersCount => _allowedCustCodes.Count;

        // ── Default Excess Qty % (GeneralData: PPC_DefaultExcessQtyPercentage, fallback 50%) ──
        public double DefaultExcessQtyPercentage { get; private set; } = 50;

        // ── Hide Customer Name / Order # (GeneralData: HideCustomerName) ──
        public bool HideCustomerName { get; private set; } = false;

        public string GetDisplayOrderNo(PpcOrderSummaryListItem? o)
        {
            if (o == null) return string.Empty;
            return HideCustomerName
                ? (!string.IsNullOrWhiteSpace(o.InternalRefNo) ? o.InternalRefNo : o.OrderNo)
                : o.OrderNo;
        }

        public string GetDisplayOrderNo(PpcOrderHeaderDto? h)
        {
            if (h == null) return string.Empty;
            return HideCustomerName
                ? (!string.IsNullOrWhiteSpace(h.InternalRefNo) ? h.InternalRefNo : h.OrderNo)
                : h.OrderNo;
        }

        public IEnumerable<PpcOrderSummaryListItem> FilteredAuthorizedOrders => OrderFilterMode switch
        {
            "ActionNeeded" => AuthorizedOrders.Where(o => !o.IsPlanned),
            "Planned" => AuthorizedOrders.Where(o => o.IsPlanned),
            _ => AuthorizedOrders
        };

        public List<PpcOrderItemDto> ToPlanItems => OrderHeader?.Items
            .Where(i => i.Authorized && !i.IsLockedInUi)
            .ToList() ?? new();

        public List<PpcOrderItemDto> LockedPlannedItems => OrderHeader?.Items
            .Where(i => i.Authorized && i.IsLockedInUi)
            .ToList() ?? new();

        public List<PpcOrderItemDto> AwaitingAuthItems => OrderHeader?.Items
            .Where(i => !i.Authorized)
            .ToList() ?? new();

        public List<PpcOrderItemDto> FilteredToPlanItems => HasActiveItemSearch
            ? ToPlanItems.Where(MatchesItemSearch).ToList()
            : ToPlanItems;

        public List<PpcOrderItemDto> FilteredLockedPlannedItems => HasActiveItemSearch
            ? LockedPlannedItems.Where(MatchesItemSearch).ToList()
            : LockedPlannedItems;

        public List<PpcOrderItemDto> FilteredAwaitingAuthItems => HasActiveItemSearch
            ? AwaitingAuthItems.Where(MatchesItemSearch).ToList()
            : AwaitingAuthItems;

        private bool MatchesItemSearch(PpcOrderItemDto item)
        {
            if (string.IsNullOrWhiteSpace(AppliedItemSearch)) return true;

            var tokens = AppliedItemSearch.Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            foreach (var token in tokens)
            {
                bool matched =
                    (!string.IsNullOrEmpty(item.CompItemID) && item.CompItemID.Contains(token, StringComparison.OrdinalIgnoreCase)) ||
                    (!string.IsNullOrEmpty(item.ItemCode) && item.ItemCode.Contains(token, StringComparison.OrdinalIgnoreCase)) ||
                    (!string.IsNullOrEmpty(item.ItemName) && item.ItemName.Contains(token, StringComparison.OrdinalIgnoreCase)) ||
                    (!string.IsNullOrEmpty(item.GroupName) && item.GroupName.Contains(token, StringComparison.OrdinalIgnoreCase)) ||
                    (item.Purchases != null && item.Purchases.Any(p =>
                        (!string.IsNullOrEmpty(p.MasterPONo) && p.MasterPONo.Contains(token, StringComparison.OrdinalIgnoreCase)) ||
                        (!string.IsNullOrEmpty(p.MakerName) && p.MakerName.Contains(token, StringComparison.OrdinalIgnoreCase))));

                if (!matched) return false;
            }
            return true;
        }

        private static (bool Violated, string MasterPONo, int ReceivedQty) FindIssuedPurchaseFloorViolation(
            IEnumerable<PpcItemPurchaseAllocationDto> activePurchases)
        {
            foreach (var group in activePurchases
                .Where(p => p.IsIssued)
                .GroupBy(p => p.VendIssued_RefID!.Value))
            {
                var totalPurchaseQty = group.Sum(p => p.PurchaseQty);
                var maxReceivedQty = group.Max(p => p.ReceivedQty);
                if (totalPurchaseQty < maxReceivedQty)
                {
                    var poNo = group.First().MasterPONo ?? group.Key.ToString();
                    return (true, poNo, maxReceivedQty);
                }
            }
            return (false, string.Empty, 0);
        }

        private static bool IsItemInvalid(PpcOrderItemDto i)
        {
            if (i.IsLockedInUi) return false;

            var activePurchases = i.Purchases
                .Where(p => !string.Equals(p.Status, "Cancelled", StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (!i.IsDirty)
            {
                return activePurchases.Any(p => p.PurchaseQty <= 0 || p.ProcessID <= 0);
            }

            return (i.StockQty > 0 && i.StockQty > i.AvailableInHandStock) ||
                   i.StockQty < i.MinAllowedStockQty ||
                   i.SFStockAllocations.Any(a => a.AllocatedQty < a.AlreadyIssuedQty || (a.AllocatedQty > 0 && a.AllocatedQty > a.AvailableQty)) ||
                   activePurchases.Any(p => p.PurchaseQty <= 0 || p.ProcessID <= 0) ||
                   FindIssuedPurchaseFloorViolation(activePurchases).Violated ||
                   ((i.IsPlanned || i.HasDeltaQty) && i.AllocatedQty > 0 && i.HubSchedules.Any(h => h.StartDate > h.EndDate));
        }

        public List<PpcOrderItemDto> HiddenInvalidItems =>
            HasActiveItemSearch && OrderHeader != null
                ? OrderHeader.Items.Where(i => i.Authorized && !i.IsLockedInUi && IsItemInvalid(i) && !MatchesItemSearch(i)).ToList()
                : new List<PpcOrderItemDto>();

        public void OnItemSearchInput(ChangeEventArgs e)
        {
            ItemSearchInput = e.Value?.ToString() ?? string.Empty;
            CancelPendingSearchDebounce();

            if (string.IsNullOrWhiteSpace(ItemSearchInput))
            {
                AppliedItemSearch = string.Empty;
                return;
            }

            var cts = new CancellationTokenSource();
            _searchDebounceCts = cts;
            var pendingText = ItemSearchInput.Trim();

            _ = Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(250, cts.Token);
                    await InvokeAsync(() =>
                    {
                        if (!cts.IsCancellationRequested && !_isDisposed)
                        {
                            AppliedItemSearch = pendingText;
                            StateHasChanged();
                        }
                    });
                }
                catch (TaskCanceledException) { }
                catch (ObjectDisposedException) { }
            });
        }

        public void OnItemSearchKeyDown(KeyboardEventArgs e)
        {
            if (e.Key == "Enter")
            {
                CancelPendingSearchDebounce();
                AppliedItemSearch = ItemSearchInput.Trim();
            }
            else if (e.Key == "Escape")
            {
                ClearItemSearch();
            }
        }

        public void ClearItemSearch()
        {
            CancelPendingSearchDebounce();
            ItemSearchInput = string.Empty;
            AppliedItemSearch = string.Empty;
        }

        public void JumpToItem(string compItemId, string targetTab = "ToPlan")
        {
            CancelPendingSearchDebounce();
            ItemSearchInput = compItemId;
            AppliedItemSearch = compItemId;
            ActiveTab = targetTab;
        }

        private void CancelPendingSearchDebounce()
        {
            if (_searchDebounceCts != null)
            {
                try { _searchDebounceCts.Cancel(); } catch { }
                try { _searchDebounceCts.Dispose(); } catch { }
                _searchDebounceCts = null;
            }
        }

        public void Dispose()
        {
            _isDisposed = true;
            CancelPendingSearchDebounce();
        }

        public void MarkItemDirty(PpcOrderItemDto item)
        {
            if (item != null && !item.IsLockedInUi)
            {
                item.IsDirty = true;
            }
        }

        public void OnItemAllocationChanged(PpcOrderItemDto? item)
        {
            if (item == null || item.IsLockedInUi) return;
            item.IsDirty = true;
            SyncHubPlannedQty(item);
        }

        private static void SyncHubPlannedQty(PpcOrderItemDto item)
        {
            foreach (var hub in item.HubSchedules)
            {
                hub.PlannedQty = item.AllocatedQty > 0 ? item.AllocatedQty : 0;
            }
        }

        private static bool IsItemReadyToSave(PpcOrderItemDto i) =>
            i.Authorized && !i.IsLockedInUi && i.IsDirty && (i.IsPlanned || i.IsSavedPlan || i.HasDeltaQty);

        public bool HasUnsavedNotes =>
            !string.Equals((PlanningNotes ?? string.Empty).Trim(), (_initialPlanningNotes ?? string.Empty).Trim(), StringComparison.Ordinal);

        public bool HasUnsavedChanges =>
            OrderHeader != null && (OrderHeader.Items.Any(IsItemReadyToSave) || HasUnsavedNotes);

        public int UnsavedItemsCount =>
            OrderHeader?.Items.Count(IsItemReadyToSave) ?? 0;

        public bool CanSavePlan =>
            OrderHeader != null &&
            HasUnsavedChanges &&
            OrderHeader.Items.Any(i => i.Authorized) &&
            !OrderHeader.Items.Where(i => i.Authorized && !i.IsLockedInUi).Any(IsItemInvalid);

        // ── SF Stock Modal State ───────────────────────────────────────────────
        public PpcOrderItemDto? ActiveSfItem { get; set; }
        public bool ShowSfModal { get; set; } = false;

        // ── Exception / Revision Modal State ───────────────────────────────────
        public PpcOrderItemDto? ExceptionItem { get; set; }
        public bool ShowExceptionModal { get; set; } = false;
        public string ExceptionType { get; set; } = "UnlockPlan";
        public int ExceptionAffectedQty { get; set; } = 0;
        public int? ExceptionSelectedPurchaseEntryId { get; set; }
        public int? ExceptionSelectedSfSooRefId { get; set; }
        public string ExceptionReason { get; set; } = string.Empty;
        public bool IsProcessingException { get; set; } = false;

        public void OpenSfModal(PpcOrderItemDto item)
        {
            if (!item.Authorized) return;

            foreach (var lot in item.AvailableSFLots)
            {
                if (!item.SFStockAllocations.Any(a => a.SOO_RefID == lot.EntryID))
                {
                    item.SFStockAllocations.Add(new PpcItemSFAllocationDto
                    {
                        SOO_RefID = lot.EntryID,
                        ProcessID = lot.ProcessID,
                        ProcessName = lot.ProcessName,
                        LotNo = lot.LotNo,
                        BatchNo = lot.BatchNo,
                        Shelf_RefID = lot.Shelf_RefID,
                        StoreLocation = lot.StoreLocation,
                        AvailableQty = lot.AvailableQty,
                        AllocatedQty = 0,
                        AlreadyIssuedQty = 0
                    });
                }
            }

            ActiveSfItem = item;
            ShowSfModal = true;
        }

        public void CloseSfModal()
        {
            if (ActiveSfItem != null)
            {
                ActiveSfItem.SFStockAllocations.RemoveAll(a => a.AllocatedQty <= 0 && a.AlreadyIssuedQty <= 0);
            }
            ShowSfModal = false;
            ActiveSfItem = null;
        }

        public void SetMaxSfAllocation(PpcItemSFAllocationDto alloc)
        {
            alloc.AllocatedQty = alloc.AvailableQty;
            OnItemAllocationChanged(ActiveSfItem);
        }

        public void ClearSfAllocation(PpcItemSFAllocationDto alloc)
        {
            if (alloc.AlreadyIssuedQty > 0)
            {
                alloc.AllocatedQty = alloc.AlreadyIssuedQty;
                OnItemAllocationChanged(ActiveSfItem);
                return;
            }
            alloc.AllocatedQty = 0;
            OnItemAllocationChanged(ActiveSfItem);
        }

        protected override async Task OnInitializedAsync()
        {
            await InitializeCustomerRestrictionAsync();
            await LoadHideCustomerNameSettingAsync();
            await LoadDefaultExcessQtyPercentageAsync();
            await LoadAuthorizedOrdersAsync();

            string? initialOrderNo = !string.IsNullOrWhiteSpace(OrderNoParam)
                ? OrderNoParam
                : OrderNoQuery;

            if (!string.IsNullOrWhiteSpace(initialOrderNo))
            {
                SelectedOrderNo = initialOrderNo.Trim();
                SelectedOrderItem = AuthorizedOrders.FirstOrDefault(o => string.Equals(o.OrderNo, SelectedOrderNo, StringComparison.OrdinalIgnoreCase));
                await LoadOrderDetailsAsync(SelectedOrderNo);
            }
        }

        private async Task LoadHideCustomerNameSettingAsync()
        {
            HideCustomerName = false;
            try
            {
                var hideVal = await DbHelper.getGeneralDataValueAsync("HideCustomerName");
                HideCustomerName = string.Equals(hideVal?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(hideVal?.Trim(), "1", StringComparison.Ordinal);
            }
            catch
            {
                HideCustomerName = false;
            }
        }

        private async Task LoadDefaultExcessQtyPercentageAsync()
        {
            DefaultExcessQtyPercentage = 50;
            try
            {
                var val = await DbHelper.getGeneralDataValueAsync("PPC_DefaultExcessQtyPercentage");
                if (!string.IsNullOrWhiteSpace(val) &&
                    double.TryParse(val.Trim(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double parsed) &&
                    parsed >= 0 && parsed <= 1000)
                {
                    DefaultExcessQtyPercentage = parsed;
                }
            }
            catch
            {
                DefaultExcessQtyPercentage = 50;
            }
        }

        private async Task InitializeCustomerRestrictionAsync()
        {
            IsCustomerRestricted = false;
            _allowedCustCodes.Clear();

            try
            {
                var restrictVal = await DbHelper.getGeneralDataValueAsync("RestrictByUserCustomers");
                bool isSettingEnabled = string.Equals(restrictVal?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                     || string.Equals(restrictVal?.Trim(), "1", StringComparison.Ordinal);

                if (!isSettingEnabled) return;

                var authState = await AuthStateProvider.GetAuthenticationStateAsync();
                var user = authState.User;
                await PermissionService.InitializeAsync(user.Identity?.Name);

                bool isAdmin = PermissionService.IsAdministrator
                    || user.IsInRole("Admin")
                    || user.IsInRole("Administrator")
                    || string.Equals(user.Identity?.Name, "admin", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(user.Identity?.Name, "administrator", StringComparison.OrdinalIgnoreCase)
                    || (user.Identity?.Name?.StartsWith("Admin", StringComparison.OrdinalIgnoreCase) == true);

                bool isDirector = user.Claims.Any(c =>
                    c.Type == ClaimTypes.Role &&
                    string.Equals(c.Value?.Trim(), "Director", StringComparison.OrdinalIgnoreCase));

                if (isAdmin || isDirector) return;

                IsCustomerRestricted = true;

                int userId = 0;
                var idClaim = user.FindFirst(ClaimTypes.NameIdentifier)?.Value;
                if (!int.TryParse(idClaim, out userId) || userId <= 0)
                {
                    var userName = user.Identity?.Name?.Trim();
                    if (!string.IsNullOrWhiteSpace(userName))
                    {
                        userId = await DbHelper.getSingleIntValueasync("UserID", "Users", $"WHERE UserName = '{userName.Replace("'", "''")}'");
                    }
                }

                if (userId > 0)
                {
                    var assignments = await UserService.GetCustomersWithUserAssignmentAsync(userId);
                    foreach (var c in assignments.Where(x => x.IsAssigned && !string.IsNullOrWhiteSpace(x.CustCode)))
                    {
                        _allowedCustCodes.Add(c.CustCode.Trim());
                    }
                }
            }
            catch
            {
                // Fail-safe: do not crash page on transient lookup error
            }
        }

        private async Task LoadAuthorizedOrdersAsync()
        {
            try
            {
                var allOrders = await PpcPlanningService.GetAuthorizedOrdersForPlanningAsync();
                if (IsCustomerRestricted)
                {
                    AuthorizedOrders = allOrders
                        .Where(o => !string.IsNullOrWhiteSpace(o.CustCode) && _allowedCustCodes.Contains(o.CustCode.Trim()))
                        .ToList();
                }
                else
                {
                    AuthorizedOrders = allOrders;
                }

                if (!string.IsNullOrWhiteSpace(SelectedOrderNo))
                {
                    SelectedOrderItem = AuthorizedOrders.FirstOrDefault(o => string.Equals(o.OrderNo, SelectedOrderNo, StringComparison.OrdinalIgnoreCase));
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Failed to load orders",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public Task<IEnumerable<PpcOrderSummaryListItem>> SearchOrders(string searchText)
        {
            var baseList = FilteredAuthorizedOrders;
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult(baseList);

            string term = searchText.Trim();
            var filtered = HideCustomerName
                ? baseList.Where(o =>
                    (!string.IsNullOrEmpty(o.InternalRefNo) && o.InternalRefNo.Contains(term, StringComparison.OrdinalIgnoreCase)) ||
                    (!string.IsNullOrEmpty(o.CustCode) && o.CustCode.Contains(term, StringComparison.OrdinalIgnoreCase)))
                : baseList.Where(o =>
                    (!string.IsNullOrEmpty(o.OrderNo) && o.OrderNo.Contains(term, StringComparison.OrdinalIgnoreCase)) ||
                    (!string.IsNullOrEmpty(o.InternalRefNo) && o.InternalRefNo.Contains(term, StringComparison.OrdinalIgnoreCase)) ||
                    (!string.IsNullOrEmpty(o.CustCode) && o.CustCode.Contains(term, StringComparison.OrdinalIgnoreCase)));

            return Task.FromResult(filtered);
        }

        public void SetOrderFilterMode(string mode)
        {
            OrderFilterMode = mode;
        }

        public async Task OnOrderSelectedAsync(PpcOrderSummaryListItem? order)
        {
            SelectedOrderItem = order;
            SelectedOrderNo = order?.OrderNo ?? string.Empty;
            _unlockedRevisionItemIds.Clear();
            ClearItemSearch();

            if (!string.IsNullOrWhiteSpace(SelectedOrderNo))
            {
                await LoadOrderDetailsAsync(SelectedOrderNo);
            }
            else
            {
                OrderHeader = null;
            }
        }

        public async Task ReloadCurrentOrderAsync()
        {
            if (!string.IsNullOrWhiteSpace(SelectedOrderNo))
            {
                await LoadAuthorizedOrdersAsync();
                await LoadOrderDetailsAsync(SelectedOrderNo);
            }
        }

        private async Task LoadOrderDetailsAsync(string orderNo, bool preserveActiveTab = false)
        {
            try
            {
                IsLoading = true;
                var loadedHeader = await PpcPlanningService.GetOrderForPlanningAsync(orderNo);
                if (loadedHeader != null && IsCustomerRestricted)
                {
                    var custCode = loadedHeader.CustCode?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(custCode) || !_allowedCustCodes.Contains(custCode))
                    {
                        OrderHeader = null;
                        SelectedOrderItem = null;
                        SelectedOrderNo = string.Empty;
                        NotificationService.Notify(new NotificationMessage
                        {
                            Severity = NotificationSeverity.Warning,
                            Summary = "Access Restricted",
                            Detail = $"You are not authorized to plan orders for customer {custCode}.",
                            Duration = 5000
                        });
                        return;
                    }
                }
                OrderHeader = loadedHeader;
                if (OrderHeader != null)
                {
                    PlanningNotes = OrderHeader.Notes ?? string.Empty;
                    _initialPlanningNotes = PlanningNotes;

                    foreach (var item in OrderHeader.Items)
                    {
                        if (_unlockedRevisionItemIds.Contains(item.CompItemID))
                        {
                            item.IsUnlockedForRevision = true;
                        }

                        foreach (var hub in item.HubSchedules)
                        {
                            if (!item.IsSavedPlan && hub.PlannedQty == 0)
                            {
                                hub.PlannedQty = item.AllocatedQty > 0 ? item.AllocatedQty : item.OrderQty;
                            }
                        }
                    }

                    if (!preserveActiveTab)
                    {
                        ActiveTab = OrderHeader.ActionRequiredItemsCount > 0 ? "ToPlan" : "Planned";
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Error Loading Order",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
            finally
            {
                IsLoading = false;
            }
        }

        public async Task LockItemRevisionAsync(PpcOrderItemDto item)
        {
            _unlockedRevisionItemIds.Remove(item.CompItemID);
            item.IsUnlockedForRevision = false;
            if (!string.IsNullOrWhiteSpace(SelectedOrderNo))
            {
                await LoadOrderDetailsAsync(SelectedOrderNo, preserveActiveTab: false);
            }
        }

        // ── Exception Modal Logic ──────────────────────────────────────────────
        public void OpenExceptionModal(PpcOrderItemDto item, string? presetExceptionType = null, int? presetPurchaseEntryId = null)
        {
            if (!item.Authorized) return;

            ExceptionItem = item;
            ExceptionReason = string.Empty;
            ExceptionSelectedPurchaseEntryId = presetPurchaseEntryId;
            ExceptionSelectedSfSooRefId = item.SFStockAllocations.FirstOrDefault(a => a.AllocatedQty > a.AlreadyIssuedQty)?.SOO_RefID;

            if (!string.IsNullOrEmpty(presetExceptionType))
            {
                ExceptionType = presetExceptionType;
            }
            else if (item.Purchases.Any(p => p.CanCancelIssuedPo))
            {
                ExceptionType = "CancelMakerPO";
                ExceptionSelectedPurchaseEntryId ??= item.Purchases.First(p => p.CanCancelIssuedPo).EntryID;
            }
            else if (item.Purchases.Any(p => p.CanShortCloseIssuedPo))
            {
                ExceptionType = "ShortCloseMakerPO";
                ExceptionSelectedPurchaseEntryId ??= item.Purchases.First(p => p.CanShortCloseIssuedPo).EntryID;
            }
            else
            {
                ExceptionType = "UnlockPlan";
            }

            UpdateDefaultExceptionQty();
            ShowExceptionModal = true;
        }

        public void OnExceptionTypeChanged(string newType)
        {
            ExceptionType = newType;
            if (ExceptionItem != null)
            {
                if (newType == "CancelMakerPO")
                {
                    ExceptionSelectedPurchaseEntryId = ExceptionItem.Purchases.FirstOrDefault(p => p.CanCancelIssuedPo || !p.IsIssued)?.EntryID;
                }
                else if (newType == "ShortCloseMakerPO")
                {
                    ExceptionSelectedPurchaseEntryId = ExceptionItem.Purchases.FirstOrDefault(p => p.CanShortCloseIssuedPo)?.EntryID;
                }
                else if (newType == "SFStockRelease")
                {
                    ExceptionSelectedSfSooRefId = ExceptionItem.SFStockAllocations.FirstOrDefault(a => a.AllocatedQty > a.AlreadyIssuedQty)?.SOO_RefID;
                }
            }
            UpdateDefaultExceptionQty();
        }

        public void OnExceptionSfLotChanged(ChangeEventArgs e)
        {
            if (int.TryParse(e.Value?.ToString(), out int sooRefId))
            {
                ExceptionSelectedSfSooRefId = sooRefId;
                UpdateDefaultExceptionQty();
            }
        }

        public void UpdateDefaultExceptionQty()
        {
            if (ExceptionItem == null)
            {
                ExceptionAffectedQty = 0;
                return;
            }

            switch (ExceptionType)
            {
                case "FinishStockRelease":
                    ExceptionAffectedQty = Math.Max(0, ExceptionItem.StockQty - ExceptionItem.AlreadyAdjustedStockQty);
                    break;
                case "FinishStockRejection":
                    ExceptionAffectedQty = Math.Max(0, ExceptionItem.AlreadyAdjustedStockQty - ExceptionItem.RejectedStockQty);
                    break;
                case "SFStockRelease":
                {
                    var alloc = ExceptionItem.SFStockAllocations.FirstOrDefault(a => a.SOO_RefID == ExceptionSelectedSfSooRefId);
                    ExceptionAffectedQty = alloc != null ? Math.Max(0, alloc.AllocatedQty - alloc.AlreadyIssuedQty) : 0;
                    break;
                }
                case "SFStockRejection":
                    ExceptionAffectedQty = Math.Max(0, ExceptionItem.SFStockQty - ExceptionItem.RejectedSFQty);
                    break;
                case "CancelMakerPO":
                {
                    var p = ExceptionItem.Purchases.FirstOrDefault(x => x.EntryID == ExceptionSelectedPurchaseEntryId);
                    ExceptionAffectedQty = p?.PurchaseQty ?? 0;
                    break;
                }
                case "ShortCloseMakerPO":
                {
                    var p = ExceptionItem.Purchases.FirstOrDefault(x => x.EntryID == ExceptionSelectedPurchaseEntryId);
                    ExceptionAffectedQty = p != null ? Math.Max(0, p.PurchaseQty - p.ReceivedQty) : 0;
                    break;
                }
                default:
                    ExceptionAffectedQty = 0;
                    break;
            }
        }

        public void CloseExceptionModal()
        {
            ShowExceptionModal = false;
            ExceptionItem = null;
            ExceptionReason = string.Empty;
        }

        public async Task SubmitExceptionAsync()
        {
            if (OrderHeader == null || ExceptionItem == null || IsProcessingException) return;

            if (string.IsNullOrWhiteSpace(ExceptionReason))
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Warning,
                    Summary = "Reason Required",
                    Detail = "Please provide a clear reason for this exception/revision.",
                    Duration = 4000
                });
                return;
            }

            IsProcessingException = true;
            try
            {
                var authState = await AuthStateProvider.GetAuthenticationStateAsync();
                string currentUserName = authState.User.Identity?.Name ?? "PPC Planner";

                var request = new PpcExceptionActionRequest
                {
                    OrderNo = OrderHeader.OrderNo,
                    ItemID = ExceptionItem.CompItemID,
                    ExceptionType = ExceptionType,
                    AffectedQty = ExceptionAffectedQty,
                    PurchaseSplitEntryID = ExceptionSelectedPurchaseEntryId,
                    SfAllocationSooRefID = ExceptionSelectedSfSooRefId,
                    Reason = ExceptionReason.Trim(),
                    ActionBy = currentUserName
                };

                var result = await PpcPlanningService.ExecutePlanningExceptionAsync(request);
                if (result.Success)
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Success,
                        Summary = "Exception Applied",
                        Detail = result.Message,
                        Duration = 5000
                    });

                    string targetItemId = ExceptionItem.CompItemID;
                    _unlockedRevisionItemIds.Add(targetItemId);
                    CloseExceptionModal();

                    await LoadAuthorizedOrdersAsync();
                    await LoadOrderDetailsAsync(OrderHeader.OrderNo, preserveActiveTab: true);
                    ActiveTab = "ToPlan";
                }
                else
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Error,
                        Summary = "Exception Failed",
                        Detail = result.Message,
                        Duration = 5000
                    });
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsProcessingException = false;
            }
        }

        // ── Purchase Splits ────────────────────────────────────────────────────
        public async Task AddPurchaseSplit(PpcOrderItemDto item)
        {
            if (!item.Authorized || item.IsLockedInUi) return;

            var split = new PpcItemPurchaseAllocationDto
            {
                ProcessID = 0,
                ProcessName = "",
                VendID = null,
                MakerName = null,
                PurchaseQty = Math.Max(0, item.RemainingToPlanQty),
                PurchaseRate = 0,
                ExcessQtyPercentage = DefaultExcessQtyPercentage,
                Status = "Active"
            };

            if (item.AvailablePurchaseProcesses.Count == 1)
            {
                var singleProc = item.AvailablePurchaseProcesses.First();
                split.ProcessID = singleProc.ProcessID;
                split.ProcessName = singleProc.ProcessName;
                await LoadMakersForSplitAsync(item, split);
            }

            item.Purchases.Add(split);
            item.IsDirty = true;
            SyncHubPlannedQty(item);
            await InvokeAsync(StateHasChanged);
        }

        public void RemovePurchaseSplit(PpcOrderItemDto item, PpcItemPurchaseAllocationDto split)
        {
            if (split.IsIssued) return;
            item.Purchases.Remove(split);
            SyncHubPlannedQty(item);
            item.IsDirty = item.IsSavedPlan || item.HasDeltaQty || item.IsPlanned || item.Purchases.Any();
        }

        public async Task OnPurchaseProcessChanged(PpcOrderItemDto item, PpcItemPurchaseAllocationDto split, ChangeEventArgs e)
        {
            if (split.IsIssued) return;
            if (int.TryParse(e.Value?.ToString(), out int procId))
            {
                split.ProcessID = procId;
                var proc = item.AvailablePurchaseProcesses.FirstOrDefault(p => p.ProcessID == procId);
                split.ProcessName = proc?.ProcessName ?? string.Empty;
                split.VendID = null;
                split.MakerName = null;
                item.IsDirty = true;

                await LoadMakersForSplitAsync(item, split);
            }
        }

        private async Task LoadMakersForSplitAsync(PpcOrderItemDto item, PpcItemPurchaseAllocationDto split)
        {
            if (split.ProcessID > 0)
            {
                try
                {
                    split.AvailableMakers = await PpcPlanningService.GetMakersForItemAndProcessAsync(item.CompItemID, split.ProcessID);
                }
                catch (Exception ex)
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "Makers Lookup",
                        Detail = ex.Message,
                        Duration = 3000
                    });
                }
            }
            else
            {
                split.AvailableMakers.Clear();
            }

            await InvokeAsync(StateHasChanged);
        }

        public void OnMakerChanged(PpcOrderItemDto item, PpcItemPurchaseAllocationDto split, ChangeEventArgs e)
        {
            if (split.IsIssued) return;
            if (int.TryParse(e.Value?.ToString(), out int vendId) && vendId > 0)
            {
                split.VendID = vendId;
                var maker = split.AvailableMakers.FirstOrDefault(m => m.VendID == vendId);
                split.MakerName = maker?.MakerName;
                split.PurchaseRate = maker?.Rate ?? 0;
            }
            else
            {
                split.VendID = null;
                split.MakerName = null;
                split.PurchaseRate = 0;
            }
            item.IsDirty = true;
        }

        public async Task SavePlanAsync()
        {
            if (IsSaving || OrderHeader == null) return;

            var authorizedItems = OrderHeader.Items.Where(i => i.Authorized).ToList();
            if (!authorizedItems.Any())
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Warning,
                    Summary = "No Authorized Items",
                    Detail = "This order has no authorized items to plan. Material planning is restricted until authorized by a Director.",
                    Duration = 5000
                });
                return;
            }

            var itemsToSave = authorizedItems.Where(IsItemReadyToSave).ToList();
            if (!itemsToSave.Any() && !HasUnsavedNotes)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Info,
                    Summary = "No Unsaved Changes",
                    Detail = "Please modify an item (allocate Finish Stock, SF Stock, or add/edit a Maker PO split) before saving.",
                    Duration = 4000
                });
                return;
            }

            foreach (var item in itemsToSave)
            {
                if (item.StockQty < item.MinAllowedStockQty)
                {
                    if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "Finish Stock Floor Violated",
                        Detail = $"Finish Stock for {item.CompItemID} cannot be reduced below {item.MinAllowedStockQty} pcs (already withdrawn/rejected in store). Use 'Handle Exception' to record QC rejection.",
                        Duration = 5000
                    });
                    return;
                }

                if (item.StockQty > 0 && item.StockQty > item.AvailableInHandStock)
                {
                    if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "Invalid Finish Stock Qty",
                        Detail = $"Finish Stock quantity for {item.CompItemID} ({item.StockQty}) exceeds available finish stock ({item.AvailableInHandStock}).",
                        Duration = 5000
                    });
                    return;
                }

                foreach (var sfAlloc in item.SFStockAllocations)
                {
                    if (sfAlloc.AllocatedQty < sfAlloc.AlreadyIssuedQty)
                    {
                        if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                        NotificationService.Notify(new NotificationMessage
                        {
                            Severity = NotificationSeverity.Warning,
                            Summary = "SF Allocation Floor Violated",
                            Detail = $"Lot {sfAlloc.LotNo} for {item.CompItemID} cannot be reduced below already-issued quantity ({sfAlloc.AlreadyIssuedQty} pcs).",
                            Duration = 5000
                        });
                        return;
                    }

                    if (sfAlloc.AllocatedQty > 0 && sfAlloc.AllocatedQty > sfAlloc.AvailableQty)
                    {
                        if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                        NotificationService.Notify(new NotificationMessage
                        {
                            Severity = NotificationSeverity.Warning,
                            Summary = "Invalid SF Allocation",
                            Detail = $"Allocated quantity ({sfAlloc.AllocatedQty}) exceeds available SF stock ({sfAlloc.AvailableQty}) for lot {sfAlloc.LotNo} on item {item.CompItemID}.",
                            Duration = 5000
                        });
                        return;
                    }
                }

                var activePurchases = item.Purchases.Where(p => !string.Equals(p.Status, "Cancelled", StringComparison.OrdinalIgnoreCase)).ToList();
                if (activePurchases.Any(p => p.PurchaseQty <= 0 || p.ProcessID <= 0))
                {
                    if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "Incomplete Purchase Split",
                        Detail = $"Please select a valid Process and Quantity (> 0) for all purchase allocations in item {item.CompItemID}.",
                        Duration = 5000
                    });
                    return;
                }

                var poFloorViolation = FindIssuedPurchaseFloorViolation(activePurchases);
                if (poFloorViolation.Violated)
                {
                    if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "PO Qty Floor Violated",
                        Detail = $"PO #{poFloorViolation.MasterPONo} for {item.CompItemID} cannot be less than already received qty ({poFloorViolation.ReceivedQty} pcs).",
                        Duration = 5000
                    });
                    return;
                }

                if (item.AllocatedQty > 0 && item.HubSchedules.Any(h => h.StartDate > h.EndDate))
                {
                    if (HasActiveItemSearch && !MatchesItemSearch(item)) JumpToItem(item.CompItemID, "ToPlan");
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Warning,
                        Summary = "Invalid Hub Schedule",
                        Detail = $"Hub Start Date cannot be later than End Date for item {item.CompItemID}.",
                        Duration = 5000
                    });
                    return;
                }

                foreach (var hub in item.HubSchedules)
                {
                    if (item.AllocatedQty <= 0)
                    {
                        hub.PlannedQty = 0;
                    }
                    else if (hub.PlannedQty == 0)
                    {
                        hub.PlannedQty = item.AllocatedQty;
                    }
                }
            }

            IsSaving = true;

            try
            {
                var authState = await AuthStateProvider.GetAuthenticationStateAsync();
                var currentUserName = authState.User.Identity?.Name ?? "PPC Planner";

                var request = new PpcPlanSaveRequest
                {
                    OrderNo = OrderHeader.OrderNo,
                    PlannedBy = currentUserName,
                    Notes = PlanningNotes,
                    Items = authorizedItems
                };

                bool ok = await PpcPlanningService.SavePpcPlanAndDispatchTasksAsync(request);

                if (ok)
                {
                    _unlockedRevisionItemIds.Clear();

                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Success,
                        Summary = "PPC Plan Saved & Dispatched",
                        Detail = itemsToSave.Any()
                            ? $"Saved {itemsToSave.Count} item(s) for Order {GetDisplayOrderNo(OrderHeader)}. Tasks dispatched to Stock, Purchaser, and Hub Supervisors."
                            : $"Planning notes updated for Order {GetDisplayOrderNo(OrderHeader)}.",
                        Duration = 5000
                    });

                    await LoadAuthorizedOrdersAsync();
                    await LoadOrderDetailsAsync(OrderHeader.OrderNo, preserveActiveTab: false);

                    if (HasActiveItemSearch &&
                        ((ActiveTab == "ToPlan" && !FilteredToPlanItems.Any()) ||
                         (ActiveTab == "Planned" && !FilteredLockedPlannedItems.Any())))
                    {
                        ClearItemSearch();
                    }
                }
                else
                {
                    NotificationService.Notify(new NotificationMessage
                    {
                        Severity = NotificationSeverity.Error,
                        Summary = "Save Failed",
                        Detail = "An error occurred while saving the PPC plan. Please try again.",
                        Duration = 4000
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
                    Duration = 5000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }
    }
}
