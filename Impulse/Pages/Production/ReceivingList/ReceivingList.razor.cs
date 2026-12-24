using BlazorContextMenu;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services;
using Impulse.Services.Production;
using Impulse.Shared.Components;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Components.Web;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Pages.Production.ReceivingList
{
    public partial class ReceivingList : ComponentBase
    {
        [Inject] public IMakerRcvListService RcvListService { get; set; } = default!;
        [Inject] public IReportNavigationService ReportNavigationService { get; set; } = default!;
        [Inject] public Radzen.NotificationService NotificationService { get; set; } = default!;
        [Inject] public NavigationManager NavigationManager { get; set; } = default!;
        [Inject] public AuthenticationStateProvider AuthenticationStateProvider { get; set; } = default!;
        [Inject] public IBlazorContextMenuService BlazorContextMenuService { get; set; } = default!;
        [Inject] public SecurityService SecurityService { get; set; } = default!;
        [Inject] public Impulse.Services.WorkflowTasks.IWorkflowTaskEngine WorkflowTaskEngine { get; set; } = default!;
        [Inject] public DataAccessLibrary.Interface.Production.IProductionDeletionDataAccess ProductionDeletionDataAccess { get; set; } = default!;
        [Inject] public IDBHelperService DbHelper { get; set; } = default!;

        public bool HasClosingProcessConfigured { get; set; } = false;

        // ─────────────────────────────────────────────────────────────
        // State
        // ─────────────────────────────────────────────────────────────
        public MakerRcvListFilter Filter { get; set; } = new MakerRcvListFilter();
        public List<MakerRcvListItem> AllItems { get; set; } = new List<MakerRcvListItem>();
        public HashSet<long> PendingDeletionVrdEntryIds { get; set; } = new HashSet<long>();
        public bool ShowDeleteReasonModal { get; set; } = false;
        public string DeleteRequestReason { get; set; } = string.Empty;
        public bool IsSubmittingDeleteRequest { get; set; } = false;
        public MakerRcvListItem? DeletingItem { get; set; } = null;
        private string _clientSearchTerm = string.Empty;
        public string ClientSearchTerm
        {
            get => _clientSearchTerm;
            set
            {
                if (_clientSearchTerm != value)
                {
                    _clientSearchTerm = value;
                    currentPage = 1;
                }
            }
        }
        public string LastReportSql { get; set; } = string.Empty;
        public bool IsLoading { get; set; } = false;
        public bool HasPendingFilterChanges { get; set; } = false;
        private long _loadVersion = 0;
        public MakerRcvListItem? SelectedItem { get; set; } = null;

        // Paging Parameters
        private int currentPage = 1;
        private int pageSize = 50;
        public int CurrentPage => currentPage;
        public int PageSize => pageSize;
        public int TotalCount => FilteredItems.Count;
        public int TotalPages => Math.Max(1, (int)Math.Ceiling((double)TotalCount / pageSize));

        public List<MakerRcvListItem> PagedItems => FilteredItems
            .Skip((currentPage - 1) * pageSize)
            .Take(pageSize)
            .ToList();

        public void GoToPage(int page)
        {
            if (page < 1) page = 1;
            if (page > TotalPages) page = TotalPages;
            currentPage = page;
            StateHasChanged();
        }

        public void SetPageSize(int size)
        {
            pageSize = size;
            currentPage = 1;
            StateHasChanged();
        }

        // Summary Statistics (Calculated across all filtered items)
        public decimal TotalRcvdQty => FilteredItems.Sum(i => i.RcvdQty);
        public decimal TotalWastageQty => FilteredItems.Sum(i => i.WastageTotal);
        public decimal TotalReWorkQty => FilteredItems.Sum(i => i.ReWorkQty);
        public decimal TotalStoreTransferQty => FilteredItems.Sum(i => i.StoreTransferQty);
        public decimal TotalDispatchQty => FilteredItems.Sum(i => i.DispatchQty);

        // Row Selection State (Checkboxes matching legacy frmMakerRcvList.frm)
        public HashSet<long> SelectedVrdEntryIds { get; set; } = new();

        public bool IsAllSelected =>
            PagedItems.Any() && PagedItems.All(i => SelectedVrdEntryIds.Contains(i.VRD_EntryID));

        public void ToggleSelectAll(ChangeEventArgs e)
        {
            bool check = (bool)(e.Value ?? false);
            if (check)
            {
                foreach (var item in PagedItems)
                {
                    SelectedVrdEntryIds.Add(item.VRD_EntryID);
                }
            }
            else
            {
                foreach (var item in PagedItems)
                {
                    SelectedVrdEntryIds.Remove(item.VRD_EntryID);
                }
            }
        }

        public void ToggleRowSelection(long vrdEntryId, bool isChecked)
        {
            if (isChecked)
            {
                SelectedVrdEntryIds.Add(vrdEntryId);
            }
            else
            {
                SelectedVrdEntryIds.Remove(vrdEntryId);
            }
        }

        public void SelectAllFiltered()
        {
            foreach (var item in FilteredItems)
            {
                SelectedVrdEntryIds.Add(item.VRD_EntryID);
            }
        }

        public void ClearSelection()
        {
            SelectedVrdEntryIds.Clear();
        }

        // Manual PTC panel
        public bool ShowManualPTCPanel { get; set; } = false;
        public string ManualPTCLotNo { get; set; } = string.Empty;
        public string ManualPTCValue { get; set; } = string.Empty;

        // ─────────────────────────────────────────────────────────────
        // Multi-select typeahead bindings
        // ─────────────────────────────────────────────────────────────
        private IList<LookupItemInt> _selectedMakers = new List<LookupItemInt>();
        public IList<LookupItemInt> SelectedMakers
        {
            get => _selectedMakers;
            set
            {
                _selectedMakers = value ?? new List<LookupItemInt>();
                Filter.MakerIds = _selectedMakers.Select(m => m.Id).ToHashSet();
                MarkFiltersDirty();
            }
        }

        private IList<LookupItemString> _selectedCategories = new List<LookupItemString>();
        public IList<LookupItemString> SelectedCategories
        {
            get => _selectedCategories;
            set
            {
                _selectedCategories = value ?? new List<LookupItemString>();
                Filter.ItemCatIds = _selectedCategories.Select(c => c.Id).ToHashSet();
                MarkFiltersDirty();
            }
        }

        private IList<LookupItemInt> _selectedGroups = new List<LookupItemInt>();
        public IList<LookupItemInt> SelectedGroups
        {
            get => _selectedGroups;
            set
            {
                _selectedGroups = value ?? new List<LookupItemInt>();
                Filter.ItemGroupIds = _selectedGroups.Select(g => g.Id).ToHashSet();
                MarkFiltersDirty();
            }
        }

        private IList<LookupItemInt> _selectedProcesses = new List<LookupItemInt>();
        public IList<LookupItemInt> SelectedProcesses
        {
            get => _selectedProcesses;
            set
            {
                _selectedProcesses = value ?? new List<LookupItemInt>();
                Filter.ProcessIds = _selectedProcesses.Select(p => p.Id).ToHashSet();
                MarkFiltersDirty();
            }
        }

        private IList<LookupItemString> _selectedCustomers = new List<LookupItemString>();
        public IList<LookupItemString> SelectedCustomers
        {
            get => _selectedCustomers;
            set
            {
                _selectedCustomers = value ?? new List<LookupItemString>();
                Filter.CustomerCodes = _selectedCustomers.Select(c => c.Id).ToHashSet();
                MarkFiltersDirty();
            }
        }

        private LookupItemString? _selectedArticle;
        public LookupItemString? SelectedArticle
        {
            get => _selectedArticle;
            set
            {
                _selectedArticle = value;
                Filter.ItemId = value?.Id ?? "0";
                MarkFiltersDirty();
            }
        }

        // ─────────────────────────────────────────────────────────────
        // Lookup data
        // ─────────────────────────────────────────────────────────────
        public List<LookupItemInt> Makers { get; set; } = new List<LookupItemInt>();
        public List<LookupItemString> Categories { get; set; } = new List<LookupItemString>();
        public List<LookupItemInt> Groups { get; set; } = new List<LookupItemInt>();
        public List<LookupItemInt> Processes { get; set; } = new List<LookupItemInt>();
        public List<LookupItemString> Customers { get; set; } = new List<LookupItemString>();
        public List<LookupItemString> AllItemsList { get; set; } = new List<LookupItemString>();

        // ─────────────────────────────────────────────────────────────
        // Computed helpers
        // ─────────────────────────────────────────────────────────────
        public bool HasValidLotNo => SelectedItem != null && !string.IsNullOrWhiteSpace(SelectedItem.LotNo) && SelectedItem.LotNo != "0";

        public TableSortState SortState { get; } = new();

        public void OnSortChanged()
        {
            currentPage = 1;
            StateHasChanged();
        }

        public List<MakerRcvListItem> FilteredItems
        {
            get
            {
                IEnumerable<MakerRcvListItem> query = AllItems;

                if (!string.IsNullOrWhiteSpace(ClientSearchTerm))
                {
                    string term = ClientSearchTerm.Trim().ToLower();
                    query = query.Where(i =>
                        (i.VendID1 != null && i.VendID1.ToLower().Contains(term)) ||
                        (i.VenderName != null && i.VenderName.ToLower().Contains(term)) ||
                        (i.RecieptID != null && i.RecieptID.ToLower().Contains(term)) ||
                        (i.Description != null && i.Description.ToLower().Contains(term)) ||
                        (i.Hub_Name != null && i.Hub_Name.ToLower().Contains(term)) ||
                        (i.Supervisors != null && i.Supervisors.ToLower().Contains(term)) ||
                        (i.FullArticle != null && i.FullArticle.ToLower().Contains(term)) ||
                        (i.LotNo != null && i.LotNo.ToLower().Contains(term)) ||
                        (i.MasterPONo != null && i.MasterPONo.ToLower().Contains(term)) ||
                        (i.OrderNo != null && i.OrderNo.ToLower().Contains(term)) ||
                        (i.InternalRefNo != null && i.InternalRefNo.ToLower().Contains(term)) ||
                        (i.BillNo != null && i.BillNo.ToLower().Contains(term)) ||
                        (!string.IsNullOrEmpty(i.LotStatus) && i.LotStatus.ToLower().Contains(term))
                    );
                }

                return query.ApplySort(SortState).ToList();
            }
        }

        // ─────────────────────────────────────────────────────────────
        // Lifecycle
        // ─────────────────────────────────────────────────────────────
        protected override async Task OnInitializedAsync()
        {
            try
            {
                string closingProcVal = await DbHelper.getGeneralDataValueAsync("ReceivingList_ClosingProcessID");
                HasClosingProcessConfigured = int.TryParse(closingProcVal?.Trim(), out int cpId) && cpId > 0;
            }
            catch
            {
                HasClosingProcessConfigured = false;
            }

            await LoadLookupsAsync();
        }

        private async Task LoadLookupsAsync()
        {
            try
            {
                var makersTask = RcvListService.GetMakersAsync();
                var categoriesTask = RcvListService.GetItemCategoriesAsync();
                var groupsTask = RcvListService.GetItemGroupsAsync();
                var processesTask = RcvListService.GetProcessesAsync();
                var customersTask = RcvListService.GetCustomersAsync();
                var itemsTask = RcvListService.GetItemsAsync();

                await Task.WhenAll(makersTask, categoriesTask, groupsTask, processesTask, customersTask, itemsTask);

                Makers = await makersTask;
                Categories = await categoriesTask;
                Groups = await groupsTask;
                Processes = await processesTask;
                Customers = await customersTask;
                AllItemsList = await itemsTask;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error Loading Lookups",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public async Task LoadDataAsync()
        {
            long requestId = ++_loadVersion;
            HasPendingFilterChanges = false;
            IsLoading = true;
            StateHasChanged();

            try
            {
                var result = await RcvListService.GetListAsync(Filter);
                if (requestId != _loadVersion) return;

                AllItems = result.Items;
                LastReportSql = result.ReportSql;
                currentPage = 1;

                try
                {
                    var pendingIds = await ProductionDeletionDataAccess.GetActivePendingVRDEntryIdsAsync();
                    if (requestId != _loadVersion) return;
                    PendingDeletionVrdEntryIds = new HashSet<long>(pendingIds);
                }
                catch
                {
                    // Non-critical background failure
                }
            }
            catch (Exception ex)
            {
                if (requestId != _loadVersion) return;
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error Loading Receiving List",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                if (requestId == _loadVersion)
                {
                    IsLoading = false;
                    StateHasChanged();
                }
            }
        }

        public void MarkFiltersDirty()
        {
            HasPendingFilterChanges = true;
        }

        public void OnDateRangeChanged()
        {
            DateTime now = DateTime.Today;
            switch (Filter.DateRangeIndex)
            {
                case 0: Filter.DtFrom = now; Filter.DtTo = now; break;
                case 1: Filter.DtFrom = now.AddDays(-15); Filter.DtTo = now; break;
                case 2: Filter.DtFrom = now.AddDays(-30); Filter.DtTo = now; break;
                case 3: Filter.DtFrom = now.AddDays(-60); Filter.DtTo = now; break;
                case 4: Filter.DtFrom = now.AddDays(-90); Filter.DtTo = now; break;
            }
            MarkFiltersDirty();
        }

        public async Task OnFilterKeyDown(KeyboardEventArgs e)
        {
            if (e.Key == "Enter")
            {
                await LoadDataAsync();
            }
        }

        public void OnFilterChanged()
        {
            MarkFiltersDirty();
        }

        // ─────────────────────────────────────────────────────────────
        // Typeahead Search Methods
        // ─────────────────────────────────────────────────────────────
        public Task<IEnumerable<LookupItemInt>> SearchMakers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemInt>>(Makers);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemInt>>(Makers.Where(m => m.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<LookupItemString>> SearchCategories(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemString>>(Categories);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemString>>(Categories.Where(c => c.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<LookupItemInt>> SearchGroups(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemInt>>(Groups);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemInt>>(Groups.Where(g => g.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<LookupItemInt>> SearchProcesses(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemInt>>(Processes);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemInt>>(Processes.Where(p => p.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<LookupItemString>> SearchCustomers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemString>>(Customers);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemString>>(Customers.Where(c => c.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<LookupItemString>> SearchItems(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemString>>(AllItemsList);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemString>>(AllItemsList.Where(i => i.Name.ToLower().Contains(q)).ToList());
        }

        // ─────────────────────────────────────────────────────────────
        // Checkbox Handlers
        // ─────────────────────────────────────────────────────────────
        public void OnRepairLotsChanged()
        {
            if (Filter.RepairLots) Filter.RegularLotsOnly = false;
            MarkFiltersDirty();
        }

        public void OnRegularLotsOnlyChanged()
        {
            if (Filter.RegularLotsOnly) Filter.RepairLots = false;
            MarkFiltersDirty();
        }

        public void OnBilledChanged()
        {
            if (Filter.BilledOnly) Filter.NonBilledOnly = false;
            MarkFiltersDirty();
        }

        public void OnNonBilledChanged()
        {
            if (Filter.NonBilledOnly) Filter.BilledOnly = false;
            MarkFiltersDirty();
        }

        public async Task OnRefreshClicked()
        {
            await LoadDataAsync();
        }

        // ─────────────────────────────────────────────────────────────
        // Row interaction
        // ─────────────────────────────────────────────────────────────
        public void SelectRow(MakerRcvListItem item)
        {
            SelectedItem = item;
        }

        /// <summary>
        /// Returns CSS class for row coloring matching legacy VB6 color rules.
        /// </summary>
        public string GetRowClass(MakerRcvListItem item)
        {
            if (string.IsNullOrEmpty(item.CompItemCode))
                return "row-no-item";      // Red text (no item code = problem row)
            if (item.ReWorkLot)
                return "row-repair";       // Repair lot = light red tint
            if (!string.IsNullOrEmpty(item.ComplaintItemID))
                return "row-rejection";    // Complaint/rejection = yellow tint
            return string.Empty;
        }

        public async Task ShowOptionsMenu(MouseEventArgs e)
        {
            await BlazorContextMenuService.ShowMenu("optionsBarMenu", (int)e.ClientX, (int)e.ClientY + 15);
        }

        private void ResolveRowItem(ItemClickEventArgs? args)
        {
            if (args?.Data is MakerRcvListItem item)
                SelectedItem = item;
        }

        private async Task<string> GetCurrentUserName()
        {
            var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
            return authState.User.Identity?.Name ?? "Admin";
        }

        private async Task<bool> CheckIfLotLockedAsync(MakerRcvListItem? item)
        {
            if (item == null) return false;

            if (PendingDeletionVrdEntryIds.Contains(item.VRD_EntryID))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Action Blocked",
                    Detail = $"Lot #{item.LotNo} is locked because a deletion request is awaiting Director approval.",
                    Duration = 5000
                });
                return true;
            }

            bool isLocked = await ProductionDeletionDataAccess.IsLotLockedAsync(item.LotNo ?? "", item.VRD_EntryID);
            if (isLocked)
            {
                PendingDeletionVrdEntryIds.Add(item.VRD_EntryID);
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Action Blocked",
                    Detail = $"Lot #{item.LotNo} is locked because a deletion request is awaiting Director approval.",
                    Duration = 5000
                });
                return true;
            }

            return false;
        }

        public async Task DeleteReceiving(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null) return;

            // Check if already locked / pending deletion
            bool isAlreadyPending = await ProductionDeletionDataAccess.IsLotLockedAsync(SelectedItem.LotNo ?? "", SelectedItem.VRD_EntryID);
            if (isAlreadyPending)
            {
                PendingDeletionVrdEntryIds.Add(SelectedItem.VRD_EntryID);
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Request Pending",
                    Detail = $"A deletion request for Lot #{SelectedItem.LotNo} is already awaiting Director approval.",
                    Duration = 5000
                });
                return;
            }

            // Check for linked issuances
            int issCount = await RcvListService.CheckIssuanceExistsAsync(SelectedItem.VRD_EntryID);
            if (issCount > 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Cannot Delete",
                    Detail = $"Lot {SelectedItem.LotNo} has {issCount} linked issuance(s). Delete them first.",
                    Duration = 5000
                });
                return;
            }

            // Check if lot has been split (mirrors legacy mnuDeleteRcving_Click)
            int splitCount = await RcvListService.CheckLotSplitExistsAsync(SelectedItem.VRD_EntryID);
            if (splitCount > 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Cannot Delete",
                    Detail = $"Cannot delete Lot {SelectedItem.LotNo}: Lot has been split.",
                    Duration = 5000
                });
                return;
            }

            // Check if lot has already been billed (mirrors legacy mnuDeleteRcving_Click)
            int billingCount = await RcvListService.CheckBillingExistsAsync(SelectedItem.VRD_EntryID);
            if (billingCount > 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Cannot Delete",
                    Detail = $"Cannot delete Lot {SelectedItem.LotNo}: Lot has already been billed.",
                    Duration = 5000
                });
                return;
            }

            // Verify Password via Global Security Service for any user attempting deletion
            bool isAuthorized = await SecurityService.VerifyActionAsync("DeleteProdRcv");

            if (!isAuthorized)
            {
                NotificationService.Notify(Radzen.NotificationSeverity.Error, "Unauthorized", "Incorrect password or action cancelled.");
                return;
            }

            var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
            string userName = authState.User.Identity?.Name ?? "Admin";
            var user = authState.User;

            bool requiresApproval = await WorkflowTaskEngine.IsApprovalRequiredAsync("DeleteLotAuthorization", userName, user);

            if (requiresApproval)
            {
                // Non-exempt user -> Open reason modal
                DeletingItem = SelectedItem;
                DeleteRequestReason = string.Empty;
                ShowDeleteReasonModal = true;
                StateHasChanged();
                return;
            }

            string machineName = Environment.MachineName;

            bool success = await RcvListService.DeleteReceivingAsync(SelectedItem.VRD_EntryID, userName, machineName);
            if (success)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Deleted",
                    Detail = $"Lot {SelectedItem.LotNo} receiving deleted successfully.",
                    Duration = 4000
                });
                SelectedItem = null;
                await LoadDataAsync();
            }
        }

        public void CloseDeleteReasonModal()
        {
            ShowDeleteReasonModal = false;
            DeletingItem = null;
            DeleteRequestReason = string.Empty;
        }

        public async Task SubmitDeleteRequestAsync()
        {
            if (DeletingItem == null) return;

            if (string.IsNullOrWhiteSpace(DeleteRequestReason))
            {
                NotificationService.Notify(Radzen.NotificationSeverity.Warning, "Validation", "Please provide a reason for the deletion request.");
                return;
            }

            IsSubmittingDeleteRequest = true;
            StateHasChanged();

            try
            {
                var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                string userName = authState.User.Identity?.Name ?? "System";

                var request = new ProductionDeletionRequestModel
                {
                    RequestType = "LotReceiving",
                    EntityRefID = DeletingItem.VRD_EntryID,
                    LotNo = DeletingItem.LotNo ?? "",
                    OrderNo = DeletingItem.OrderNo,
                    ItemCode = DeletingItem.ItemCode,
                    ItemName = DeletingItem.ItemName,
                    ProcessID = DeletingItem.ProcessID,
                    ProcessName = DeletingItem.Description,
                    MakerID = DeletingItem.VendID,
                    MakerName = DeletingItem.VenderName,
                    Qty = DeletingItem.RcvdQty,
                    RequestedBy = userName,
                    RequestedDT = DateTime.Now,
                    Reason = DeleteRequestReason.Trim(),
                    MachineName = Environment.MachineName,
                    Status = "Pending"
                };

                int requestId = await WorkflowTaskEngine.RequestLotReceivingDeletionAsync(request);

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Request Submitted",
                    Detail = $"Deletion request for Lot #{DeletingItem.LotNo} has been submitted to Director for approval (Request #{requestId}).",
                    Duration = 5000
                });

                ShowDeleteReasonModal = false;
                DeletingItem = null;
                DeleteRequestReason = string.Empty;
                await LoadDataAsync();
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Submission Failed",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsSubmittingDeleteRequest = false;
                StateHasChanged();
            }
        }

        public async Task CloseLot(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null || !HasValidLotNo) return;
            if (await CheckIfLotLockedAsync(SelectedItem)) return;

            bool isAuthorized = await SecurityService.VerifyActionAsync("Close_Lot");
            if (!isAuthorized)
            {
                return;
            }

            string userName = await GetCurrentUserName();
            string machineName = Environment.MachineName;

            bool success = await RcvListService.CloseLotAsync(SelectedItem.LotNo, userName, machineName);
            if (success)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Lot Closed",
                    Detail = $"Lot {SelectedItem.LotNo} has been closed.",
                    Duration = 4000
                });
                await LoadDataAsync();
            }
            else
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Already Closed",
                    Detail = $"Lot {SelectedItem.LotNo} was already closed.",
                    Duration = 3000
                });
            }
        }

        public async Task OpenManualPTCPanel(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null || !HasValidLotNo) return;
            if (await CheckIfLotLockedAsync(SelectedItem)) return;

            ManualPTCLotNo = SelectedItem.LotNo;
            ManualPTCValue = string.Empty;
            ShowManualPTCPanel = true;
        }

        public async Task SaveManualPTCNo()
        {
            if (string.IsNullOrWhiteSpace(ManualPTCLotNo)) return;

            bool success = await RcvListService.UpdateManualPTCNoAsync(ManualPTCLotNo, ManualPTCValue);
            if (success)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Manual PTC Updated",
                    Detail = $"Lot {ManualPTCLotNo}: PTC No set to '{ManualPTCValue}'.",
                    Duration = 3000
                });
                ShowManualPTCPanel = false;
            }
        }

        public void PlaceholderAction(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            NotificationService.Notify(new Radzen.NotificationMessage
            {
                Severity = Radzen.NotificationSeverity.Info,
                Summary = "Coming Soon",
                Detail = "This feature will be available in a future update.",
                Duration = 3000
            });
        }

        // ─────────────────────────────────────────────────────────────
        // SPLIT / TRANSFER LOT MODAL STATE & HANDLERS
        // ─────────────────────────────────────────────────────────────
        public bool ShowSplitTransferModal { get; set; } = false;
        public int SplitMode { get; set; } = 0; // 0=Change Order No, 1=Split Lot, 2=Transfer to S/F Stock
        public bool IsProcessingSplit { get; set; } = false;

        public ChangeOrderNoRequest ChangeOrderModel { get; set; } = new ChangeOrderNoRequest();
        public SplitLotRequest SplitLotModel { get; set; } = new SplitLotRequest();
        public TransferSFStockRequest TransferSFModel { get; set; } = new TransferSFStockRequest();

        // Modal lookup caches
        public List<LookupItemString> SplitCustomers { get; set; } = new List<LookupItemString>();
        public List<OrderLookupItem> SplitOrders { get; set; } = new List<OrderLookupItem>();
        public List<LookupItemString> SplitArticles { get; set; } = new List<LookupItemString>();
        public List<StoreLookupItem> StoresList { get; set; } = new List<StoreLookupItem>();
        public List<ShelfLookupItem> ShelvesList { get; set; } = new List<ShelfLookupItem>();

        private LookupItemString? _selectedSplitCustomer;
        public LookupItemString? SelectedSplitCustomer
        {
            get => _selectedSplitCustomer;
            set
            {
                _selectedSplitCustomer = value;
                _selectedSplitOrder = null;
                _selectedSplitArticle = null;
                SplitOrders.Clear();
                SplitArticles.Clear();
                if (value != null)
                {
                    _ = LoadSplitOrdersAsync(value.Id);
                }
            }
        }

        private OrderLookupItem? _selectedSplitOrder;
        public OrderLookupItem? SelectedSplitOrder
        {
            get => _selectedSplitOrder;
            set
            {
                _selectedSplitOrder = value;
                _selectedSplitArticle = null;
                SplitArticles.Clear();
                if (value != null)
                {
                    ChangeOrderModel.ToOrderNo = value.OrderNo;
                    SplitLotModel.SplitOrderNo = value.OrderNo;
                    _ = LoadSplitArticlesAsync(value.OrderNo);
                }
            }
        }

        private LookupItemString? _selectedSplitArticle;
        public LookupItemString? SelectedSplitArticle
        {
            get => _selectedSplitArticle;
            set
            {
                _selectedSplitArticle = value;
                if (value != null)
                {
                    ChangeOrderModel.ToItemCode = value.Id;
                    SplitLotModel.SplitItemCode = value.Id;
                }
            }
        }

        private StoreLookupItem? _selectedStore;
        public StoreLookupItem? SelectedStore
        {
            get => _selectedStore;
            set
            {
                _selectedStore = value;
                _selectedShelf = null;
                ShelvesList.Clear();
                if (value != null)
                {
                    _ = LoadShelvesAsync(value.EntryID);
                }
            }
        }

        private ShelfLookupItem? _selectedShelf;
        public ShelfLookupItem? SelectedShelf
        {
            get => _selectedShelf;
            set
            {
                _selectedShelf = value;
                if (value != null)
                {
                    TransferSFModel.ShelfRefID = value.EntryID;
                    TransferSFModel.LocationText = value.DisplayName;
                    if (SelectedItem != null)
                    {
                        _ = LoadShelfRemarksAsync(SelectedItem.ItemCode, SelectedItem.ProcessID, value.EntryID);
                    }
                }
            }
        }

        public async Task OpenSplitTransferModal(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null) return;
            if (await CheckIfLotLockedAsync(SelectedItem)) return;

            SplitMode = 0;
            _selectedSplitCustomer = null;
            _selectedSplitOrder = null;
            _selectedSplitArticle = null;
            _selectedStore = null;
            _selectedShelf = null;
            SplitOrders.Clear();
            SplitArticles.Clear();
            ShelvesList.Clear();

            ChangeOrderModel = new ChangeOrderNoRequest
            {
                EntryID = SelectedItem.VRD_EntryID,
                LotNo = SelectedItem.LotNo,
                FromOrderNo = SelectedItem.OrderNo,
                ToOrderNo = string.Empty,
                ToItemCode = string.Empty,
                OriginalQty = SelectedItem.RcvdQty,
                TransferToStockOrder = false
            };

            SplitLotModel = new SplitLotRequest
            {
                EntryID = SelectedItem.VRD_EntryID,
                VR_EntryID = SelectedItem.EntryID,
                OriginalLotNo = SelectedItem.LotNo,
                FromOrderNo = SelectedItem.OrderNo,
                SplitOrderNo = string.Empty,
                SplitItemCode = string.Empty,
                OriginalQty = SelectedItem.RcvdQty,
                SplitQty = 0,
                Remarks = string.Empty
            };

            decimal netQty = SelectedItem.RcvdQty - SelectedItem.Wastage - SelectedItem.ReWorkQty;
            TransferSFModel = new TransferSFStockRequest
            {
                EntryID = SelectedItem.VRD_EntryID,
                LotNo = SelectedItem.LotNo,
                FromOrderNo = SelectedItem.OrderNo,
                ItemCode = SelectedItem.ItemCode,
                ProcessID = SelectedItem.ProcessID,
                OriginalQty = SelectedItem.RcvdQty,
                TransferQty = netQty > 0 ? netQty : 0,
                ShelfRefID = 0,
                LocationText = string.Empty,
                Remarks = string.Empty
            };

            ShowSplitTransferModal = true;
            await LoadSplitLookupsAsync();
        }

        public void CloseSplitTransferModal()
        {
            ShowSplitTransferModal = false;
        }

        public async Task OnSplitModeChanged(int mode)
        {
            SplitMode = mode;
            if (mode == 2 && !StoresList.Any())
            {
                StoresList = await RcvListService.GetStoresAsync();
            }
        }

        private async Task LoadSplitLookupsAsync()
        {
            try
            {
                SplitCustomers = await RcvListService.GetDistinctCustomerCodesAsync();
                StoresList = await RcvListService.GetStoresAsync();
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Lookup Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        private async Task LoadSplitOrdersAsync(string custCode)
        {
            try
            {
                string? itemCode = SplitMode == 1 && SelectedItem != null ? SelectedItem.ItemCode : null;
                SplitOrders = await RcvListService.GetOrdersForCustomerAsync(custCode, itemCode);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Orders Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        private async Task LoadSplitArticlesAsync(string orderNo)
        {
            try
            {
                SplitArticles = await RcvListService.GetArticlesForOrderAsync(orderNo);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Articles Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        private async Task LoadShelvesAsync(int storeRefId)
        {
            try
            {
                ShelvesList = await RcvListService.GetShelvesByStoreAsync(storeRefId);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Shelves Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        private async Task LoadShelfRemarksAsync(string itemCode, int processId, int shelfRefId)
        {
            try
            {
                string remarks = await RcvListService.GetShelfRemarksAsync(itemCode, processId, shelfRefId);
                if (!string.IsNullOrEmpty(remarks))
                {
                    TransferSFModel.Remarks = remarks;
                }
            }
            catch { /* optional */ }
        }

        // Modal Search methods for Typeaheads
        public Task<IEnumerable<LookupItemString>> SearchSplitCustomers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemString>>(SplitCustomers);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemString>>(SplitCustomers.Where(c => c.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<OrderLookupItem>> SearchSplitOrders(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<OrderLookupItem>>(SplitOrders);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<OrderLookupItem>>(SplitOrders.Where(o => o.DisplayName.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<LookupItemString>> SearchSplitArticles(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LookupItemString>>(SplitArticles);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<LookupItemString>>(SplitArticles.Where(a => a.Name.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<StoreLookupItem>> SearchStores(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<StoreLookupItem>>(StoresList);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<StoreLookupItem>>(StoresList.Where(s => s.StoreName.ToLower().Contains(q)).ToList());
        }

        public Task<IEnumerable<ShelfLookupItem>> SearchShelves(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<ShelfLookupItem>>(ShelvesList);
            string q = searchText.Trim().ToLower();
            return Task.FromResult<IEnumerable<ShelfLookupItem>>(ShelvesList.Where(s => s.DisplayName.ToLower().Contains(q)).ToList());
        }

        // ─────────────────────────────────────────────────────────────
        // EXECUTE SPLIT / TRANSFER OPERATION
        // ─────────────────────────────────────────────────────────────
        public async Task ExecuteSplitTransfer()
        {
            if (SelectedItem == null) return;
            IsProcessingSplit = true;

            try
            {
                if (SplitMode == 0) // Change Order No
                {
                    if (!ChangeOrderModel.TransferToStockOrder)
                    {
                        if (string.IsNullOrWhiteSpace(ChangeOrderModel.ToOrderNo))
                        {
                            NotificationService.Notify(new Radzen.NotificationMessage
                            {
                                Severity = Radzen.NotificationSeverity.Warning,
                                Summary = "Validation",
                                Detail = "Please select an Order No.",
                                Duration = 3000
                            });
                            return;
                        }
                        if (string.IsNullOrWhiteSpace(ChangeOrderModel.ToItemCode))
                        {
                            NotificationService.Notify(new Radzen.NotificationMessage
                            {
                                Severity = Radzen.NotificationSeverity.Warning,
                                Summary = "Validation",
                                Detail = "Please select an Item / Article.",
                                Duration = 3000
                            });
                            return;
                        }
                        if (SelectedItem.OrderNo == ChangeOrderModel.ToOrderNo && SelectedItem.ItemCode == ChangeOrderModel.ToItemCode)
                        {
                            NotificationService.Notify(new Radzen.NotificationMessage
                            {
                                Severity = Radzen.NotificationSeverity.Warning,
                                Summary = "Validation",
                                Detail = "Same Order No. and Item Code selected.",
                                Duration = 3000
                            });
                            return;
                        }
                    }
                    else
                    {
                        ChangeOrderModel.ToItemCode = SelectedItem.ItemCode;
                    }

                    bool isAuthorized = await SecurityService.VerifyActionAsync("Split_PTC");
                    if (!isAuthorized) return;

                    bool success = await RcvListService.ChangeOrderNoAsync(ChangeOrderModel);
                    if (success)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Success,
                            Summary = "Order Changed",
                            Detail = $"Lot {SelectedItem.LotNo} order updated successfully.",
                            Duration = 4000
                        });
                        ShowSplitTransferModal = false;
                        await LoadDataAsync();
                    }
                }
                else if (SplitMode == 1) // Split Lot
                {
                    if (SelectedItem.IssQty > 0)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Error,
                            Summary = "Cannot Split",
                            Detail = "Can't split this lot, it has already been issued.",
                            Duration = 4000
                        });
                        return;
                    }
                    if (string.IsNullOrWhiteSpace(SplitLotModel.SplitOrderNo))
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Warning,
                            Summary = "Validation",
                            Detail = "Please select target Order No.",
                            Duration = 3000
                        });
                        return;
                    }
                    if (string.IsNullOrWhiteSpace(SplitLotModel.SplitItemCode))
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Warning,
                            Summary = "Validation",
                            Detail = "Please select target Article.",
                            Duration = 3000
                        });
                        return;
                    }
                    if (SplitLotModel.SplitQty <= 0 || SplitLotModel.SplitQty > SelectedItem.RcvdQty)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Warning,
                            Summary = "Validation",
                            Detail = $"Split Qty must be between 1 and {SelectedItem.RcvdQty}.",
                            Duration = 4000
                        });
                        return;
                    }

                    bool isAuthorized = await SecurityService.VerifyActionAsync("Split_PTC");
                    if (!isAuthorized) return;

                    string newLotNo = await RcvListService.SplitLotAsync(SplitLotModel);
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Lot Split Successfully",
                        Detail = $"New Lot No. {newLotNo} generated. Please print PTC cards for both lots.",
                        Duration = 6000
                    });

                    ShowSplitTransferModal = false;
                    await LoadDataAsync();
                }
                else if (SplitMode == 2) // Transfer to S/F Stock
                {
                    if (SelectedItem.IssQty > 0)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Error,
                            Summary = "Cannot Transfer",
                            Detail = "Can't transfer this entry, it has already been issued.",
                            Duration = 4000
                        });
                        return;
                    }
                    decimal availableQty = SelectedItem.RcvdQty - SelectedItem.Wastage - SelectedItem.ReWorkQty;
                    if (TransferSFModel.TransferQty <= 0 || TransferSFModel.TransferQty > availableQty)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Warning,
                            Summary = "Validation",
                            Detail = $"Transfer Qty must be between 1 and {availableQty}.",
                            Duration = 4000
                        });
                        return;
                    }
                    if (TransferSFModel.ShelfRefID <= 0)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Warning,
                            Summary = "Validation",
                            Detail = "Please select Store and Shelf location.",
                            Duration = 3000
                        });
                        return;
                    }

                    TransferSFModel.UserName = await GetCurrentUserName();
                    TransferSFModel.MachineName = Environment.MachineName;

                    bool success = await RcvListService.TransferToSFStockAsync(TransferSFModel);
                    if (success)
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Success,
                            Summary = "Transferred to S/F Stock",
                            Detail = $"Transferred {TransferSFModel.TransferQty:N0} pcs to S/F Stock ({TransferSFModel.LocationText}).",
                            Duration = 5000
                        });
                        ShowSplitTransferModal = false;
                        await LoadDataAsync();
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Operation Failed",
                    Detail = ex.Message,
                    Duration = 6000
                });
            }
            finally
            {
                IsProcessingSplit = false;
            }
        }

        // ─────────────────────────────────────────────────────────────
        // INSPECTION DATA MODAL STATE & HANDLERS
        // ─────────────────────────────────────────────────────────────
        public bool ShowInspectionModal { get; set; } = false;
        public bool IsSavingInspection { get; set; } = false;
        public InspectionDataDto? InspectionDto { get; set; } = null;
        public string NewTemperValue { get; set; } = string.Empty;

        public async Task OpenInspectionModal(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null) return;
            if (await CheckIfLotLockedAsync(SelectedItem)) return;

            try
            {
                InspectionDto = await RcvListService.GetInspectionDataAsync(SelectedItem.VRD_EntryID);
                NewTemperValue = string.Empty;
                ShowInspectionModal = true;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error Loading Inspection",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public void CloseInspectionModal()
        {
            ShowInspectionModal = false;
        }

        public async Task OnInspectionProcessChanged()
        {
            if (InspectionDto == null) return;
            try
            {
                InspectionDto.Parameters = await RcvListService.GetProcessInspectionParametersAsync(InspectionDto.ProcessID);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Process Parameters Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public void AddTemperValue()
        {
            if (InspectionDto == null || string.IsNullOrWhiteSpace(NewTemperValue)) return;
            InspectionDto.TemperValues.Add(NewTemperValue.Trim());
            NewTemperValue = string.Empty;
        }

        public void OnTemperValueKeyDown(KeyboardEventArgs e)
        {
            if (e.Key == "Enter")
            {
                AddTemperValue();
            }
        }

        public void RemoveTemperValue(int index)
        {
            if (InspectionDto == null || index < 0 || index >= InspectionDto.TemperValues.Count) return;
            InspectionDto.TemperValues.RemoveAt(index);
        }

        public async Task SaveInspectionData()
        {
            if (InspectionDto == null || SelectedItem == null) return;
            IsSavingInspection = true;

            try
            {
                string userName = await GetCurrentUserName();
                string machineName = Environment.MachineName;

                var req = new SaveInspectionRequest
                {
                    VRD_RefID = SelectedItem.VRD_EntryID,
                    DT = InspectionDto.InspectionDT,
                    LotStatus = InspectionDto.LotStatus,
                    Disposation = InspectionDto.Disposation,
                    Comments = InspectionDto.Comments,
                    UserName = userName,
                    MachineName = machineName,
                    Parameters = InspectionDto.Parameters,
                    TemperValues = InspectionDto.TemperValues
                };

                bool success = await RcvListService.SaveInspectionDataAsync(req);
                if (success)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Inspection Saved",
                        Detail = $"Inspection data for Lot {InspectionDto.LotNo} saved successfully.",
                        Duration = 4000
                    });
                    ShowInspectionModal = false;
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Save Failed",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsSavingInspection = false;
            }
        }

        public async Task PrintInspectionQCReport()
        {
            if (SelectedItem == null) return;

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "VRDInspection.rpt",
                SelectionFormula = $"{{ProcessInspection.VRD_RefID}} = {SelectedItem.VRD_EntryID}"
            });
        }

        // ─────────────────────────────────────────────────────────────
        // Row-Specific Reports
        // ─────────────────────────────────────────────────────────────

        public async Task PrintSlip(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Warning",
                    Detail = "Please select a receiving record first.",
                    Duration = 4000
                });
                return;
            }

            long issuanceId = SelectedItem.Issuance_RefID ?? SelectedItem.IssuanceRefID ?? 0;
            if (issuanceId <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Print Slip",
                    Detail = "This receiving record is not linked to an Issuance Slip.",
                    Duration = 4000
                });
                return;
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "IssSlipWithRcving.rpt",
                SelectionFormula = $"{{VendIssued.EntryID}} = {issuanceId}"
            });
        }

        public async Task PrintSlipMini(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Warning",
                    Detail = "Please select a receiving record first.",
                    Duration = 4000
                });
                return;
            }

            long issuanceId = SelectedItem.Issuance_RefID ?? SelectedItem.IssuanceRefID ?? 0;
            if (issuanceId <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Print Slip (Mini)",
                    Detail = "This receiving record is not linked to an Issuance Slip.",
                    Duration = 4000
                });
                return;
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "IssSlipWithRcving_Mini.rpt",
                SelectionFormula = $"{{VendIssued.EntryID}} = {issuanceId}",
                FormulaValues = new Dictionary<string, object>
                {
                    { "SubFilter", $"{{VendRcvdDetail.EntryID}} = {SelectedItem.VRD_EntryID}" }
                }
            });
        }

        public async Task PrintPTC(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            await ReportNavigationService.PrintPtcAsync(SelectedItem?.LotNo, PtcReportVariant.Standard);
        }

        public async Task PrintPTCMini(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            await ReportNavigationService.PrintPtcAsync(SelectedItem?.LotNo, PtcReportVariant.Mini);
        }

        public async Task PrintPTCWithCost(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            await ReportNavigationService.PrintPtcAsync(SelectedItem?.LotNo, PtcReportVariant.WithPrice);
        }

        public async Task PrintRepairSlip(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Print Repair Slip",
                    Detail = "Please select a receiving record first.",
                    Duration = 4000
                });
                return;
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "RepairSlip.rpt",
                SelectionFormula = $"{{VendRcvdDetail.EntryID}} = {SelectedItem!.VRD_EntryID}"
            });
        }

        public async Task PrintQCReport(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            NotificationService.Notify(new Radzen.NotificationMessage
            {
                Severity = Radzen.NotificationSeverity.Info,
                Summary = "QC Report",
                Detail = $"Print QC Report for Lot {SelectedItem?.LotNo} — Coming Soon.",
                Duration = 3000
            });
        }

        public async Task PrintProcessInspectionReport(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Selection Required",
                    Detail = "Please select a receiving record first.",
                    Duration = 4000
                });
                return;
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "Customer_Item_Process_Inspection_Report.rpt",
                SelectionFormula = $"{{VRD_PIP_Details.VRD_RefID}} = {SelectedItem.VRD_EntryID}"
            });
        }

        public async Task PrintAnalysisCertificate(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Selection Required",
                    Detail = "Please select a receiving record first.",
                    Duration = 4000
                });
                return;
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "Customer_Item_Process_Inspection_Report_AC.rpt",
                SelectionFormula = $"{{VRD_PIP_Details.VRD_RefID}} = {SelectedItem.VRD_EntryID}"
            });
        }

        public async Task PrintReworkRejectionReport(ItemClickEventArgs args)
        {
            string filtersStr = BuildFiltersString();
            string dateRangeStr = $"{Filter.DtFrom:dd-MMM-yyyy} to {Filter.DtTo:dd-MMM-yyyy}";

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "RepairRejectionProcessWiseSummary.rpt",
                SelectionFormula = string.Empty,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintRejectionReportDetailChargeTo(ItemClickEventArgs args)
        {
            string dateRangeStr = $"{Filter.DtFrom:dd-MMM-yyyy} to {Filter.DtTo:dd-MMM-yyyy}";

            var conditions = new List<string>
            {
                $"{{VMakerRepair.OnlyDT}} in Date({Filter.DtFrom.Year}, {Filter.DtFrom.Month}, {Filter.DtFrom.Day}) to Date({Filter.DtTo.Year}, {Filter.DtTo.Month}, {Filter.DtTo.Day})"
            };

            var selectedMakerIds = Filter.MakerIds?.Where(id => id > 0).Distinct().ToList();
            if (selectedMakerIds != null && selectedMakerIds.Any())
            {
                conditions.Add(selectedMakerIds.Count == 1
                    ? $"{{VMakerRepair.VendID_ChargeTo}} = {selectedMakerIds[0]}"
                    : $"{{VMakerRepair.VendID_ChargeTo}} in [{string.Join(",", selectedMakerIds)}]");
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "Rejection_ChargedTo_Lotwise.rpt",
                SelectionFormula = string.Join(" and ", conditions),
                FormulaValues = new Dictionary<string, object>
                {
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintReWorkRejectionChart(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null) return;

            string filtersStr = BuildFiltersString();
            string dateRangeStr = $"{Filter.DtFrom:dd-MMM-yyyy} to {Filter.DtTo:dd-MMM-yyyy}";

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "RepairRejectionGraphs.rpt",
                SelectionFormula = string.Empty,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        // ─────────────────────────────────────────────────────────────
        // Global / List Reports (Options Bar)
        // ─────────────────────────────────────────────────────────────

        private string BuildFiltersString()
        {
            var parts = new List<string>();

            if (Filter.MakerIds != null && Filter.MakerIds.Any())
            {
                var makerNames = Makers.Where(m => Filter.MakerIds.Contains(m.Id)).Select(m => m.Name);
                parts.Add($"Maker: {(makerNames.Any() ? string.Join(",", makerNames) : string.Join(",", Filter.MakerIds))}");
            }
            if (Filter.ProcessIds != null && Filter.ProcessIds.Any())
            {
                var procNames = Processes.Where(p => Filter.ProcessIds.Contains(p.Id)).Select(p => p.Name);
                parts.Add($"Process: {(procNames.Any() ? string.Join(",", procNames) : string.Join(",", Filter.ProcessIds))}");
            }
            if (Filter.ItemCatIds != null && Filter.ItemCatIds.Any())
            {
                var catNames = Categories.Where(c => Filter.ItemCatIds.Contains(c.Id)).Select(c => c.Name);
                parts.Add($"Category: {(catNames.Any() ? string.Join(",", catNames) : string.Join(",", Filter.ItemCatIds))}");
            }
            if (SelectedArticle != null)
                parts.Add($"Article: {SelectedArticle.Name}");
            if (Filter.CustomerCodes != null && Filter.CustomerCodes.Any())
                parts.Add($"Customer: {string.Join(",", Filter.CustomerCodes)}");
            if (!string.IsNullOrWhiteSpace(Filter.LotNo))
                parts.Add($"Lot No.: {Filter.LotNo}");
            if (!string.IsNullOrWhiteSpace(Filter.OrderNo))
                parts.Add($"Order No.: {Filter.OrderNo}");
            if (!string.IsNullOrWhiteSpace(Filter.MasterPONo))
                parts.Add($"Master PO: {Filter.MasterPONo}");
            if (!string.IsNullOrWhiteSpace(Filter.InActiveDays))
                parts.Add($"In-Active Days: {Filter.InActiveDays}");
            if (Filter.ShowMasterPOOnly) parts.Add("Master POs Only");
            if (Filter.ShowLastOnly) parts.Add("Last Process Done");
            if (Filter.RepairLots) parts.Add("Repair Lots");
            if (Filter.RejectionLots) parts.Add("Rejection Lots");
            if (Filter.PendingFinalTransferOnly) parts.Add("Pending (Dispatch/Trf)");
            if (Filter.BilledOnly) parts.Add("Billed Entries");
            if (Filter.NonBilledOnly) parts.Add("Non-Billed Entries");

            return string.Join(" | ", parts);
        }

        private string BuildSelectionFormula(out string dateRangeStr)
        {
            var conditions = new List<string>();
            DateTime dtFrom = Filter.DtFrom;
            DateTime dtTo = Filter.DtTo;

            DateTime now = DateTime.Today;
            switch (Filter.DateRangeIndex)
            {
                case 0: dtFrom = now; dtTo = now; break;
                case 1: dtFrom = now.AddDays(-15); dtTo = now; break;
                case 2: dtFrom = now.AddDays(-30); dtTo = now; break;
                case 3: dtFrom = now.AddDays(-60); dtTo = now; break;
                case 4: dtFrom = now.AddDays(-90); dtTo = now; break;
                case 5:
                    dtFrom = Filter.DtFrom;
                    dtTo = Filter.DtTo;
                    break;
            }

            // In legacy logic, if LotNo or OrderNo is specified, date filter is bypassed
            if (string.IsNullOrWhiteSpace(Filter.LotNo) && string.IsNullOrWhiteSpace(Filter.OrderNo))
            {
                conditions.Add($"{{VVendReceivingList.DT}} in Date({dtFrom.Year}, {dtFrom.Month}, {dtFrom.Day}) to Date({dtTo.Year}, {dtTo.Month}, {dtTo.Day})");
            }

            dateRangeStr = $"{dtFrom:dd-MMM-yyyy} to {dtTo:dd-MMM-yyyy}";

            // 1. Maker Filter (VenderName)
            if (Filter.MakerIds != null && Filter.MakerIds.Any())
            {
                var makerNames = Makers
                    .Where(m => Filter.MakerIds.Contains(m.Id))
                    .Select(m => m.Name.Contains("}") ? m.Name.Substring(m.Name.IndexOf('}') + 1).Trim() : m.Name.Trim())
                    .Select(n => $"'{n.Replace("'", "''")}'");

                if (makerNames.Any())
                {
                    conditions.Add($"{{VVendReceivingList.VenderName}} in [{string.Join(",", makerNames)}]");
                }
            }

            // 2. Item / Article Filter (ItemCode)
            if (!string.IsNullOrWhiteSpace(Filter.ItemId) && Filter.ItemId != "0")
            {
                conditions.Add($"{{VVendReceivingList.ItemCode}} = '{Filter.ItemId.Trim().Replace("'", "''")}'");
            }

            // 3. Process Filter (Description)
            if (Filter.ProcessIds != null && Filter.ProcessIds.Any())
            {
                var procNames = Processes
                    .Where(p => Filter.ProcessIds.Contains(p.Id))
                    .Select(p => $"'{p.Name.Replace("'", "''")}'");

                if (procNames.Any())
                {
                    conditions.Add($"{{VVendReceivingList.Description}} in [{string.Join(",", procNames)}]");
                }
            }

            // 4. Lot No Filter (LotNo)
            if (!string.IsNullOrWhiteSpace(Filter.LotNo))
            {
                conditions.Add($"{{VVendReceivingList.LotNo}} = '{Filter.LotNo.Trim().Replace("'", "''")}'");
            }

            // 5. Customer Filter (CustCode)
            if (Filter.CustomerCodes != null && Filter.CustomerCodes.Any())
            {
                var custs = Filter.CustomerCodes.Select(c => $"'{c.Replace("'", "''")}'");
                conditions.Add($"{{VVendReceivingList.CustCode}} in [{string.Join(",", custs)}]");
            }


            // 6. Category Filter (CatID)
            if (Filter.ItemCatIds != null && Filter.ItemCatIds.Any())
            {
                var cats = Filter.ItemCatIds.Select(c => $"'{c.Replace("'", "''")}'");
                conditions.Add($"{{VVendReceivingList.CatID}} in [{string.Join(",", cats)}]");
            }

            // 7. Repair / Rejection
            if (Filter.RepairLots && Filter.RejectionLots)
            {
                conditions.Add("({VVendReceivingList.ReWorkQty} > 0 or {VVendReceivingList.Wastage} > 0)");
            }
            else if (Filter.RepairLots)
            {
                conditions.Add("({VVendReceivingList.ReWorkQty} > 0 or {VVendReceivingList.ReWorkLot} = true)");
            }
            else if (Filter.RejectionLots)
            {
                conditions.Add("{VVendReceivingList.Wastage} > 0");
            }

            // 8. Pending (Dispatch / Trf)
            if (Filter.PendingFinalTransferOnly)
            {
                conditions.Add("(isnull({VVendReceivingList.NextProcessID}) or {VVendReceivingList.NextProcessID} = 0) and {VVendReceivingList.IsLotClosed} = false and (({VVendReceivingList.RcvdQty} - (if isnull({VVendReceivingList.Wastage}) then 0 else {VVendReceivingList.Wastage}) - (if isnull({VVendReceivingList.LostQty}) then 0 else {VVendReceivingList.LostQty})) > ({VVendReceivingList.DispatchQty} + {VVendReceivingList.StoreTransferQty}))");
            }

            // 9. Item Group
            if (Filter.ItemGroupIds != null && Filter.ItemGroupIds.Any())
            {
                conditions.Add($"{{VVendReceivingList.GroupID}} in [{string.Join(",", Filter.ItemGroupIds)}]");
            }

            // 10. Order No
            if (!string.IsNullOrWhiteSpace(Filter.OrderNo))
            {
                conditions.Add($"{{VVendReceivingList.OrderNo}} = '{Filter.OrderNo.Trim().Replace("'", "''")}'");
            }

            // 11. Master PO No / Show Master PO Only
            if (!string.IsNullOrWhiteSpace(Filter.MasterPONo))
            {
                conditions.Add($"{{VVendReceivingList.MasterPONo}} = '{Filter.MasterPONo.Trim().Replace("'", "''")}'");
            }
            if (Filter.ShowMasterPOOnly)
            {
                conditions.Add("not IsNull({VVendReceivingList.MasterPONo}) and {VVendReceivingList.MasterPONo} <> ''");
            }

            // 12. Regular Lots Only
            if (Filter.RegularLotsOnly)
            {
                conditions.Add("(IsNull({VVendReceivingList.ReWorkLot}) or {VVendReceivingList.ReWorkLot} = false)");
            }

            // 13. In-Active Days
            if (int.TryParse(Filter.InActiveDays, out int inActiveDays) && inActiveDays > 0)
            {
                DateTime inActiveDate = now.AddDays(-inActiveDays);
                conditions.Add($"({{VVendReceivingList.LotNo}} <> '0' and {{VVendReceivingList.OnlyDT}} <= Date({inActiveDate.Year}, {inActiveDate.Month}, {inActiveDate.Day}) and {{VVendReceivingList.IssQty}} = 0)");
            }

            // 14. Billed / Non-Billed
            if (Filter.BilledOnly)
            {
                conditions.Add("(not IsNull({VVendReceivingList.MPB_D_EntryID}) and {VVendReceivingList.MPB_D_EntryID} > 0)");
            }
            else if (Filter.NonBilledOnly)
            {
                conditions.Add("(IsNull({VVendReceivingList.MPB_D_EntryID}) or {VVendReceivingList.MPB_D_EntryID} = 0)");
            }

            return conditions.Any() ? string.Join(" and ", conditions) : string.Empty;
        }

        public async Task PrintList(ItemClickEventArgs args)
        {
            string filtersStr = BuildFiltersString();
            string selectionFormula = BuildSelectionFormula(out string dateRangeStr);

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "ReceivingList.rpt",
                SelectionFormula = selectionFormula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintProcessList(ItemClickEventArgs args)
        {
            string filtersStr = BuildFiltersString();
            string selectionFormula = BuildSelectionFormula(out string dateRangeStr);

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "ReceivingList_Process.rpt",
                SelectionFormula = selectionFormula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintListSummary(ItemClickEventArgs args)
        {
            string filtersStr = BuildFiltersString();
            string selectionFormula = BuildSelectionFormula(out string dateRangeStr);

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "ReceivingListSummary.rpt",
                SelectionFormula = selectionFormula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        private async Task PrintMilestoneReportAsync(string reportName, string extraCondition)
        {
            string filtersStr = BuildFiltersString();
            string baseFormula = BuildSelectionFormula(out string dateRangeStr);
            string selectionFormula = string.IsNullOrWhiteSpace(baseFormula)
                ? extraCondition
                : $"({baseFormula}) and ({extraCondition})";

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = reportName,
                SelectionFormula = selectionFormula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public Task PrintMilestoneOpenLots(ItemClickEventArgs args)
            => PrintMilestoneReportAsync(
                "ReceivingList_Milestore_OpenLots.rpt",
                "{VVendReceivingList.LotNo} <> '0' and {VVendReceivingList.IsClosingProcessReceived} = false");

        public Task PrintMilestoneBilledNotClosed(ItemClickEventArgs args)
            => PrintMilestoneReportAsync(
                "ReceivingList_Milestore_Billed_NotClosed.rpt",
                "{VVendReceivingList.LotNo} <> '0' and (not IsNull({VVendReceivingList.MPB_D_EntryID}) and {VVendReceivingList.MPB_D_EntryID} > 0) and {VVendReceivingList.IsClosingProcessReceived} = false");

        public Task PrintMilestoneBilledClosed(ItemClickEventArgs args)
            => PrintMilestoneReportAsync(
                "ReceivingList_Milestore_Billed_Closed.rpt",
                "{VVendReceivingList.LotNo} <> '0' and (not IsNull({VVendReceivingList.MPB_D_EntryID}) and {VVendReceivingList.MPB_D_EntryID} > 0) and {VVendReceivingList.IsClosingProcessReceived} = true");

        public Task PrintNonBilledMature(ItemClickEventArgs args)
            => PrintMilestoneReportAsync(
                "ReceivingList_NonBilled_Mature.rpt",
                "{VVendReceivingList.LotNo} <> '0' and (IsNull({VVendReceivingList.MPB_D_EntryID}) or {VVendReceivingList.MPB_D_EntryID} = 0) and {VVendReceivingList.IsMaturityProcessReceived} = true");

        public async Task PrintDeletedLots(ItemClickEventArgs args)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "DeletedLots_Receiving.rpt",
                SelectionFormula = string.Empty
            });
        }

        public async Task PrintListSelection(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null && !SelectedVrdEntryIds.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Selection Required",
                    Detail = "Please select or check receiving record(s) to print.",
                    Duration = 4000
                });
                return;
            }

            string filtersStr = BuildFiltersString();
            string dateRangeStr = $"{Filter.DtFrom:dd-MMM-yyyy} to {Filter.DtTo:dd-MMM-yyyy}";

            string selectionFormula;
            if (SelectedVrdEntryIds.Any())
            {
                selectionFormula = $"{{VVendReceivingList.VRD_EntryID}} in [{string.Join(",", SelectedVrdEntryIds)}]";
            }
            else
            {
                selectionFormula = $"{{VVendReceivingList.VRD_EntryID}} = {SelectedItem!.VRD_EntryID}";
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "ReceivingList_Selection.rpt",
                SelectionFormula = selectionFormula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintProcesswiseIssueReceive(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            int processId = SelectedItem != null && SelectedItem.ProcessID > 0
                ? SelectedItem.ProcessID
                : (Filter.ProcessIds?.FirstOrDefault() ?? 0);

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "Processwise_Issue_Receive_Summary.rpt",
                Parameters = new Dictionary<string, object>
                {
                    { "@DTFrom", Filter.DtFrom },
                    { "@DTTo", Filter.DtTo },
                    { "@ProcessID", processId.ToString() }
                }
            });
        }

        public async Task PrintBillingPlan(ItemClickEventArgs args)
        {
            string filtersStr = BuildFiltersString();
            string selectionFormula = BuildSelectionFormula(out string dateRangeStr);

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "ReceivingList_Days.rpt",
                SelectionFormula = selectionFormula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filtersStr}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintDelayedLots(ItemClickEventArgs args)
        {
            string dateRangeStr = $"{Filter.DtFrom:dd-MMM-yyyy} to {Filter.DtTo:dd-MMM-yyyy}";

            var conditions = new List<string>
            {
                "{@Days_To_Process} > {VVendRcvdDetail.No_Of_Days}",
                $"{{VVendRcvdDetail.DT}} in Date({Filter.DtFrom.Year}, {Filter.DtFrom.Month}, {Filter.DtFrom.Day}) to Date({Filter.DtTo.Year}, {Filter.DtTo.Month}, {Filter.DtTo.Day})"
            };

            if (Filter.MakerIds != null && Filter.MakerIds.Any())
            {
                conditions.Add($"{{VVendRcvdDetail.VendID}} in [{string.Join(",", Filter.MakerIds)}]");
            }
            else if (SelectedItem?.VendID > 0)
            {
                conditions.Add($"{{VVendRcvdDetail.VendID}} = {SelectedItem.VendID}");
            }

            if (Filter.ProcessIds != null && Filter.ProcessIds.Any())
            {
                conditions.Add($"{{VVendRcvdDetail.ProcessID}} in [{string.Join(",", Filter.ProcessIds)}]");
            }
            else if (SelectedItem?.ProcessID > 0)
            {
                conditions.Add($"{{VVendRcvdDetail.ProcessID}} = {SelectedItem.ProcessID}");
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "Lots_Delayed.rpt",
                SelectionFormula = string.Join(" and ", conditions),
                FormulaValues = new Dictionary<string, object>
                {
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        public async Task PrintRejectionGatePass(ItemClickEventArgs? args = null)
        {
            if (args != null)
            {
                ResolveRowItem(args);
            }

            List<long> headerIds;

            if (SelectedVrdEntryIds.Any())
            {
                headerIds = AllItems
                    .Where(i => SelectedVrdEntryIds.Contains(i.VRD_EntryID))
                    .Select(i => i.EntryID)
                    .Where(id => id > 0)
                    .Distinct()
                    .ToList();
            }
            else if (SelectedItem != null && SelectedItem.EntryID > 0)
            {
                headerIds = new List<long> { SelectedItem.EntryID };
            }
            else
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Selection Required",
                    Detail = "Please select or check receiving record(s) to print Rejection Gate-Pass.",
                    Duration = 4000
                });
                return;
            }

            if (!headerIds.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Selection Required",
                    Detail = "No valid receiving records found in current selection.",
                    Duration = 4000
                });
                return;
            }

            long wastageCount = await RcvListService.GetRejectionGatePassWastageCountAsync(headerIds);
            if (wastageCount <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Rejection Gate-Pass",
                    Detail = "No rejection / wastage details found for the selected receiving record(s).",
                    Duration = 5000
                });
                return;
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "RepairIssGP.rpt",
                SelectionFormula = $"{{VendReceived.EntryID}} IN [{string.Join(",", headerIds)}]"
            });
        }

        public async Task MarkMoveToStore(ItemClickEventArgs args)
        {
            ResolveRowItem(args);
            if (SelectedItem == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Selection Required",
                    Detail = "Please select a receiving record first.",
                    Duration = 4000
                });
                return;
            }

            if (await CheckIfLotLockedAsync(SelectedItem)) return;

            string userName = await GetCurrentUserName();
            string machineName = Environment.MachineName;

            var result = await RcvListService.MarkMoveToStoreAsync(SelectedItem.VRD_EntryID, userName, machineName);
            if (result.Success)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Move to Store",
                    Detail = result.Message,
                    Duration = 4000
                });
                await LoadDataAsync();
            }
            else
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Move to Store",
                    Detail = result.Message,
                    Duration = 5000
                });
            }
        }
    }
}

