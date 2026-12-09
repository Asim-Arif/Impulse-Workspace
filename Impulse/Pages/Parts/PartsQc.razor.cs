using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using BlazorContextMenu;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;

namespace Impulse.Pages.Parts
{
    public partial class PartsQc : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }

        // Lookups matching frmParts_Production_QC.frm
        protected List<string> Customers { get; set; } = new();
        protected List<string> OrdersLookup { get; set; } = new();
        protected List<PartsLookupItem> PartsLookup { get; set; } = new();
        protected List<PartsLookupItem> MainItemsLookup { get; set; } = new();
        protected List<PartsLookupItem> DepartmentsLookup { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> ProcessesLookup { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> SkipProcessesLookup { get; set; } = new();

        protected List<PartsProcesswiseRow> QcRows { get; set; } = new();

        // Filters matching frmParts_Production_QC.frm
        protected DateTime FromDate { get; set; } = DateTime.Today.AddDays(-30);
        protected DateTime ToDate { get; set; } = DateTime.Today;
        protected string? SelectedCustomer { get; set; }
        protected string? SelectedOrderNo { get; set; }
        protected PartsLookupItem? SelectedPart { get; set; }
        protected PartsLookupItem? SelectedMainItem { get; set; }
        protected PartsLookupItem? SelectedDepartment { get; set; }
        protected int SelectedProcessId { get; set; }

        // Edit QC Modal
        protected bool ShowQcModal { get; set; }
        protected PartsProcesswiseRow? SelectedRow { get; set; }
        protected int QcRejection { get; set; }
        protected int QcRework { get; set; }
        protected DateTime QcDate { get; set; } = DateTime.Today;

        // Skip Process Modal
        protected bool ShowSkipModal { get; set; }
        protected PartsProcesswiseRow? SkipTargetRow { get; set; }
        protected int SkipNewProcessId { get; set; }

        // Bulk Move to Semi-Finish Modal
        protected bool ShowMoveSfModal { get; set; }
        protected List<QcMoveSfLine> MoveSfLines { get; set; } = new();

        private string _currentUser = "System";

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";

            Customers = await PartsService.GetCustomersLookupAsync();
            OrdersLookup = await PartsService.GetAllOrdersLookupAsync();
            PartsLookup = await PartsService.GetPartsCatalogLookupAsync();
            MainItemsLookup = await PartsService.GetMainItemsCatalogLookupAsync();
            DepartmentsLookup = await PartsService.GetDepartmentsLookupAsync();
            ProcessesLookup = await PartsService.GetPartsProcessesLookupAsync();

            await LoadDataAsync();
        }

        protected async Task LoadDataAsync()
        {
            IsLoading = true;
            try
            {
                QcRows = await PartsService.GetPartsQcDashboardAsync(
                    FromDate, ToDate,
                    SelectedCustomer, SelectedOrderNo,
                    SelectedPart?.Code, SelectedMainItem?.Code,
                    SelectedDepartment?.Code, SelectedProcessId > 0 ? SelectedProcessId : null);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load QC Dashboard: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected async Task OnCustomerChangedAsync(string? cust)
        {
            SelectedCustomer = cust;
            SelectedOrderNo = null;
            OrdersLookup = string.IsNullOrWhiteSpace(cust)
                ? await PartsService.GetAllOrdersLookupAsync()
                : await PartsService.GetOrdersByCustomerAsync(cust);
        }

        protected async Task ClearFiltersAsync()
        {
            FromDate = DateTime.Today.AddDays(-30);
            ToDate = DateTime.Today;
            SelectedCustomer = null;
            SelectedOrderNo = null;
            OrdersLookup = await PartsService.GetAllOrdersLookupAsync();
            SelectedPart = null;
            SelectedMainItem = null;
            SelectedDepartment = null;
            SelectedProcessId = 0;
            await LoadDataAsync();
        }

        protected Task<IEnumerable<string>> SearchCustomersAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? Customers : Customers.Where(c => c.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected Task<IEnumerable<string>> SearchOrdersAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? OrdersLookup : OrdersLookup.Where(o => o.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected Task<IEnumerable<PartsLookupItem>> SearchPartsAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? PartsLookup : PartsLookup.Where(p => p.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected Task<IEnumerable<PartsLookupItem>> SearchMainItemsAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? MainItemsLookup : MainItemsLookup.Where(m => m.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected Task<IEnumerable<PartsLookupItem>> SearchDepartmentsAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? DepartmentsLookup : DepartmentsLookup.Where(d => d.Name.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected void ToggleSelectAll(ChangeEventArgs e)
        {
            bool check = e.Value is bool b && b;
            foreach (var r in QcRows)
            {
                r.IsSelected = check && !r.Forward;
            }
        }

        protected async Task AcceptSelectedAsync()
        {
            var ids = QcRows.Where(x => x.IsSelected && !x.Accepted_QC && !x.Forward).Select(x => x.EntryID).ToList();
            if (ids.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check at least one unaccepted (red) batch to accept into QC.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.AcceptSelectedQcRowsAsync(ids, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Accepted", msg);
                    await LoadDataAsync();
                }
                else NotificationService.ShowWarning("Notice", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Accept failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task RejectSelectedAsync()
        {
            var ids = QcRows.Where(x => x.IsSelected && !x.Forward).Select(x => x.EntryID).ToList();
            if (ids.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check at least one unforwarded batch to reject back to Production.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.RejectSelectedQcRowsAsync(ids);
                if (ok)
                {
                    NotificationService.ShowSuccess("Rejected", msg);
                    await LoadDataAsync();
                }
                else NotificationService.ShowWarning("Notice", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Reject failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task OnContextAcceptAsync(ItemClickEventArgs e)
        {
            var checkedIds = QcRows.Where(x => x.IsSelected && !x.Accepted_QC && !x.Forward).Select(x => x.EntryID).ToList();
            if (checkedIds.Count > 0)
            {
                await AcceptSelectedAsync();
                return;
            }
            if (e.Data is not PartsProcesswiseRow row) return;
            if (row.Accepted_QC)
            {
                NotificationService.ShowWarning("Notice", "Batch is already accepted into QC.");
                return;
            }
            var (ok, msg) = await PartsService.AcceptPartsQcRowAsync(row.EntryID, _currentUser, Environment.MachineName);
            if (ok)
            {
                NotificationService.ShowSuccess("Accepted", msg);
                await LoadDataAsync();
            }
            else NotificationService.ShowWarning("Notice", msg);
        }

        protected async Task OnContextRejectAsync(ItemClickEventArgs e)
        {
            var checkedIds = QcRows.Where(x => x.IsSelected && !x.Forward).Select(x => x.EntryID).ToList();
            if (checkedIds.Count > 0)
            {
                await RejectSelectedAsync();
                return;
            }
            if (e.Data is not PartsProcesswiseRow row) return;
            if (row.Forward)
            {
                NotificationService.ShowWarning("Cannot Reject", "Already forwarded batches cannot be rejected.");
                return;
            }
            var (ok, msg) = await PartsService.RejectSelectedQcRowsAsync(new List<int> { row.EntryID });
            if (ok)
            {
                NotificationService.ShowSuccess("Rejected", msg);
                await LoadDataAsync();
            }
            else NotificationService.ShowWarning("Notice", msg);
        }

        protected void OnContextInspect(ItemClickEventArgs e)
        {
            if (e.Data is not PartsProcesswiseRow row) return;
            if (!row.Accepted_QC)
            {
                NotificationService.ShowWarning("Accept Required", "You need to Accept this batch into QC first.");
                return;
            }
            if (row.Forward)
            {
                NotificationService.ShowWarning("Already Forwarded", "This batch has already been forwarded.");
                return;
            }

            SelectedRow = row;
            QcRejection = row.Rejection_QC;
            QcRework = row.ReWork_QC;
            QcDate = row.DT_QC ?? DateTime.Today;
            ShowQcModal = true;
        }

        protected async Task ConfirmQcAsync()
        {
            if (SelectedRow == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.ApprovePartsQcAsync(
                    SelectedRow.EntryID, QcRejection, QcRework, QcDate, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("QC Updated", msg);
                    ShowQcModal = false;
                    await LoadDataAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "QC save failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task OnContextSkipProcessAsync(ItemClickEventArgs e)
        {
            if (e.Data is not PartsProcesswiseRow row) return;
            if (row.Forward)
            {
                NotificationService.ShowWarning("Already Forwarded", "Cannot skip process on a forwarded batch.");
                return;
            }
            SkipTargetRow = row;
            SkipProcessesLookup = await PartsService.GetPartSubsequentProcessesLookupAsync(row.ItemID_Part, row.ProcessID);
            if (SkipProcessesLookup.Count == 0)
            {
                SkipProcessesLookup = ProcessesLookup.Where(x => x.ProcessID != row.ProcessID).ToList();
            }
            SkipNewProcessId = row.NextProcessID ?? 0;
            ShowSkipModal = true;
        }

        protected async Task ConfirmSkipProcessAsync()
        {
            if (SkipTargetRow == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SkipProcesswiseStepAsync(
                    SkipTargetRow.EntryID, SkipNewProcessId, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Process Skipped", msg);
                    ShowSkipModal = false;
                    await LoadDataAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Skip process failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected void OnContextMoveToSf(ItemClickEventArgs e) => OpenBulkMoveToSfModal();

        protected void OpenBulkMoveToSfModal()
        {
            var checkedRows = QcRows.Where(x => x.IsSelected).ToList();
            if (checkedRows.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check the entries you want to move to Semi-Finish Stock.");
                return;
            }

            MoveSfLines = checkedRows.Select(r => new QcMoveSfLine
            {
                EntryID = r.EntryID,
                PartDisplay = $"{r.ItemID_Part}-{r.ItemName_Part}",
                ProcessName = r.ProcessName,
                AvailableQty = r.QcInputQty,
                MoveQty = r.QcInputQty
            }).ToList();
            ShowMoveSfModal = true;
        }

        protected async Task ConfirmBulkMoveToSfAsync()
        {
            var items = MoveSfLines
                .Where(x => x.MoveQty > 0)
                .Select(x => (x.EntryID, x.MoveQty))
                .ToList();
            if (items.Count == 0)
            {
                NotificationService.ShowWarning("Validation", "Enter a move quantity greater than zero for at least one batch.");
                return;
            }

            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.MoveMultipleProcesswiseToSemiFinishAsync(
                    items, "Moved from QC Dashboard", _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Moved to Semi-Finish", msg);
                    ShowMoveSfModal = false;
                    await LoadDataAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Move to Semi-Finish failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task ForwardSelectedAsync()
        {
            var selectedIds = QcRows.Where(x => x.IsSelected).Select(x => x.EntryID).ToList();
            if (selectedIds.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check one or more accepted rows to forward.");
                return;
            }

            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.ForwardSelectedQcRowsAsync(selectedIds, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Forwarded", msg);
                    await LoadDataAsync();
                }
                else NotificationService.ShowWarning("Cannot Forward", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Forward Selected failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        public class QcMoveSfLine
        {
            public int EntryID { get; set; }
            public string PartDisplay { get; set; } = string.Empty;
            public string ProcessName { get; set; } = string.Empty;
            public int AvailableQty { get; set; }
            public int MoveQty { get; set; }
        }
    }
}
