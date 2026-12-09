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
    public partial class PartsProductionDashboard : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }
        protected string ActiveTab { get; set; } = "processwise";

        protected List<string> Customers { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> ProcessesLookup { get; set; } = new();
        protected List<PartsMachineLookup> MachinesLookup { get; set; } = new();
        protected List<PartsEmployeeLookup> EmployeesLookup { get; set; } = new();
        protected List<PartsRmLookup> RmLookup { get; set; } = new();
        protected List<PartsRmLookup> PartRmLookup { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> SkipProcessesLookup { get; set; } = new();
        protected List<PartsProcesswiseRow> ProcessRows { get; set; } = new();
        protected List<PartsProductionWorkOrderPartRow> ReadyWoParts { get; set; } = new();

        protected string? SelectedCustomer { get; set; }
        protected string? OrderNoFilter { get; set; }
        protected int SelectedProcessId { get; set; }
        protected bool OnlyActive { get; set; } = true;
        protected DateTime? FromDate { get; set; }
        protected DateTime? ToDate { get; set; }

        protected List<PartsProcesswiseRow> FilteredProcessRows => ProcessRows;

        // Start Batch Modal
        protected bool ShowStartModal { get; set; }
        protected PartsProductionWorkOrderPartRow? StartTargetRow { get; set; }
        protected int StartBatchQty { get; set; } = 1;
        protected DateTime StartBatchDate { get; set; } = DateTime.Today;
        protected PartsMachineLookup? SelectedMachine { get; set; }
        protected PartsEmployeeLookup? SelectedEmployee { get; set; }
        protected PartsRmLookup? SelectedRm { get; set; }
        protected int StartRmQty { get; set; }

        // Skip Process Modal
        protected bool ShowSkipModal { get; set; }
        protected PartsProcesswiseRow? SkipTargetRow { get; set; }
        protected int SkipNewProcessId { get; set; }

        // Progress Modal
        protected bool ShowProgressModal { get; set; }
        protected PartsProcesswiseRow? ProgressTargetRow { get; set; }
        protected int EditQty { get; set; }
        protected int EditRejection { get; set; }
        protected int EditRework { get; set; }
        protected DateTime EditDate { get; set; } = DateTime.Today;

        // Move to SF Modal
        protected bool ShowMoveSfModal { get; set; }
        protected PartsProcesswiseRow? MoveSfTargetRow { get; set; }
        protected int MoveSfQty { get; set; }
        protected string? MoveSfRemarks { get; set; }

        private string _currentUser = "System";

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";

            Customers = await PartsService.GetCustomersLookupAsync();
            ProcessesLookup = await PartsService.GetPartsProcessesLookupAsync();
            MachinesLookup = await PartsService.GetMachinesLookupAsync();
            EmployeesLookup = await PartsService.GetEmployeesLookupAsync();
            RmLookup = await PartsService.GetPartsRmLookupAsync();
            await LoadBothTabsAsync();
        }

        private async Task LoadBothTabsAsync()
        {
            IsLoading = true;
            try
            {
                ProcessRows = await PartsService.GetProcesswiseProductionAsync(
                    SelectedCustomer, OrderNoFilter, SelectedProcessId > 0 ? SelectedProcessId : null, OnlyActive, FromDate, ToDate);
                ReadyWoParts = await PartsService.GetWorkOrderPartsReadyForProductionAsync(SelectedCustomer, OrderNoFilter);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load production data: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected async Task LoadCurrentTabAsync()
        {
            await LoadBothTabsAsync();
        }

        protected async Task SwitchTabAsync(string tab)
        {
            ActiveTab = tab;
            await LoadCurrentTabAsync();
        }

        protected async Task ClearFiltersAsync()
        {
            SelectedCustomer = null;
            OrderNoFilter = null;
            SelectedProcessId = 0;
            OnlyActive = true;
            FromDate = null;
            ToDate = null;
            await LoadBothTabsAsync();
        }

        protected void ToggleSelectAllProcessRows(ChangeEventArgs e)
        {
            bool check = e.Value is bool b && b;
            foreach (var r in FilteredProcessRows)
                r.IsSelected = check && !r.Forward;
        }

        protected async Task AcceptSelectedProcessRowsAsync()
        {
            var ids = FilteredProcessRows.Where(x => x.IsSelected && !x.Accepted && !x.Forward).Select(x => x.EntryID).ToList();
            if (ids.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check at least one pending batch to accept.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.AcceptSelectedProcesswiseRowsAsync(ids, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Accepted", msg);
                    await LoadBothTabsAsync();
                }
                else NotificationService.ShowWarning("Notice", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Bulk accept failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task RejectSelectedProcessRowsAsync()
        {
            var ids = FilteredProcessRows.Where(x => x.IsSelected && !x.Accepted && !x.Forward).Select(x => x.EntryID).ToList();
            if (ids.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check at least one unaccepted batch to reject.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.RejectSelectedProcesswiseRowsAsync(ids);
                if (ok)
                {
                    NotificationService.ShowSuccess("Rejected", msg);
                    await LoadBothTabsAsync();
                }
                else NotificationService.ShowWarning("Notice", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Reject failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task RejectRowAsync(PartsProcesswiseRow row)
        {
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.RejectSelectedProcesswiseRowsAsync(new List<int> { row.EntryID });
                if (ok)
                {
                    NotificationService.ShowSuccess("Rejected", msg);
                    await LoadBothTabsAsync();
                }
                else NotificationService.ShowWarning("Notice", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Reject failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task ForwardSelectedProcessRowsAsync()
        {
            var selected = FilteredProcessRows.Where(x => x.IsSelected && x.Accepted && !x.Forward && !x.DTEntry.HasValue).ToList();
            if (selected.Count == 0)
            {
                NotificationService.ShowWarning("Select Rows", "Please check at least one accepted in-progress batch to submit to QC.");
                return;
            }
            IsSaving = true;
            try
            {
                int okCount = 0;
                foreach (var r in selected)
                {
                    var (ok, msg) = await PartsService.ForwardProcesswiseRowAsync(r.EntryID, _currentUser, Environment.MachineName);
                    if (!ok)
                    {
                        NotificationService.ShowWarning("Submit Stopped", $"Batch #{r.EntryID}: {msg}");
                        break;
                    }
                    okCount++;
                }
                if (okCount > 0)
                {
                    NotificationService.ShowSuccess("Submitted to QC", $"Submitted {okCount} batch(es) to Parts QC.");
                    await LoadBothTabsAsync();
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Bulk submit to QC failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected Task<IEnumerable<string>> SearchCustomersAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<string>>(Customers);
            return Task.FromResult(Customers.Where(c => c.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsMachineLookup>> SearchMachinesAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsMachineLookup>>(MachinesLookup);
            return Task.FromResult(MachinesLookup.Where(m => m.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsEmployeeLookup>> SearchEmployeesAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsEmployeeLookup>>(EmployeesLookup);
            return Task.FromResult(EmployeesLookup.Where(e =>
                e.EmpID.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                e.Name.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                e.FName.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                e.Designation.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsRmLookup>> SearchRmAsync(string text)
        {
            var source = PartRmLookup.Count > 0 ? PartRmLookup : RmLookup;
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsRmLookup>>(source);
            return Task.FromResult(source.Where(r => r.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected void OnStartBatchQtyChanged(ChangeEventArgs e)
        {
            if (int.TryParse(e.Value?.ToString(), out int q) && q > 0)
            {
                StartBatchQty = q;
                if (SelectedRm != null && SelectedRm.CompQty > 0)
                    StartRmQty = (int)Math.Ceiling(SelectedRm.CompQty * StartBatchQty);
            }
        }

        protected void OnSelectedRmChanged(PartsRmLookup? rm)
        {
            SelectedRm = rm;
            if (rm != null && rm.CompQty > 0 && StartBatchQty > 0)
                StartRmQty = (int)Math.Ceiling(rm.CompQty * StartBatchQty);
        }

        protected async Task OpenStartBatchModalAsync(PartsProductionWorkOrderPartRow row)
        {
            StartTargetRow = row;
            StartBatchQty = row.RemainingToStart > 0 ? row.RemainingToStart : Math.Max(1, row.Production_Qty - row.TotalDone);
            StartBatchDate = DateTime.Today;
            SelectedMachine = null;
            SelectedEmployee = null;
            PartRmLookup = await PartsService.GetPartRmComponentsAsync(row.ItemID_Part);
            SelectedRm = PartRmLookup.FirstOrDefault();
            StartRmQty = SelectedRm != null && SelectedRm.CompQty > 0
                ? (int)Math.Ceiling(SelectedRm.CompQty * StartBatchQty)
                : 0;
            ShowStartModal = true;
        }

        protected async Task ConfirmStartBatchAsync()
        {
            if (StartTargetRow == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.StartPartProductionBatchDetailedAsync(
                    StartTargetRow.EntryID, StartBatchQty, StartBatchDate,
                    SelectedMachine?.EntryID, SelectedEmployee?.EmpID, SelectedRm?.RMID, StartRmQty,
                    _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Production Started", msg);
                    ShowStartModal = false;
                    ActiveTab = "processwise";
                    await LoadBothTabsAsync();
                }
                else
                {
                    NotificationService.ShowWarning("Validation", msg);
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to start batch: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task AcceptRowAsync(PartsProcesswiseRow row)
        {
            var (ok, msg) = await PartsService.AcceptProcesswiseRowAsync(row.EntryID, _currentUser, Environment.MachineName);
            if (ok)
            {
                NotificationService.ShowSuccess("Accepted", msg);
                await LoadBothTabsAsync();
            }
            else NotificationService.ShowWarning("Notice", msg);
        }

        protected void OpenProgressModal(PartsProcesswiseRow row)
        {
            ProgressTargetRow = row;
            EditQty = row.Qty;
            EditRejection = row.Rejection;
            EditRework = row.ReWork;
            EditDate = row.DT ?? DateTime.Today;
            ShowProgressModal = true;
        }

        protected async Task SaveProgressAsync()
        {
            if (ProgressTargetRow == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.UpdateProcesswiseProgressAsync(
                    ProgressTargetRow.EntryID, EditQty, EditRejection, EditRework, EditDate, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Updated", msg);
                    ShowProgressModal = false;
                    await LoadBothTabsAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to update progress: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task ForwardRowAsync(PartsProcesswiseRow row)
        {
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.ForwardProcesswiseRowAsync(row.EntryID, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Forwarded", msg);
                    await LoadBothTabsAsync();
                }
                else NotificationService.ShowWarning("Notice", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Forward failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected void OpenMoveToSfModal(PartsProcesswiseRow row)
        {
            MoveSfTargetRow = row;
            MoveSfQty = Math.Max(1, row.NetGoodQty - row.Move_To_SF);
            MoveSfRemarks = null;
            ShowMoveSfModal = true;
        }

        protected async Task ConfirmMoveToSfAsync()
        {
            if (MoveSfTargetRow == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.MoveProcesswiseToSemiFinishAsync(
                    MoveSfTargetRow.EntryID, MoveSfQty, MoveSfRemarks, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Moved to Semi-Finish", msg);
                    ShowMoveSfModal = false;
                    await LoadBothTabsAsync();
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

        // Context Menu Handlers
        protected async Task OnContextAcceptAsync(ItemClickEventArgs e)
        {
            var checkedIds = FilteredProcessRows.Where(x => x.IsSelected && !x.Accepted && !x.Forward).Select(x => x.EntryID).ToList();
            if (checkedIds.Count > 0)
            {
                await AcceptSelectedProcessRowsAsync();
            }
            else if (e.Data is PartsProcesswiseRow row && !row.Forward && !row.Accepted)
            {
                await AcceptRowAsync(row);
            }
        }

        protected async Task OnContextRejectAsync(ItemClickEventArgs e)
        {
            var checkedIds = FilteredProcessRows.Where(x => x.IsSelected && !x.Accepted && !x.Forward).Select(x => x.EntryID).ToList();
            if (checkedIds.Count > 0)
            {
                await RejectSelectedProcessRowsAsync();
            }
            else if (e.Data is PartsProcesswiseRow row && !row.Forward && !row.Accepted)
            {
                await RejectRowAsync(row);
            }
        }

        protected void OnContextEditProgress(ItemClickEventArgs e)
        {
            if (e.Data is PartsProcesswiseRow row && !row.Forward && row.Accepted && !row.DTEntry.HasValue)
                OpenProgressModal(row);
        }

        protected async Task OnContextForwardAsync(ItemClickEventArgs e)
        {
            if (e.Data is PartsProcesswiseRow row && !row.Forward && row.Accepted && !row.DTEntry.HasValue)
                await ForwardRowAsync(row);
        }

        protected void OnContextMoveToSf(ItemClickEventArgs e)
        {
            if (e.Data is PartsProcesswiseRow row && !row.Forward && row.Accepted && !row.DTEntry.HasValue)
                OpenMoveToSfModal(row);
        }

        protected async Task OpenSkipProcessModalAsync(PartsProcesswiseRow row)
        {
            SkipTargetRow = row;
            SkipProcessesLookup = await PartsService.GetPartSubsequentProcessesLookupAsync(row.ItemID_Part, row.ProcessID);
            if (SkipProcessesLookup.Count == 0)
            {
                SkipProcessesLookup = ProcessesLookup.Where(x => x.ProcessID != row.ProcessID).ToList();
            }
            SkipNewProcessId = row.NextProcessID ?? 0;
            ShowSkipModal = true;
        }

        protected async Task OnContextSkipProcessAsync(ItemClickEventArgs e)
        {
            if (e.Data is PartsProcesswiseRow row && !row.Forward && row.Accepted && !row.DTEntry.HasValue)
                await OpenSkipProcessModalAsync(row);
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
                    await LoadBothTabsAsync();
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
    }
}
