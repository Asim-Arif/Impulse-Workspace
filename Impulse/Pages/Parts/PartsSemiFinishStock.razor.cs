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
    public partial class PartsSemiFinishStock : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }
        protected string ActiveTab { get; set; } = "pending";
        protected string SearchText { get; set; } = string.Empty;

        protected List<PartsSemiFinishPendingRow> PendingMoves { get; set; } = new();
        protected List<PartsSemiFinishStockRow> StockSummary { get; set; } = new();
        protected List<PartsSemiFinishShelfStockRow> ShelfwiseStock { get; set; } = new();
        protected List<PartsSfOpeningRow> OpeningStockRows { get; set; } = new();
        protected List<PartsShelfLookup> ShelfsLookup { get; set; } = new();
        protected List<PartsLookupItem> PartsLookup { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> ProcessesLookup { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> OpeningProcessesLookup { get; set; } = new();
        protected List<PartsLookupItem> OpeningMainItemsLookup { get; set; } = new();

        protected bool ShowPlaceModal { get; set; }
        protected PartsSemiFinishPendingRow? PlaceTarget { get; set; }
        protected PartsShelfLookup? SelectedShelf { get; set; }
        protected int PlaceQty { get; set; }
        protected DateTime PlaceDate { get; set; } = DateTime.Today;

        // Opening Stock Modal
        protected bool ShowOpeningModal { get; set; }
        protected PartsLookupItem? OpeningPart { get; set; }
        protected PartsLookupItem? OpeningMainItem { get; set; }
        protected int OpeningProcessId { get; set; }
        protected PartsShelfLookup? OpeningShelf { get; set; }
        protected int OpeningQty { get; set; } = 1;
        protected DateTime OpeningDate { get; set; } = DateTime.Today;
        protected string? OpeningRemarks { get; set; }

        // Edit Opening Qty Modal
        protected bool ShowEditOpeningModal { get; set; }
        protected PartsSfOpeningRow? EditOpeningTarget { get; set; }
        protected int EditOpeningQty { get; set; } = 1;

        private string _currentUser = "System";

        protected IEnumerable<PartsSemiFinishPendingRow> FilteredPending => string.IsNullOrWhiteSpace(SearchText)
            ? PendingMoves
            : PendingMoves.Where(p =>
                p.ItemID_Part.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                p.ItemName_Part.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                p.OrderNo.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                p.CustCode.Contains(SearchText, StringComparison.OrdinalIgnoreCase));

        protected IEnumerable<PartsSemiFinishStockRow> FilteredSummary => string.IsNullOrWhiteSpace(SearchText)
            ? StockSummary
            : StockSummary.Where(s =>
                s.ItemID_Part.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                s.PartName.Contains(SearchText, StringComparison.OrdinalIgnoreCase));

        protected IEnumerable<PartsSemiFinishShelfStockRow> FilteredShelfwise => string.IsNullOrWhiteSpace(SearchText)
            ? ShelfwiseStock
            : ShelfwiseStock.Where(s =>
                s.ItemID_Part.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                s.PartName.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                s.StoreName.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                s.RackNo.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                s.ShelfNo.Contains(SearchText, StringComparison.OrdinalIgnoreCase));

        protected IEnumerable<PartsSfOpeningRow> FilteredOpening => string.IsNullOrWhiteSpace(SearchText)
            ? OpeningStockRows
            : OpeningStockRows.Where(o =>
                o.ItemID_Part.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                o.PartName.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                o.ItemID_Main.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                o.StoreName.Contains(SearchText, StringComparison.OrdinalIgnoreCase));

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";

            ShelfsLookup = await PartsService.GetStoreShelfsLookupAsync();
            PartsLookup = await PartsService.GetPartsCatalogLookupAsync();
            ProcessesLookup = await PartsService.GetPartsProcessesLookupAsync();
            await LoadAllAsync();
        }

        protected async Task LoadAllAsync()
        {
            IsLoading = true;
            try
            {
                PendingMoves = await PartsService.GetPendingSemiFinishMovesAsync();
                StockSummary = await PartsService.GetSemiFinishStockSummaryAsync();
                ShelfwiseStock = await PartsService.GetSemiFinishStockShelfwiseAsync();
                OpeningStockRows = await PartsService.GetSemiFinishOpeningStockListAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load semi-finish stock: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected Task<IEnumerable<PartsShelfLookup>> SearchShelfsAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsShelfLookup>>(ShelfsLookup);
            return Task.FromResult(ShelfsLookup.Where(s => s.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsLookupItem>> SearchPartsAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsLookupItem>>(PartsLookup);
            return Task.FromResult(PartsLookup.Where(p => p.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsLookupItem>> SearchOpeningMainItemsAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsLookupItem>>(OpeningMainItemsLookup);
            return Task.FromResult(OpeningMainItemsLookup.Where(m => m.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected async Task OnOpeningPartChangedAsync(PartsLookupItem? part)
        {
            OpeningPart = part;
            OpeningMainItem = null;
            if (part == null)
            {
                OpeningProcessesLookup = ProcessesLookup;
                OpeningMainItemsLookup = new();
                OpeningProcessId = ProcessesLookup.FirstOrDefault().ProcessID;
                return;
            }
            var partProcs = await PartsService.GetPartProcessesLookupAsync(part.Code);
            OpeningProcessesLookup = partProcs.Count > 0 ? partProcs : ProcessesLookup;
            OpeningProcessId = OpeningProcessesLookup.FirstOrDefault().ProcessID;
            OpeningMainItemsLookup = await PartsService.GetMainItemsForPartLookupAsync(part.Code);
            OpeningMainItem = OpeningMainItemsLookup.FirstOrDefault();
        }

        protected void OpenSfOpeningModal()
        {
            OpeningPart = null;
            OpeningMainItem = null;
            OpeningMainItemsLookup = new();
            OpeningProcessesLookup = ProcessesLookup;
            OpeningProcessId = ProcessesLookup.FirstOrDefault().ProcessID;
            OpeningShelf = ShelfsLookup.FirstOrDefault();
            OpeningQty = 1;
            OpeningDate = DateTime.Today;
            OpeningRemarks = "Opening Stock";
            ShowOpeningModal = true;
        }

        protected async Task ConfirmSfOpeningAsync()
        {
            if (IsSaving) return;

            if (OpeningPart == null || OpeningShelf == null)
            {
                NotificationService.ShowWarning("Validation", "Select both a Part and a Store Shelf.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveSemiFinishOpeningStockAsync(
                    OpeningPart.Code, OpeningProcessId, OpeningShelf.EntryID, OpeningQty, OpeningDate, OpeningRemarks,
                    _currentUser, Environment.MachineName, OpeningMainItem?.Code);
                if (ok)
                {
                    NotificationService.ShowSuccess("Opening Stock Saved", msg);
                    ShowOpeningModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to save opening stock: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected void OpenEditOpeningModal(PartsSfOpeningRow row)
        {
            EditOpeningTarget = row;
            EditOpeningQty = row.Qty;
            ShowEditOpeningModal = true;
        }

        protected async Task ConfirmEditOpeningAsync()
        {
            if (IsSaving || EditOpeningTarget == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.UpdateSemiFinishOpeningStockQtyAsync(EditOpeningTarget.PlacementId, EditOpeningQty);
                if (ok)
                {
                    NotificationService.ShowSuccess("Updated", msg);
                    ShowEditOpeningModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Update failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task DeleteOpeningAsync(PartsSfOpeningRow row)
        {
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.DeleteSemiFinishOpeningStockAsync(row.PlacementId);
                if (ok)
                {
                    NotificationService.ShowSuccess("Deleted", msg);
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Cannot Delete", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Delete failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected void OpenPlaceModal(PartsSemiFinishPendingRow row)
        {
            PlaceTarget = row;
            PlaceQty = row.UnplacedQty;
            PlaceDate = DateTime.Today;
            SelectedShelf = ShelfsLookup.FirstOrDefault();
            ShowPlaceModal = true;
        }

        protected async Task ConfirmPlaceAsync()
        {
            if (IsSaving) return;

            if (PlaceTarget == null || SelectedShelf == null)
            {
                NotificationService.ShowWarning("Validation", "Please select a shelf.");
                return;
            }

            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.PlaceSemiFinishOnShelfAsync(
                    PlaceTarget.EntryID, SelectedShelf.EntryID, PlaceQty, PlaceDate, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Placed on Shelf", msg);
                    ShowPlaceModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Shelf placement failed: " + ex.Message);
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
    }
}
