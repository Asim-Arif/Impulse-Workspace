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
    public partial class PartsAssembly : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }
        protected string ActiveTab { get; set; } = "ready";

        protected List<string> Customers { get; set; } = new();
        protected List<PartsLookupItem> MainItemsLookup { get; set; } = new();
        protected List<PartsShelfLookup> ShelfsLookup { get; set; } = new();
        protected string? SelectedCustomer { get; set; }

        // Opening Stock Modal
        protected bool ShowOpeningModal { get; set; }
        protected PartsLookupItem? OpeningMainItem { get; set; }
        protected PartsShelfLookup? OpeningShelf { get; set; }
        protected int OpeningQty { get; set; } = 1;
        protected DateTime OpeningDate { get; set; } = DateTime.Today;
        protected string? OpeningRemarks { get; set; }
        protected string? OrderNoFilter { get; set; }
        protected DateTime? FromDate { get; set; } = DateTime.Today.AddMonths(-3);
        protected DateTime? ToDate { get; set; } = DateTime.Today;
        protected string FinishSearch { get; set; } = string.Empty;

        protected List<AssemblyMainItemGroup> ReadyGroups { get; set; } = new();
        protected List<PartsMainItemLedgerRow> AssembledLedger { get; set; } = new();
        protected List<PartsFinishPendingPlacementRow> PendingFinishPlacements { get; set; } = new();
        protected List<PartsFinishStockRow> FinishStock { get; set; } = new();
        protected List<PartsFinishShelfStockRow> FinishShelfwiseStock { get; set; } = new();

        protected bool ShowAssembleModal { get; set; }
        protected AssemblyMainItemGroup? AssembleTarget { get; set; }
        protected int AssembleMainQty { get; set; } = 1;
        protected int MaxAssemblableQty { get; set; } = 1;
        protected DateTime AssembleDate { get; set; } = DateTime.Today;
        protected string? AssembleRemarks { get; set; }
        protected List<AssemblyConsumeLine> ConsumeLines { get; set; } = new();

        // Finish Shelf Placement Modal
        protected bool ShowPlaceFinishModal { get; set; }
        protected PartsFinishPendingPlacementRow? PlaceFinishTarget { get; set; }
        protected PartsShelfLookup? PlaceFinishShelf { get; set; }
        protected int PlaceFinishQty { get; set; } = 1;
        protected DateTime PlaceFinishDate { get; set; } = DateTime.Today;

        private string _currentUser = "System";

        protected IEnumerable<PartsFinishStockRow> FilteredFinishStock => string.IsNullOrWhiteSpace(FinishSearch)
            ? FinishStock
            : FinishStock.Where(f =>
                f.ItemID.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                f.ItemName.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase));

        protected IEnumerable<PartsFinishPendingPlacementRow> FilteredPendingFinishPlacements => string.IsNullOrWhiteSpace(FinishSearch)
            ? PendingFinishPlacements
            : PendingFinishPlacements.Where(p =>
                p.ItemID.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                p.ItemName.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                p.OrderNo.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase));

        protected IEnumerable<PartsFinishShelfStockRow> FilteredFinishShelfwise => string.IsNullOrWhiteSpace(FinishSearch)
            ? FinishShelfwiseStock
            : FinishShelfwiseStock.Where(s =>
                s.ItemID.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                s.ItemName.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                s.StoreName.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                s.ShelfNo.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase));

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";

            Customers = await PartsService.GetCustomersLookupAsync();
            MainItemsLookup = await PartsService.GetMainItemsWithBomLookupAsync();
            ShelfsLookup = await PartsService.GetStoreShelfsLookupAsync();
            await LoadAllAsync();
        }

        protected async Task LoadAllAsync()
        {
            IsLoading = true;
            try
            {
                var readyRows = await PartsService.GetAssemblyReadyPartsAsync(SelectedCustomer, OrderNoFilter);
                ReadyGroups = readyRows
                    .GroupBy(r => new { r.PWOI_RefID, r.ItemID, r.ItemName, r.CustCode, r.OrderNo })
                    .Select(g => new AssemblyMainItemGroup
                    {
                        PWOI_RefID = g.Key.PWOI_RefID,
                        MainItemId = g.Key.ItemID,
                        MainItemName = g.Key.ItemName,
                        CustCode = g.Key.CustCode,
                        OrderNo = g.Key.OrderNo,
                        Parts = g.ToList()
                    })
                    .ToList();

                AssembledLedger = await PartsService.GetAssembledMainItemsLedgerAsync(FromDate, ToDate);
                PendingFinishPlacements = await PartsService.GetPendingFinishPlacementsAsync();
                FinishStock = await PartsService.GetPartsFinishStockAsync();
                FinishShelfwiseStock = await PartsService.GetFinishStockShelfwiseAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load assembly data: " + ex.Message);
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

        protected Task<IEnumerable<PartsLookupItem>> SearchMainItemsAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsLookupItem>>(MainItemsLookup);
            return Task.FromResult(MainItemsLookup.Where(m => m.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsShelfLookup>> SearchShelfsAsync(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsShelfLookup>>(ShelfsLookup);
            return Task.FromResult(ShelfsLookup.Where(s => s.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected void OpenFinishOpeningModal()
        {
            OpeningMainItem = null;
            OpeningShelf = ShelfsLookup.FirstOrDefault();
            OpeningQty = 1;
            OpeningDate = DateTime.Today;
            OpeningRemarks = "Opening Stock";
            ShowOpeningModal = true;
        }

        protected async Task ConfirmFinishOpeningAsync()
        {
            if (IsSaving) return;

            if (OpeningMainItem == null || OpeningShelf == null)
            {
                NotificationService.ShowWarning("Validation", "Please select both a Main Item and a Store Shelf.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveFinishOpeningStockAsync(
                    OpeningMainItem.Code, OpeningQty, OpeningDate, OpeningRemarks, _currentUser, Environment.MachineName, OpeningShelf.EntryID);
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

        protected void OpenPlaceFinishModal(PartsFinishPendingPlacementRow row)
        {
            PlaceFinishTarget = row;
            PlaceFinishQty = row.PendingQty;
            PlaceFinishDate = DateTime.Today;
            PlaceFinishShelf = ShelfsLookup.FirstOrDefault();
            ShowPlaceFinishModal = true;
        }

        protected async Task ConfirmPlaceFinishAsync()
        {
            if (IsSaving) return;

            if (PlaceFinishTarget == null || PlaceFinishShelf == null)
            {
                NotificationService.ShowWarning("Validation", "Please select a Store Shelf.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.PlaceFinishStockOnShelfAsync(
                    PlaceFinishTarget.EntryID, PlaceFinishShelf.EntryID, PlaceFinishQty, PlaceFinishDate, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Placed on Shelf", msg);
                    ShowPlaceFinishModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Finish placement failed: " + ex.Message);
            }
            finally { IsSaving = false; }
        }

        protected async Task OpenAssembleModalAsync(AssemblyMainItemGroup grp)
        {
            AssembleTarget = grp;
            AssembleDate = DateTime.Today;
            AssembleRemarks = null;

            var bomRatios = await PartsService.GetMainItemPartBomRatiosAsync(grp.MainItemId);

            // Calculate max assemblable qty using BOM multipliers across grouped parts
            var partTotals = grp.Parts
                .GroupBy(p => p.ItemID_Part, StringComparer.OrdinalIgnoreCase)
                .Select(g =>
                {
                    int req = bomRatios.TryGetValue(g.Key, out var r) && r > 0 ? r : 1;
                    int avail = g.Sum(x => x.BalanceQty);
                    return avail / req;
                })
                .ToList();

            MaxAssemblableQty = partTotals.Count > 0 ? Math.Max(0, partTotals.Min()) : 0;
            AssembleMainQty = Math.Max(1, MaxAssemblableQty);

            ConsumeLines = grp.Parts.Select(p => new AssemblyConsumeLine
            {
                PpaRefId = p.EntryID,
                ItemID_Part = p.ItemID_Part,
                ItemName_Part = p.ItemName_Part,
                BomQtyPerMain = bomRatios.TryGetValue(p.ItemID_Part, out var r) && r > 0 ? r : 1,
                AvailableQty = p.BalanceQty
            }).ToList();

            RecalculateFifoConsumeQtys();
            ShowAssembleModal = true;
        }

        protected void OnAssembleMainQtyChanged(ChangeEventArgs e)
        {
            if (int.TryParse(e.Value?.ToString(), out int q) && q > 0)
            {
                AssembleMainQty = q;
                RecalculateFifoConsumeQtys();
            }
        }

        private void RecalculateFifoConsumeQtys()
        {
            foreach (var partGroup in ConsumeLines.GroupBy(c => c.ItemID_Part, StringComparer.OrdinalIgnoreCase))
            {
                int need = AssembleMainQty * partGroup.First().BomQtyPerMain;
                foreach (var line in partGroup)
                {
                    int take = Math.Min(line.AvailableQty, need);
                    line.ConsumeQty = take;
                    need = Math.Max(0, need - take);
                }
            }
        }

        protected async Task ConfirmAssembleAsync()
        {
            if (IsSaving || AssembleTarget == null) return;

            var consumed = ConsumeLines
                .Where(c => c.ConsumeQty > 0)
                .Select(c => (c.PpaRefId, c.ConsumeQty))
                .ToList();

            if (consumed.Count == 0)
            {
                NotificationService.ShowWarning("Validation", "Enter a consume quantity for at least one ready part batch.");
                return;
            }

            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.AssembleMainItemAsync(
                    AssembleTarget.PWOI_RefID,
                    AssembleTarget.MainItemId,
                    AssembleMainQty,
                    AssembleDate,
                    AssembleRemarks,
                    consumed,
                    _currentUser,
                    Environment.MachineName);

                if (ok)
                {
                    NotificationService.ShowSuccess("Assembled", msg);
                    ShowAssembleModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Assembly failed: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task PrintFinishStockAsync()
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.PartsWithFinishStock,
                SelectionFormula = "{VItemSFStock.NetQty}>0"
            });
        }

        public class AssemblyMainItemGroup
        {
            public int PWOI_RefID { get; set; }
            public string MainItemId { get; set; } = string.Empty;
            public string MainItemName { get; set; } = string.Empty;
            public string CustCode { get; set; } = string.Empty;
            public string OrderNo { get; set; } = string.Empty;
            public List<PartsAssemblyReadyRow> Parts { get; set; } = new();
        }

        public class AssemblyConsumeLine
        {
            public int PpaRefId { get; set; }
            public string ItemID_Part { get; set; } = string.Empty;
            public string ItemName_Part { get; set; } = string.Empty;
            public int BomQtyPerMain { get; set; } = 1;
            public int AvailableQty { get; set; }
            public int ConsumeQty { get; set; }
        }
    }
}
