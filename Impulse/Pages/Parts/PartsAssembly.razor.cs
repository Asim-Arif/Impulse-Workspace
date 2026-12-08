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
        protected string? SelectedCustomer { get; set; }

        // Opening Stock Modal
        protected bool ShowOpeningModal { get; set; }
        protected PartsLookupItem? OpeningMainItem { get; set; }
        protected int OpeningQty { get; set; } = 1;
        protected DateTime OpeningDate { get; set; } = DateTime.Today;
        protected string? OpeningRemarks { get; set; }
        protected string? OrderNoFilter { get; set; }
        protected DateTime? FromDate { get; set; } = DateTime.Today.AddMonths(-3);
        protected DateTime? ToDate { get; set; } = DateTime.Today;
        protected string FinishSearch { get; set; } = string.Empty;

        protected List<AssemblyMainItemGroup> ReadyGroups { get; set; } = new();
        protected List<PartsMainItemLedgerRow> AssembledLedger { get; set; } = new();
        protected List<PartsFinishStockRow> FinishStock { get; set; } = new();

        protected bool ShowAssembleModal { get; set; }
        protected AssemblyMainItemGroup? AssembleTarget { get; set; }
        protected int AssembleMainQty { get; set; } = 1;
        protected DateTime AssembleDate { get; set; } = DateTime.Today;
        protected string? AssembleRemarks { get; set; }
        protected List<AssemblyConsumeLine> ConsumeLines { get; set; } = new();

        private string _currentUser = "System";

        protected IEnumerable<PartsFinishStockRow> FilteredFinishStock => string.IsNullOrWhiteSpace(FinishSearch)
            ? FinishStock
            : FinishStock.Where(f =>
                f.ItemID.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase) ||
                f.ItemName.Contains(FinishSearch, StringComparison.OrdinalIgnoreCase));

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";

            Customers = await PartsService.GetCustomersLookupAsync();
            MainItemsLookup = await PartsService.GetMainItemsWithBomLookupAsync();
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
                FinishStock = await PartsService.GetPartsFinishStockAsync();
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

        protected void OpenFinishOpeningModal()
        {
            OpeningMainItem = null;
            OpeningQty = 1;
            OpeningDate = DateTime.Today;
            OpeningRemarks = "Opening Stock";
            ShowOpeningModal = true;
        }

        protected async Task ConfirmFinishOpeningAsync()
        {
            if (OpeningMainItem == null)
            {
                NotificationService.ShowWarning("Validation", "Please select a Main Item.");
                return;
            }
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveFinishOpeningStockAsync(
                    OpeningMainItem.Code, OpeningQty, OpeningDate, OpeningRemarks, _currentUser, Environment.MachineName);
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

        protected void OpenAssembleModal(AssemblyMainItemGroup grp)
        {
            AssembleTarget = grp;
            int minAvail = grp.Parts.Count > 0 ? grp.Parts.Min(p => p.BalanceQty) : 1;
            AssembleMainQty = Math.Max(1, minAvail);
            AssembleDate = DateTime.Today;
            AssembleRemarks = null;
            ConsumeLines = grp.Parts.Select(p => new AssemblyConsumeLine
            {
                PpaRefId = p.EntryID,
                ItemID_Part = p.ItemID_Part,
                ItemName_Part = p.ItemName_Part,
                AvailableQty = p.BalanceQty,
                ConsumeQty = Math.Min(p.BalanceQty, AssembleMainQty)
            }).ToList();
            ShowAssembleModal = true;
        }

        protected async Task ConfirmAssembleAsync()
        {
            if (AssembleTarget == null) return;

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
                ReportName = ReportNames.Parts.PartsWithFinishStock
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
            public int AvailableQty { get; set; }
            public int ConsumeQty { get; set; }
        }
    }
}
