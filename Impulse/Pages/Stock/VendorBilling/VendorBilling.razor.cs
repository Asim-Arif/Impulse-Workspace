using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Stock;
using Microsoft.AspNetCore.Components;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Pages.Stock.VendorBilling
{
    public partial class VendorBilling : ComponentBase
    {
        // -----------------------------------------------------------------------
        // Injected Services
        // -----------------------------------------------------------------------
        [Inject] private Services.Stock.IVendorBillingService VendorBillingService { get; set; }
        [Inject] private Services.IVoucherService VoucherService { get; set; }
        [Inject] private Services.IAuditService AuditService { get; set; }
        [Inject] private Services.INotificationService NotificationService { get; set; }
        [Inject] private Services.IReportNavigationService ReportNavigation { get; set; }

        [SupplyParameterFromQuery(Name = "catalogType")]
        public int CatalogType { get; set; } = 0;

        private int _loadedCatalogType = -1;

        // -----------------------------------------------------------------------
        // State
        // -----------------------------------------------------------------------
        private VendorBillingFilterModel Filter { get; set; } = new();
        private VendorBillingSummaryModel Summary { get; set; } = new();

        private List<VendorBillingRowViewModel> BillingRows { get; set; } = new();
        private List<MaterialDeductionRowViewModel> MaterialRows { get; set; } = new();
        private List<ManualDeductionRowViewModel> ManualRows { get; set; } = new();

        private List<VendorLookupModel> AllVendors { get; set; } = new();
        private List<AccountLookupModel> AllAccounts { get; set; } = new();

        private VendorLookupModel? SelectedVendor { get; set; }
        private AccountLookupModel? SelectedDebitAccount { get; set; }

        private int ActiveTab { get; set; } = 0;
        private bool IsLoadingBilling { get; set; } = false;
        private bool IsLoadingMaterial { get; set; } = false;
        private bool IsPosting { get; set; } = false;

        private decimal NetAmountToPost =>
            Math.Round((decimal)BillingRows.Where(r => r.IsChecked).Sum(r => r.Value), 0, MidpointRounding.AwayFromZero)
            - Math.Round((decimal)MaterialRows.Sum(r => r.Amount), 0, MidpointRounding.AwayFromZero)
            - Math.Round(ManualRows.Sum(r => r.Amount), 0, MidpointRounding.AwayFromZero);

        // -----------------------------------------------------------------------
        // Lifecycle
        // -----------------------------------------------------------------------
        protected override async Task OnInitializedAsync()
        {
            AllVendors = (await VendorBillingService.GetVendorsAsync()).ToList();
            AllAccounts = (await VendorBillingService.GetActiveAccountsAsync()).ToList();
            OnDateRangeChanged(); // set default dates for DateRangeIndex = 1 (Last 15 days)
            _loadedCatalogType = CatalogType;
        }

        protected override async Task OnParametersSetAsync()
        {
            if (_loadedCatalogType != -1 && _loadedCatalogType != CatalogType)
            {
                _loadedCatalogType = CatalogType;
                BillingRows.Clear();
                MaterialRows.Clear();
                Summary = new();
                if (!string.IsNullOrEmpty(Filter.VendorAccNo))
                {
                    await LoadDataAsync();
                }
            }
        }

        // -----------------------------------------------------------------------
        // Lookups / Typeahead
        // -----------------------------------------------------------------------
        private Task<IEnumerable<VendorLookupModel>> SearchVendors(string searchText)
        {
            var results = string.IsNullOrWhiteSpace(searchText)
                ? AllVendors
                : AllVendors.Where(v => v.AccTitle.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList();
            return Task.FromResult<IEnumerable<VendorLookupModel>>(results);
        }

        private Task<IEnumerable<AccountLookupModel>> SearchAccounts(string searchText)
        {
            var results = string.IsNullOrWhiteSpace(searchText)
                ? AllAccounts
                : AllAccounts.Where(a => a.AccTitle.Contains(searchText, StringComparison.OrdinalIgnoreCase)
                                      || a.AccNo.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList();
            return Task.FromResult<IEnumerable<AccountLookupModel>>(results);
        }

        private async Task OnVendorSelected()
        {
            if (SelectedVendor != null)
            {
                Filter.VendorAccNo = SelectedVendor.AccNo;
                Filter.VendorAccTitle = SelectedVendor.AccTitle;
                await LoadDataAsync();
            }
            else
            {
                Filter.VendorAccNo = string.Empty;
                BillingRows.Clear();
                MaterialRows.Clear();
                Summary = new();
            }
        }

        private void OnDebitHeadSelected()
        {
            if (SelectedDebitAccount != null)
            {
                Filter.DebitHeadAccNo = SelectedDebitAccount.AccNo;
                Filter.DebitHeadAccTitle = SelectedDebitAccount.AccTitle;
            }
            else
            {
                Filter.DebitHeadAccNo = string.Empty;
            }
        }

        // -----------------------------------------------------------------------
        // Date Range
        // -----------------------------------------------------------------------
        private void OnDateRangeChanged()
        {
            Filter.DateTo = DateTime.Today;
            Filter.DateFrom = Filter.DateRangeIndex switch
            {
                0 => DateTime.Today,
                1 => DateTime.Today.AddDays(-15),
                2 => DateTime.Today.AddDays(-30),
                3 => DateTime.Today.AddDays(-60),
                4 => DateTime.Today.AddDays(-90),
                _ => Filter.DateFrom // custom – keep existing
            };
        }

        // -----------------------------------------------------------------------
        // Data Loading
        // -----------------------------------------------------------------------
        private async Task LoadDataAsync()
        {
            if (string.IsNullOrEmpty(Filter.VendorAccNo)) return;

            try
            {
                IsLoadingBilling = true;
                IsLoadingMaterial = true;
                BillingRows.Clear();
                MaterialRows.Clear();
                StateHasChanged();

                var billingTask = VendorBillingService.GetUnpostedReceivingsAsync(Filter.VendorAccNo, Filter.DateFrom, Filter.DateTo, CatalogType);
                var materialTask = VendorBillingService.GetMaterialIssuancesAsync(Filter.VendorAccNo, CatalogType);
                var shortTermTask = VendorBillingService.GetShortTermDeductionAsync(Filter.VendorAccNo);
                var longTermTask = VendorBillingService.GetLongTermDeductionAsync(Filter.VendorAccNo);

                await Task.WhenAll(billingTask, materialTask, shortTermTask, longTermTask);

                BillingRows = billingTask.Result.ToList();
                MaterialRows = materialTask.Result.ToList();
                decimal maxST = Math.Max(0m, Math.Round(shortTermTask.Result, 0, MidpointRounding.AwayFromZero));
                decimal maxLT = Math.Max(0m, Math.Round(longTermTask.Result, 0, MidpointRounding.AwayFromZero));
                Summary.MaxShortTermDeduction = maxST;
                Summary.ShortTermDeduction = maxST;
                Summary.MaxLongTermDeduction = maxLT;
                Summary.LongTermDeduction = maxLT;
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", $"Failed to load data: {ex.Message}");
            }
            finally
            {
                IsLoadingBilling = false;
                IsLoadingMaterial = false;
                StateHasChanged();
            }
        }

        // -----------------------------------------------------------------------
        // Tab 1 callbacks
        // -----------------------------------------------------------------------
        private void OnBillingDataChanged() => StateHasChanged();

        private async Task OnRateSaved((int entryId, float newRate) args)
        {
            try
            {
                await VendorBillingService.UpdateReceivingRateAsync(args.entryId, args.newRate);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", $"Failed to save rate: {ex.Message}");
            }
        }

        private async Task OnHideEntry(int entryId)
        {
            try
            {
                string userName = AuditService.GetCurrentUserName();
                string machineName = AuditService.GetClientIpAddress();
                await VendorBillingService.HideFromBillingAsync(entryId, userName, machineName);
                BillingRows.RemoveAll(r => r.EntryID == entryId);
                NotificationService.ShowSuccess("Hidden", "Entry hidden from billing.");
                StateHasChanged();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", $"Failed to hide entry: {ex.Message}");
            }
        }

        // -----------------------------------------------------------------------
        // Tab 3 callback
        // -----------------------------------------------------------------------
        private void OnManualDataChanged() => StateHasChanged();

        // -----------------------------------------------------------------------
        // ST / LT Clamping Handlers
        // -----------------------------------------------------------------------
        private void OnShortTermInput(ChangeEventArgs e)
        {
            if (decimal.TryParse(e.Value?.ToString(), out decimal val))
                Summary.ShortTermDeduction = Math.Clamp(val, 0m, Summary.MaxShortTermDeduction);
            else
                Summary.ShortTermDeduction = 0m;
        }

        private void OnLongTermInput(ChangeEventArgs e)
        {
            if (decimal.TryParse(e.Value?.ToString(), out decimal val))
                Summary.LongTermDeduction = Math.Clamp(val, 0m, Summary.MaxLongTermDeduction);
            else
                Summary.LongTermDeduction = 0m;
        }

        // -----------------------------------------------------------------------
        // Print Pending Billing (All Vendors for Selected Date Range)
        // -----------------------------------------------------------------------
        private async Task PrintPendingBilling()
        {
            try
            {
                var pendingIds = await VendorBillingService.GetPendingBillingEntryIdsAsync(Filter.DateFrom, Filter.DateTo);
                if (!pendingIds.Any())
                {
                    NotificationService.ShowWarning("No Pending Billing", "No pending vendor billing entries found for the selected date range.");
                    return;
                }

                string idList = string.Join(",", pendingIds);
                await ReportNavigation.PrintReportAsync(new Services.ReportRequest
                {
                    ReportName = "Vendor_Billing_Pending.rpt",
                    SelectionFormula = $"{{VVendRcvdDetailPO.EntryID}} in [{idList}]"
                });
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Report Error", $"Failed to print pending billing: {ex.Message}");
            }
        }

        // -----------------------------------------------------------------------
        // Print Un-Posted
        // -----------------------------------------------------------------------
        private async Task PrintUnPosted()
        {
            var selectedIds = BillingRows.Where(r => r.IsChecked).Select(r => r.EntryID).ToList();
            if (!selectedIds.Any())
            {
                NotificationService.ShowWarning("No Selection", "Please select at least one row to print.");
                return;
            }
            string idList = string.Join(",", selectedIds);
            string userName = AuditService.GetCurrentUserName();
            string machineName = AuditService.GetClientIpAddress();
            await ReportNavigation.PrintReportAsync(new Services.ReportRequest
            {
                ReportName = "VenderUnPostedBill.rpt",
                SelectionFormula = $"{{VVendRcvdDetailPO.EntryID}} in [{idList}]",
                FormulaValues = new Dictionary<string, object>
                {
                    { "UserName", $"'{userName}'" },
                    { "ComputerName", $"'{machineName}'" }
                }
            });
        }

        // -----------------------------------------------------------------------
        // Post Selected – Atomic JV + Bill Posting
        // -----------------------------------------------------------------------
        private async Task PostSelected()
        {
            if (IsPosting) return;

            // Validations
            if (string.IsNullOrEmpty(Filter.DebitHeadAccNo))
            {
                NotificationService.ShowWarning("Validation", "Please select a Debit Head account.");
                return;
            }
            var checkedRows = BillingRows.Where(r => r.IsChecked).ToList();
            if (!checkedRows.Any())
            {
                NotificationService.ShowWarning("Validation", "No orders selected. Please check at least one row.");
                return;
            }

            if (Summary.ShortTermDeduction < 0 || Summary.ShortTermDeduction > Summary.MaxShortTermDeduction)
            {
                NotificationService.ShowWarning("Validation", $"Short Term Deduction must be between 0 and {Summary.MaxShortTermDeduction:N0}.");
                return;
            }
            if (Summary.LongTermDeduction < 0 || Summary.LongTermDeduction > Summary.MaxLongTermDeduction)
            {
                NotificationService.ShowWarning("Validation", $"Long Term Deduction must be between 0 and {Summary.MaxLongTermDeduction:N0}.");
                return;
            }

            decimal selectedValue = Math.Round((decimal)checkedRows.Sum(r => r.Value), 0, MidpointRounding.AwayFromZero);
            decimal materialDed = Math.Round((decimal)MaterialRows.Sum(r => r.Amount), 0, MidpointRounding.AwayFromZero);
            decimal manualDed = Math.Round(ManualRows.Sum(r => r.Amount), 0, MidpointRounding.AwayFromZero);
            decimal amountToPost = selectedValue - manualDed - materialDed;

            if (amountToPost <= 0)
            {
                NotificationService.ShowError("Invalid Amount", $"Amount to post ({amountToPost:N0}) must be greater than zero.");
                return;
            }

            IsPosting = true;
            StateHasChanged();

            try
            {
                string userName = AuditService.GetCurrentUserName();
                string machineName = AuditService.GetClientIpAddress();

                var postModel = new VendorBillingPostModel
                {
                    VendorAccNo = Filter.VendorAccNo,
                    VendorAccTitle = Filter.VendorAccTitle,
                    DebitHeadAccNo = Filter.DebitHeadAccNo,
                    DebitHeadAccTitle = Filter.DebitHeadAccTitle,
                    PostingDate = Filter.PostingDate,
                    DateFrom = Filter.DateFrom,
                    DateTo = Filter.DateTo,
                    AmountToPost = amountToPost,
                    ManualDedAmt = manualDed,
                    STDeduction = Summary.ShortTermDeduction,
                    LTDeduction = Summary.LongTermDeduction,
                    MaterialDedAmt = materialDed,
                    UserName = userName,
                    MachineName = machineName,
                    CheckedEntryIDs = checkedRows.Select(r => r.EntryID).ToList(),
                    MaterialIssuanceEntryIDs = MaterialRows.Select(r => r.EntryID).ToList(),
                    ManualDeductions = ManualRows.ToList(),
                    ItemCatalogType = CatalogType
                };

                // Atomic SQL transaction: duplicate check + locked BillNo + JV save + VenderPostedBills*
                var (billNo, vchrNo) = await VendorBillingService.SavePostedBillAsync(postModel);

                // Notify success + print
                NotificationService.ShowSuccess("Posted Successfully",
                    $"Vendor Bill #{billNo} posted. Voucher: {vchrNo}");

                await ReportNavigation.PrintReportAsync(new Services.ReportRequest
                {
                    ReportName = "VenderPostedBill.rpt",
                    SelectionFormula = $"{{VenderPostedBills.VchrNo}} = '{vchrNo}'"
                });

                // Clear manual deductions + reload
                ManualRows.Clear();
                await LoadDataAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Posting Failed", ex.Message);
            }
            finally
            {
                IsPosting = false;
                StateHasChanged();
            }
        }
    }
}
