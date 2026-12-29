using BlazorContextMenu;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Components.Production.MakerBilling;
using Impulse.Services;
using Impulse.Services.Production;
using Impulse.Services.Setup;
using Microsoft.AspNetCore.Components;
using Radzen;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Pages.Production.MakerBillingRcvingWise
{
    public partial class MakerBillingRcvingWise : ComponentBase
    {
        [Inject] private IMakerBillingService BillingService { get; set; } = default!;
        [Inject] private Radzen.NotificationService NotificationService { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;
        [Inject] private IUserPermissionService PermissionService { get; set; } = default!;
        [Inject] private IAuditService AuditService { get; set; } = default!;

        public bool CanPostMakerBill => PermissionService.CanPostMakerBill;
        public bool CanEditMakerBillRate => PermissionService.CanEditMakerBillRate;

        // Lookups & Filters
        public MakerBillingLookups Lookups { get; set; } = new MakerBillingLookups();
        public LookupItemInt? SelectedMaker { get; set; } = null;
        public LookupItemString? SelectedDebitHead { get; set; } = null;
        public MakerBillingFilter Filter { get; set; } = new MakerBillingFilter();

        // Customer, Internal Ref & Process Filters
        public HashSet<string> SelectedCustCodes { get; set; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public bool ShowCustDropdown { get; set; } = false;
        public string CustSearchText { get; set; } = string.Empty;
        public string SelectedInternalRefNo { get; set; } = string.Empty;
        public string SelectedProcess { get; set; } = string.Empty;

        // 6 Tab Datasets
        public List<MakerBillingLotItem> AllLots { get; set; } = new List<MakerBillingLotItem>();
        public List<MakerBillingLotItem> Lots { get; set; } = new List<MakerBillingLotItem>();
        public List<MakerRepairItem> RepairItems { get; set; } = new List<MakerRepairItem>();
        public List<MakerMaterialDedItem> MaterialDedItems { get; set; } = new List<MakerMaterialDedItem>();
        public List<MakerManualDedItem> ManualDedItems { get; set; } = new List<MakerManualDedItem>();
        public List<MakerHiddenLotItem> HiddenLots { get; set; } = new List<MakerHiddenLotItem>();
        public List<MakerHiddenRMItem> HiddenRMItems { get; set; } = new List<MakerHiddenRMItem>();

        // Deduction Balances
        public decimal ShortTermDeduction { get; set; } = 0;
        public decimal MaxShortTermDeduction { get; set; } = 0;
        public decimal LongTermDeduction { get; set; } = 0;
        public decimal MaxLongTermDeduction { get; set; } = 0;

        // UI State
        public MakerBillingTab? billingTab;
        public int ActiveTab { get; set; } = 0;
        public bool IsLoading { get; set; } = false;
        public bool IsPosting { get; set; } = false;

        // Computed Properties
        public int AuditedLotsCount => Lots.Count(x => x.Audited);
        public int SelectedLotsCount => Lots.Count(x => x.IsSelected);
        public decimal TotalSelectedQty => Lots.Where(x => x.IsSelected).Sum(x => x.Qty);
        public decimal TotalSelectedValue => Lots.Where(x => x.IsSelected).Sum(x => x.Value);

        public decimal CalculatedRepairAmount => RepairItems.Where(x => x.IsSelected).Sum(x => x.WastageAmt);
        public decimal RejectionRelaxAmount => Filter.RejectionRelaxation ? (TotalSelectedValue / 100m) * 2m : 0m;
        public decimal EffectiveRepairDeduction => Math.Max(0m, CalculatedRepairAmount - RejectionRelaxAmount);
        public decimal CalculatedMaterialDeductionAmount => MaterialDedItems.Where(x => x.IsSelected).Sum(x => x.Amount);
        public decimal CalculatedManualDeductionAmount => ManualDedItems.Sum(x => x.Amount);

        public decimal NetPayableAmount => TotalSelectedValue
            - ShortTermDeduction
            - LongTermDeduction
            - CalculatedMaterialDeductionAmount
            - CalculatedManualDeductionAmount
            - EffectiveRepairDeduction;

        public void OnDeductionChanged()
        {
            if (ShortTermDeduction < 0)
            {
                ShortTermDeduction = 0;
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid S.T Deduction",
                    Detail = "Short-Term Deduction cannot be negative.",
                    Duration = 3500
                });
            }
            else if (ShortTermDeduction > MaxShortTermDeduction)
            {
                ShortTermDeduction = MaxShortTermDeduction;
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid S.T Deduction",
                    Detail = $"Invalid Amount, Max. Short-Term Deduction Amount can be {MaxShortTermDeduction:N2}.",
                    Duration = 4000
                });
            }

            if (LongTermDeduction < 0)
            {
                LongTermDeduction = 0;
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid L.T Deduction",
                    Detail = "Long-Term Deduction cannot be negative.",
                    Duration = 3500
                });
            }
            else if (LongTermDeduction > MaxLongTermDeduction)
            {
                LongTermDeduction = MaxLongTermDeduction;
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid L.T Deduction",
                    Detail = $"Invalid Amount, Max. Long-Term Deduction Amount can be {MaxLongTermDeduction:N2}.",
                    Duration = 4000
                });
            }
        }

        protected override async Task OnInitializedAsync()
        {
            try
            {
                await PermissionService.InitializeAsync();
                Lookups = await BillingService.GetLookupsAsync();

                Filter.DateRangeIndex = 0;
                Filter.DtFrom = DateTime.Today;
                Filter.DtTo = DateTime.Today;
                Filter.PostingDate = DateTime.Today;
                SelectedDebitHead = null;
                Filter.DebitHeadAccNo = string.Empty;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Initialization Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public async Task<IEnumerable<LookupItemInt>> SearchMakers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
            {
                return await Task.FromResult(Lookups.Makers);
            }

            return await Task.FromResult(Lookups.Makers.Where(m =>
                m.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase)));
        }

        public async Task<IEnumerable<LookupItemString>> SearchDebitHeads(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
            {
                return await Task.FromResult(Lookups.DebitHeads);
            }

            return await Task.FromResult(Lookups.DebitHeads.Where(h =>
                h.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                h.Id.Contains(searchText, StringComparison.OrdinalIgnoreCase)));
        }

        public void OnMakerChanged(LookupItemInt? maker)
        {
            SelectedMaker = maker;
            Filter.VendID = maker?.Id ?? 0;
            SelectedCustCodes.Clear();
            ShowCustDropdown = false;
            CustSearchText = string.Empty;
            SelectedInternalRefNo = string.Empty;
            SelectedProcess = string.Empty;

            // Clear previously loaded maker data without auto-fetching; user clicks Refresh manually
            AllLots.Clear();
            Lots.Clear();
            RepairItems.Clear();
            MaterialDedItems.Clear();
            HiddenLots.Clear();
            HiddenRMItems.Clear();
            ShortTermDeduction = 0;
            MaxShortTermDeduction = 0;
            LongTermDeduction = 0;
            MaxLongTermDeduction = 0;
        }

        public void OnDebitHeadChanged(LookupItemString? head)
        {
            SelectedDebitHead = head;
            Filter.DebitHeadAccNo = head?.Id ?? string.Empty;
        }

        public void OnDateRangeChanged()
        {
            switch (Filter.DateRangeIndex)
            {
                case 0:
                    Filter.DtFrom = DateTime.Today;
                    Filter.DtTo = DateTime.Today;
                    break;
                case 1:
                    Filter.DtFrom = DateTime.Today.AddDays(-7);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 2:
                    Filter.DtFrom = DateTime.Today.AddDays(-15);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 3:
                    Filter.DtFrom = DateTime.Today.AddDays(-30);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 4:
                    Filter.DtFrom = DateTime.Today.AddDays(-60);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 5:
                    Filter.DtFrom = DateTime.Today.AddDays(-90);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 6:
                    Filter.DtFrom = DateTime.Today.AddYears(-1);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 7:
                    Filter.DtFrom = DateTime.Today.AddYears(-5);
                    Filter.DtTo = DateTime.Today;
                    break;
                case 8:
                    // Custom range
                    break;
            }
        }

        public IEnumerable<string> AvailableCustomerCodes =>
            AllLots.Select(x => x.CustCode)
                   .Where(c => !string.IsNullOrWhiteSpace(c))
                   .Distinct(StringComparer.OrdinalIgnoreCase)
                   .OrderBy(c => c);

        public IEnumerable<string> FilteredAvailableCustomerCodes =>
            string.IsNullOrWhiteSpace(CustSearchText)
                ? AvailableCustomerCodes
                : AvailableCustomerCodes.Where(c => c.Contains(CustSearchText.Trim(), StringComparison.OrdinalIgnoreCase));

        public string SelectedCustDisplay =>
            SelectedCustCodes.Count == 0
                ? "<All Customers>"
                : SelectedCustCodes.Count <= 2
                    ? string.Join(", ", SelectedCustCodes.OrderBy(c => c))
                    : $"{SelectedCustCodes.Count} Customers";

        public void ToggleCustDropdown()
        {
            ShowCustDropdown = !ShowCustDropdown;
            if (ShowCustDropdown)
            {
                CustSearchText = string.Empty;
            }
        }

        public void CloseCustDropdown()
        {
            ShowCustDropdown = false;
        }

        public void ToggleCustomerCode(string custCode)
        {
            if (string.IsNullOrWhiteSpace(custCode)) return;
            if (!SelectedCustCodes.Add(custCode))
            {
                SelectedCustCodes.Remove(custCode);
            }
            OnCustomerFilterChanged();
        }

        public void ClearCustomerSelection()
        {
            SelectedCustCodes.Clear();
            ShowCustDropdown = false;
            OnCustomerFilterChanged();
        }

        public void SelectAllCustomerCodes()
        {
            SelectedCustCodes = new HashSet<string>(AvailableCustomerCodes, StringComparer.OrdinalIgnoreCase);
            OnCustomerFilterChanged();
        }

        public IEnumerable<string> AvailableInternalRefNos =>
            AllLots.Where(x => SelectedCustCodes.Count == 0 || SelectedCustCodes.Contains(x.CustCode))
                   .Select(x => x.InternalRefNo)
                   .Where(r => !string.IsNullOrWhiteSpace(r))
                   .Distinct(StringComparer.OrdinalIgnoreCase)
                   .OrderBy(r => r);

        public void OnCustomerFilterChanged()
        {
            if (!string.IsNullOrWhiteSpace(SelectedInternalRefNo) &&
                !AvailableInternalRefNos.Contains(SelectedInternalRefNo, StringComparer.OrdinalIgnoreCase))
            {
                SelectedInternalRefNo = string.Empty;
            }
            ApplyLocalLotFilter();
        }

        public IEnumerable<string> AvailableProcesses =>
            AllLots.Select(x => x.Process)
                   .Where(p => !string.IsNullOrWhiteSpace(p))
                   .Distinct(StringComparer.OrdinalIgnoreCase)
                   .OrderBy(p => p);

        public void OnProcessFilterChanged()
        {
            ApplyLocalLotFilter();
        }

        public void OnInternalRefFilterChanged()
        {
            ApplyLocalLotFilter();
        }

        public void ApplyLocalLotFilter()
        {
            Lots = AllLots.Where(x =>
                (SelectedCustCodes.Count == 0 || SelectedCustCodes.Contains(x.CustCode)) &&
                (string.IsNullOrWhiteSpace(SelectedInternalRefNo) || x.InternalRefNo.Equals(SelectedInternalRefNo, StringComparison.OrdinalIgnoreCase)) &&
                (string.IsNullOrWhiteSpace(SelectedProcess) || string.Equals(x.Process, SelectedProcess, StringComparison.OrdinalIgnoreCase))
            ).ToList();
            StateHasChanged();
        }

        public async Task LoadAllDataAsync()
        {
            if (Filter.VendID <= 0)
            {
                AllLots.Clear();
                Lots.Clear();
                RepairItems.Clear();
                MaterialDedItems.Clear();
                HiddenLots.Clear();
                HiddenRMItems.Clear();
                ShortTermDeduction = 0;
                MaxShortTermDeduction = 0;
                LongTermDeduction = 0;
                MaxLongTermDeduction = 0;

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Select Maker",
                    Detail = "Please select a Maker before refreshing.",
                    Duration = 3000
                });
                return;
            }

            IsLoading = true;
            try
            {
                AllLots = await BillingService.GetMakerBillingLotsAsync(Filter);
                SelectedCustCodes.IntersectWith(AvailableCustomerCodes);
                if (!string.IsNullOrWhiteSpace(SelectedProcess) &&
                    !AvailableProcesses.Contains(SelectedProcess, StringComparer.OrdinalIgnoreCase))
                {
                    SelectedProcess = string.Empty;
                }
                ApplyLocalLotFilter();
                RepairItems = await BillingService.GetRepairWastageItemsAsync(Filter);
                MaterialDedItems = await BillingService.GetMaterialDeductionsAsync(Filter.VendID, Filter.MasterPONo);
                HiddenLots = await BillingService.GetHiddenLotsAsync(Filter.VendID);
                HiddenRMItems = await BillingService.GetHiddenRMItemsAsync(Filter.VendID);

                var stBalance = await BillingService.GetShortTermDeductionAsync(Filter.VendID);
                MaxShortTermDeduction = stBalance;
                ShortTermDeduction = stBalance;

                var ltInfo = await BillingService.GetLongTermLoanInfoAsync(Filter.VendID);
                MaxLongTermDeduction = ltInfo.RemainingBalance;
                LongTermDeduction = ltInfo.ActualDeductionAmount;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Failed to Load Maker Data",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
            finally
            {
                IsLoading = false;
            }
        }

        public void SetTab(int tabIndex)
        {
            ActiveTab = tabIndex;
        }

        public async Task HandleHideLot(MakerBillingLotItem lot)
        {
            try
            {
                await BillingService.HideLotFromBillingAsync(lot.EntryID);
                AllLots.Remove(lot);
                ApplyLocalLotFilter();

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Info,
                    Summary = "Lot Hidden",
                    Detail = $"Lot #{lot.LotNo} moved to Hidden Lots tab.",
                    Duration = 3000
                });

                HiddenLots = await BillingService.GetHiddenLotsAsync(Filter.VendID);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Operation Failed",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public async Task HandleHideRM(MakerMaterialDedItem rm)
        {
            try
            {
                await BillingService.HideRMFromBillingAsync(rm.EntryID);
                MaterialDedItems.Remove(rm);

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Info,
                    Summary = "Material Hidden",
                    Detail = $"Material #{rm.IssNo} moved to RM Hidden tab.",
                    Duration = 3000
                });

                HiddenRMItems = await BillingService.GetHiddenRMItemsAsync(Filter.VendID);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Operation Failed",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
        }

        public async Task HandlePrintPTC(MakerBillingLotItem lot)
        {
            await ReportNavigationService.PrintPtcAsync(lot?.LotNo, PtcReportVariant.Standard);
        }

        public async Task HandlePrintPTCFromHidden(MakerHiddenLotItem hidden)
        {
            await ReportNavigationService.PrintPtcAsync(hidden?.LotNo, PtcReportVariant.Standard);
        }

        // ── Context Menu Actions ──────────────────────────────────────────
        public void ContextEditRate(ItemClickEventArgs args)
        {
            if (!CanEditMakerBillRate)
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

            if (args.Data is MakerBillingLotItem lot)
            {
                billingTab?.StartRateEdit(lot);
            }
        }

        public async Task ContextHideLot(ItemClickEventArgs args)
        {
            if (args.Data is MakerBillingLotItem lot)
            {
                await HandleHideLot(lot);
            }
        }

        public async Task ContextPrintPTC(ItemClickEventArgs args)
        {
            if (args.Data is MakerBillingLotItem lot)
            {
                await HandlePrintPTC(lot);
            }
        }

        public async Task ContextRestoreHiddenLot(ItemClickEventArgs args)
        {
            if (args.Data is MakerHiddenLotItem item)
            {
                try
                {
                    await BillingService.RestoreHiddenLotAsync(item.EntryID);
                    HiddenLots.Remove(item);

                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Lot Restored",
                        Detail = $"Lot #{item.LotNo} restored to Maker Billing.",
                        Duration = 3000
                    });

                    await LoadAllDataAsync();
                }
                catch (Exception ex)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Error,
                        Summary = "Restore Failed",
                        Detail = ex.Message,
                        Duration = 4000
                    });
                }
            }
        }

        public async Task ContextPrintPTCFromHidden(ItemClickEventArgs args)
        {
            if (args.Data is MakerHiddenLotItem hidden)
            {
                await HandlePrintPTCFromHidden(hidden);
            }
        }

        public async Task PrintMaterialDeductionsReport()
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "RawMaterialIssuanceToMaker.rpt",
                SelectionFormula = $"{{RawMaterialIssuance.VendID}} = {Filter.VendID}"
            });
        }

        public async Task PrintUnPostedBills()
        {
            if (Filter.VendID <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Please Select Maker",
                    Detail = "Select a maker first to print un-posted bills.",
                    Duration = 3000
                });
                return;
            }

            var selectedIds = Lots.Where(x => x.IsSelected).Select(x => x.EntryID).ToList();
            if (!selectedIds.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Please Select Entries",
                    Detail = "Please select entries to print.",
                    Duration = 3000
                });
                return;
            }

            string selectionFormula = $"{{MakerPostedBillsDetail.RcvDetailEntryID}} in [{string.Join(",", selectedIds)}]";
            string safeUserName = (AuditService.GetCurrentUserName() ?? string.Empty).Replace("'", "''");
            string safeMachineName = (AuditService.GetClientIpAddress() ?? string.Empty).Replace("'", "''");
            decimal selectedRepairTotal = CalculatedRepairAmount;

            var selectedRepairIds = RepairItems
                .Where(x => x.IsSelected && !x.IsFromWastageToDeduct)
                .Select(x => x.EntryID)
                .ToList();
            string repairSelectionFormula = selectedRepairIds.Any()
                ? $"{{VMakerRepair.EntryID}} IN [{string.Join(",", selectedRepairIds)}]"
                : "0=1";

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "MakerUnPostedBills.rpt",
                SelectionFormula = selectionFormula,
                SubreportSelectionFormulas = new Dictionary<string, string>
                {
                    { "RepairWastageDetail", repairSelectionFormula }
                },
                Parameters = new Dictionary<string, object>
                {
                    { "@MakerID", Filter.VendID },
                    { "@DTFrom", Filter.DtFrom },
                    { "@DTTo", Filter.DtTo },
                    { "@CatID", string.IsNullOrWhiteSpace(Filter.CatIDs) ? "0" : Filter.CatIDs },
                    { "@ProcessID", 0 },
                    { "@MasterPONo", Filter.MasterPONo ?? string.Empty }
                },
                FormulaValues = new Dictionary<string, object>
                {
                    { "ShowMaker", true },
                    { "UserName", $"'{safeUserName}'" },
                    { "ComputerName", $"'{safeMachineName}'" },
                    { "ShortTermLoan", ShortTermDeduction },
                    { "LongTermDeduction", LongTermDeduction },
                    { "STDeduction", ShortTermDeduction },
                    { "LTDeduction", LongTermDeduction },
                    { "OtherRejectionAmt", selectedRepairTotal },
                    { "MaterialDeduction", CalculatedMaterialDeductionAmount },
                    { "ManualDeduction", CalculatedManualDeductionAmount },
                    { "LT_Balance", MaxLongTermDeduction },
                    { "RepairTotal", selectedRepairTotal }
                }
            });
        }

        public async Task PrintAllMakersSummary()
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = "MakerBillingSummary.rpt",
                SelectionFormula = string.Empty
            });
        }

        public bool ShowDuplicatePostModal { get; set; } = false;
        public List<DuplicateLotWarningItem> SelectedDuplicateLots { get; set; } = new();

        public class DuplicateLotWarningItem
        {
            public string LotNo { get; set; } = string.Empty;
            public string Process { get; set; } = string.Empty;
            public int Count { get; set; }
            public decimal TotalRcvdValue { get; set; }
        }

        public void CancelDuplicatePostModal()
        {
            ShowDuplicatePostModal = false;
            SelectedDuplicateLots.Clear();
        }

        public async Task ConfirmPostWithDuplicatesAsync()
        {
            if (IsPosting) return;

            ShowDuplicatePostModal = false;
            var selectedLots = Lots.Where(x => x.IsSelected).ToList();
            await ExecutePostMakerBillAsync(selectedLots);
        }

        public async Task PostMakerBill()
        {
            if (IsPosting) return;

            if (!CanPostMakerBill)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Permission Denied",
                    Detail = "You do not have permission to post Maker Bills.",
                    Duration = 4000
                });
                return;
            }

            var selectedLots = Lots.Where(x => x.IsSelected).ToList();
            if (!selectedLots.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "No Lots Selected",
                    Detail = "Please select at least one lot to post in the bill.",
                    Duration = 4000
                });
                return;
            }

            if (SelectedDebitHead == null || string.IsNullOrWhiteSpace(Filter.DebitHeadAccNo))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Missing Debit Head",
                    Detail = "Please select a Debit Head (Account) before posting.",
                    Duration = 4000
                });
                return;
            }

            if (ShortTermDeduction < 0 || ShortTermDeduction > MaxShortTermDeduction)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid S.T Deduction",
                    Detail = $"Invalid Short-Term Deduction. Max allowed is {MaxShortTermDeduction:N2}.",
                    Duration = 4000
                });
                return;
            }

            if (LongTermDeduction < 0 || LongTermDeduction > MaxLongTermDeduction)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid L.T Deduction",
                    Detail = $"Invalid Long-Term Deduction. Max allowed is {MaxLongTermDeduction:N2}.",
                    Duration = 4000
                });
                return;
            }

            // Duplicate (LotNo, ProcessID) guard on selected lots
            var duplicates = selectedLots
                .Where(x => !string.IsNullOrWhiteSpace(x.LotNo) && x.LotNo.Trim() != "0")
                .GroupBy(x => new { LotNo = x.LotNo.Trim().ToUpperInvariant(), x.ProcessID })
                .Where(g => g.Count() > 1)
                .Select(g => new DuplicateLotWarningItem
                {
                    LotNo = g.First().LotNo.Trim(),
                    Process = string.IsNullOrWhiteSpace(g.First().Process) ? $"Process #{g.Key.ProcessID}" : g.First().Process.Trim(),
                    Count = g.Count(),
                    TotalRcvdValue = g.Sum(x => x.RcvdValue)
                })
                .OrderBy(x => x.LotNo)
                .ToList();

            if (duplicates.Count > 0)
            {
                SelectedDuplicateLots = duplicates;
                ShowDuplicatePostModal = true;
                return;
            }

            await ExecutePostMakerBillAsync(selectedLots);
        }

        private async Task ExecutePostMakerBillAsync(List<MakerBillingLotItem> selectedLots)
        {
            IsPosting = true;
            try
            {
                var req = new PostMakerBillRequest
                {
                    VendID = Filter.VendID,
                    DebitHeadAccNo = Filter.DebitHeadAccNo,
                    PostingDate = Filter.PostingDate,
                    DtFrom = Filter.DtFrom,
                    DtTo = Filter.DtTo,
                    RejectionRelaxation = Filter.RejectionRelaxation,
                    ShortTermDeduction = ShortTermDeduction,
                    LongTermDeduction = LongTermDeduction,
                    RepairAmount = CalculatedRepairAmount,
                    MaterialDeductionAmount = CalculatedMaterialDeductionAmount,
                    ManualDeductionAmount = CalculatedManualDeductionAmount,
                    SelectedLots = selectedLots,
                    SelectedRepairItems = RepairItems.Where(x => x.IsSelected).ToList(),
                    SelectedMaterialDeductions = MaterialDedItems.Where(x => x.IsSelected).ToList(),
                    ManualDeductions = ManualDedItems
                };

                var result = await BillingService.PostMakerBillAsync(req);

                if (result.Success)
                {
                    ManualDedItems.Clear();

                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Bill Posted Successfully",
                        Detail = result.Message,
                        Duration = 6000
                    });

                    // Print Posted Bill Report
                    await ReportNavigationService.PrintReportAsync(new ReportRequest
                    {
                        ReportName = "MakerPostedBillsRcvWise.rpt",
                        SelectionFormula = $"{{MakerPostedBills.EntryID}} = {result.BillEntryID}"
                    });

                    await LoadAllDataAsync();
                }
                else
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Error,
                        Summary = "Posting Failed",
                        Detail = result.Message,
                        Duration = 6000
                    });
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Posting Error",
                    Detail = ex.Message,
                    Duration = 6000
                });
            }
            finally
            {
                IsPosting = false;
            }
        }
    }
}
