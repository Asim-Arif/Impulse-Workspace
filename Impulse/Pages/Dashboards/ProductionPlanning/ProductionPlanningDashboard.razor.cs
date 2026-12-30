using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Dashboard;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Constants;
using Impulse.Services;
using Impulse.Services.Dashboard;
using Microsoft.AspNetCore.Components;
using Microsoft.JSInterop;
using Radzen;

namespace Impulse.Pages.Dashboards.ProductionPlanning
{
    public partial class ProductionPlanningDashboard : ComponentBase
    {
        [Inject] public IProductionPlanningDashboardService DashboardService { get; set; } = default!;
        [Inject] public IReportNavigationService ReportNavigationService { get; set; } = default!;
        [Inject] public NotificationService NotificationService { get; set; } = default!;
        [Inject] public DialogService DialogService { get; set; } = default!;
        [Inject] public NavigationManager NavigationManager { get; set; } = default!;
        [Inject] public SecurityService SecurityService { get; set; } = default!;
        [Inject] public IDBHelperService DbHelper { get; set; } = default!;
        [Inject] public IJSRuntime JSRuntime { get; set; } = default!;
        [Inject] public Microsoft.AspNetCore.Components.Authorization.AuthenticationStateProvider AuthenticationStateProvider { get; set; } = default!;

        // Media preview modal (Picture / Technical Drawing)
        public bool ShowMediaModal { get; set; } = false;
        public string MediaModalTitle { get; set; } = string.Empty;
        public string MediaDataUrl { get; set; } = string.Empty;
        public string MediaFileName { get; set; } = string.Empty;
        public bool MediaIsPdf { get; set; } = false;

        public List<LookupItemString> Customers { get; set; } = new();
        public string SelectedCustCode { get; set; } = "0";

        // Kept at "<Comp>" (no Country dropdown per user preference)
        public string SelectedCountry { get; set; } = "<Comp>";

        // In-memory article cache per Customer so SearchArticles never hits SQL per keystroke
        private List<LookupItemString> _cachedArticles = new();
        private string? _cachedArticlesCustCode;

        public LookupItemString? SelectedArticle { get; set; }
        public string? FilterOrderNo { get; set; }

        public ProductionPlanningDashboardData? DashboardData { get; set; }
        public bool IsLoading { get; set; } = false;
        public long ElapsedLoadMs { get; set; } = 0;

        public int InventoryTab { get; set; } = 0;
        public int DetailsTab { get; set; } = 0;

        // Running Lots dedicated filters
        public DateTime? RunningLotsFromDate { get; set; }
        public DateTime? RunningLotsToDate { get; set; }
        public string RunningLotsTypeFilter { get; set; } = "All"; // "All", "Regular", "Rework"
        public string RunningLotsSearchText { get; set; } = string.Empty;

        public IEnumerable<RunningLotItem> GetFilteredRunningLots()
        {
            if (DashboardData?.RunningLots == null) return Enumerable.Empty<RunningLotItem>();

            var query = DashboardData.RunningLots.AsEnumerable();

            if (string.Equals(RunningLotsTypeFilter, "Regular", StringComparison.OrdinalIgnoreCase))
                query = query.Where(x => !x.IsRework);
            else if (string.Equals(RunningLotsTypeFilter, "Rework", StringComparison.OrdinalIgnoreCase))
                query = query.Where(x => x.IsRework);

            if (RunningLotsFromDate.HasValue)
                query = query.Where(x => (x.DT ?? x.R2InDT).HasValue && (x.DT ?? x.R2InDT)!.Value.Date >= RunningLotsFromDate.Value.Date);

            if (RunningLotsToDate.HasValue)
                query = query.Where(x => (x.DT ?? x.R2InDT).HasValue && (x.DT ?? x.R2InDT)!.Value.Date <= RunningLotsToDate.Value.Date);

            if (!string.IsNullOrWhiteSpace(RunningLotsSearchText))
            {
                string term = RunningLotsSearchText.Trim();
                query = query.Where(x =>
                    x.LotNo.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    x.Description.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    x.OrderNo.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    x.InternalRefNo.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    x.CustCode.Contains(term, StringComparison.OrdinalIgnoreCase));
            }

            return query;
        }

        public void SetRunningLotsTypeFilter(string filter)
        {
            RunningLotsTypeFilter = filter;
        }

        public void ClearRunningLotsFilters()
        {
            RunningLotsFromDate = null;
            RunningLotsToDate = null;
            RunningLotsTypeFilter = "All";
            RunningLotsSearchText = string.Empty;
        }

        public bool HasActiveRunningLotsFilters =>
            RunningLotsFromDate.HasValue ||
            RunningLotsToDate.HasValue ||
            RunningLotsTypeFilter != "All" ||
            !string.IsNullOrWhiteSpace(RunningLotsSearchText);

        public bool ShowCrossDemandModal { get; set; } = false;
        public bool IsCrossDemandLoading { get; set; } = false;
        public string ActiveForgingCode { get; set; } = string.Empty;
        public List<ForgingCrossDemandItem> CrossDemandItems { get; set; } = new();

        protected static string ToCssPercent(double value) =>
            Math.Clamp(value, 0.0, 100.0).ToString("0.#", CultureInfo.InvariantCulture) + "%";

        private static string EscapeCrystal(string? value) =>
            (value ?? string.Empty).Replace("'", "''");

        private static string EscapeCsv(string? value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        private static string SafeFileToken(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "Item";
            var chars = raw.Where(c => char.IsLetterOrDigit(c) || c == '-' || c == '_').ToArray();
            return chars.Length > 0 ? new string(chars) : "Item";
        }

        protected override async Task OnInitializedAsync()
        {
            try
            {
                IsLoading = true;
                var customersTask = DashboardService.GetCustomersAsync();
                var articlesTask = DashboardService.GetArticlesAsync(SelectedCustCode, SelectedCountry);
                await Task.WhenAll(customersTask, articlesTask);

                Customers = await customersTask;
                _cachedArticles = await articlesTask;
                _cachedArticlesCustCode = SelectedCustCode;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to load customers: {ex.Message}");
            }
            finally
            {
                IsLoading = false;
            }
        }

        private async Task EnsureArticlesCachedAsync()
        {
            if (_cachedArticlesCustCode == SelectedCustCode)
                return;

            _cachedArticles = await DashboardService.GetArticlesAsync(SelectedCustCode, SelectedCountry);
            _cachedArticlesCustCode = SelectedCustCode;
        }

        public async Task OnCustomerChanged()
        {
            SelectedArticle = null;
            DashboardData = null;
            FilterOrderNo = null;
            SelectedCountry = "<Comp>";
            ElapsedLoadMs = 0;
            ClearRunningLotsFilters();

            try
            {
                _cachedArticles = await DashboardService.GetArticlesAsync(SelectedCustCode, SelectedCountry);
                _cachedArticlesCustCode = SelectedCustCode;
            }
            catch (Exception ex)
            {
                _cachedArticles = new();
                _cachedArticlesCustCode = null;
                NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to load articles: {ex.Message}");
            }
        }

        public async Task<IEnumerable<LookupItemString>> SearchArticles(string searchText)
        {
            try
            {
                await EnsureArticlesCachedAsync();

                if (string.IsNullOrWhiteSpace(searchText))
                    return _cachedArticles.Take(200);

                string term = searchText.Trim();
                return _cachedArticles
                    .Where(x => x.Name.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                                x.Id.Contains(term, StringComparison.OrdinalIgnoreCase))
                    .Take(200);
            }
            catch
            {
                return Enumerable.Empty<LookupItemString>();
            }
        }

        public async Task OnArticleChanged()
        {
            FilterOrderNo = null;
            ClearRunningLotsFilters();
            await RefreshDashboardAsync();
        }

        public async Task RefreshDashboardAsync()
        {
            if (SelectedArticle == null || string.IsNullOrWhiteSpace(SelectedArticle.Id))
            {
                DashboardData = null;
                ElapsedLoadMs = 0;
                return;
            }

            var sw = Stopwatch.StartNew();
            try
            {
                IsLoading = true;
                DashboardData = await DashboardService.GetDashboardDataAsync(SelectedArticle.Id, FilterOrderNo);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to load dashboard data: {ex.Message}");
            }
            finally
            {
                sw.Stop();
                ElapsedLoadMs = sw.ElapsedMilliseconds;
                IsLoading = false;
            }
        }

        public async Task JumpToArticleAsync(string itemId)
        {
            if (string.IsNullOrWhiteSpace(itemId)) return;

            ShowCrossDemandModal = false;
            FilterOrderNo = null;
            ClearRunningLotsFilters();

            if (SelectedCustCode != "0")
            {
                SelectedCustCode = "0";
                SelectedCountry = "<Comp>";
                try
                {
                    await EnsureArticlesCachedAsync();
                }
                catch { }
            }

            var match = _cachedArticles.FirstOrDefault(x => string.Equals(x.Id, itemId, StringComparison.OrdinalIgnoreCase));
            SelectedArticle = match ?? new LookupItemString { Id = itemId, Name = $"{{{itemId}}} {itemId}" };
            await RefreshDashboardAsync();
        }

        public void NavigateToVisualDashboard()
        {
            NavigationManager.NavigateTo("/dashboards/production-planning-visual");
        }

        public async Task OnOrderRowClicked(string orderNo)
        {
            if (FilterOrderNo == orderNo)
                FilterOrderNo = null;
            else
                FilterOrderNo = orderNo;

            await RefreshDashboardAsync();
        }

        public async Task FilterByOrderNoFromContext(CustOrderDemandItem? order)
        {
            if (order == null) return;
            FilterOrderNo = order.OrderNo;
            await RefreshDashboardAsync();
        }

        public async Task ClearOrderFilter()
        {
            FilterOrderNo = null;
            await RefreshDashboardAsync();
        }

        public async Task OpenCrossDemandModal(long rmid, string materialCode)
        {
            if (rmid == 0 || SelectedArticle == null) return;

            ActiveForgingCode = materialCode;
            CrossDemandItems = new();
            ShowCrossDemandModal = true;
            IsCrossDemandLoading = true;

            try
            {
                CrossDemandItems = await DashboardService.GetForgingCrossDemandAsync(rmid, SelectedArticle.Id);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to fetch competing demand: {ex.Message}");
            }
            finally
            {
                IsCrossDemandLoading = false;
            }
        }

        public async Task ToggleForgingStatus(ForgingRawMaterialItem? forg)
        {
            if (forg == null || SelectedArticle == null) return;

            try
            {
                bool newInactive = !forg.IsInactive;
                bool ok = await DashboardService.ToggleForgingFunctionalStatusAsync(SelectedArticle.Id, forg.RMID, newInactive);
                if (ok)
                {
                    forg.IsInactive = newInactive;
                    NotificationService.Notify(NotificationSeverity.Success, "Updated", $"Forging status updated to {(newInactive ? "Inactive" : "Active")}.");
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to update forging status: {ex.Message}");
            }
        }

        public async Task CloseLotPrompt(string? lotNo)
        {
            if (string.IsNullOrWhiteSpace(lotNo)) return;

            bool isAuthorized = await SecurityService.VerifyActionAsync("Close_Lot");
            if (!isAuthorized) return;

            bool? confirmed = await DialogService.Confirm($"Are you sure you want to close Lot #{lotNo}?", "Close Production Lot",
                new ConfirmOptions { OkButtonText = "Yes, Close Lot", CancelButtonText = "Cancel" });

            if (confirmed == true)
            {
                try
                {
                    string currentUser = await GetCurrentUserNameAsync();
                    bool ok = await DashboardService.CloseLotAsync(lotNo, currentUser, Environment.MachineName);
                    if (ok)
                    {
                        NotificationService.Notify(NotificationSeverity.Success, "Closed", $"Lot #{lotNo} has been closed.");
                        await RefreshDashboardAsync();
                    }
                    else
                    {
                        NotificationService.Notify(NotificationSeverity.Info, "Already Closed", $"Lot #{lotNo} was already closed.");
                        await RefreshDashboardAsync();
                    }
                }
                catch (Exception ex)
                {
                    NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to close lot: {ex.Message}");
                }
            }
        }

        public async Task CloseMakerPOPrompt(long entryId)
        {
            if (entryId == 0) return;

            bool isAuthorized = await SecurityService.VerifyActionAsync("CloseMakerPO");
            if (!isAuthorized) return;

            bool? confirmed = await DialogService.Confirm("Are you sure you want to close this Maker Purchase Order?", "Close Maker PO",
                new ConfirmOptions { OkButtonText = "Yes, Close PO", CancelButtonText = "Cancel" });

            if (confirmed == true)
            {
                try
                {
                    bool ok = await DashboardService.ClosePOAsync(entryId);
                    if (ok)
                    {
                        NotificationService.Notify(NotificationSeverity.Success, "Closed", "Maker PO has been closed.");
                        await RefreshDashboardAsync();
                    }
                }
                catch (Exception ex)
                {
                    NotificationService.Notify(NotificationSeverity.Error, "Error", $"Failed to close PO: {ex.Message}");
                }
            }
        }

        // ── CSV EXPORT HANDLERS ──────────────────────────────────────────────

        public async Task ExportOrdersCsvAsync()
        {
            if (DashboardData == null || !DashboardData.CustomerOrders.Any()) return;

            var sb = new StringBuilder();
            sb.AppendLine("Customer,OrderNo,InternalRefNo,OrderDate,OrderQty,ShippedQty,UnshippedQty,DeliveryDate,Urgent,Remarks");
            foreach (var o in DashboardData.CustomerOrders)
            {
                sb.AppendLine(string.Join(",",
                    EscapeCsv(o.CustCode),
                    EscapeCsv(o.OrderNo),
                    EscapeCsv(o.InternalRefNo),
                    EscapeCsv(o.DT?.ToString("yyyy-MM-dd")),
                    o.Qty.ToString(CultureInfo.InvariantCulture),
                    o.ShippedQty.ToString(CultureInfo.InvariantCulture),
                    o.UnshippedQty.ToString(CultureInfo.InvariantCulture),
                    EscapeCsv(o.DeliveryDT?.ToString("yyyy-MM-dd")),
                    o.IsUrgent ? "Yes" : "No",
                    EscapeCsv(o.Remarks)));
            }

            await DownloadCsvAsync($"PP_Orders_{SafeFileToken(DashboardData.ItemCode)}_{DateTime.Now:yyyyMMdd_HHmm}.csv", sb.ToString());
        }

        public async Task ExportRunningLotsCsvAsync()
        {
            if (DashboardData == null) return;
            var rows = GetFilteredRunningLots().ToList();
            if (!rows.Any()) return;

            var sb = new StringBuilder();
            sb.AppendLine("LotNo,Type,Stage,Qty,OrderNo,InternalRefNo,Customer,Date,Origin");
            foreach (var lot in rows)
            {
                sb.AppendLine(string.Join(",",
                    EscapeCsv(lot.LotNo),
                    EscapeCsv(lot.LotTypeDisplay),
                    EscapeCsv(lot.Description),
                    lot.Qty.ToString(CultureInfo.InvariantCulture),
                    EscapeCsv(lot.OrderNo),
                    EscapeCsv(lot.InternalRefNo),
                    EscapeCsv(lot.CustCode),
                    EscapeCsv((lot.DT ?? lot.R2InDT)?.ToString("yyyy-MM-dd")),
                    EscapeCsv(lot.OriginType)));
            }

            await DownloadCsvAsync($"PP_RunningLots_{SafeFileToken(DashboardData.ItemCode)}_{DateTime.Now:yyyyMMdd_HHmm}.csv", sb.ToString());
        }

        public async Task ExportOpenPOsCsvAsync()
        {
            if (DashboardData == null || !DashboardData.OpenPOs.Any()) return;

            var sb = new StringBuilder();
            sb.AppendLine("ReceiptID,MakerName,OrderNo,InternalRefNo,Qty,ReturnDate,Overdue,MasterPONo");
            foreach (var po in DashboardData.OpenPOs)
            {
                sb.AppendLine(string.Join(",",
                    EscapeCsv(po.ReceiptID),
                    EscapeCsv(po.MakerName),
                    EscapeCsv(po.OrderNo),
                    EscapeCsv(po.InternalRefNo),
                    po.Qty.ToString(CultureInfo.InvariantCulture),
                    EscapeCsv(po.ReturnDT?.ToString("yyyy-MM-dd")),
                    po.IsOverdue ? "Yes" : "No",
                    EscapeCsv(po.MasterPONo)));
            }

            await DownloadCsvAsync($"PP_OpenPOs_{SafeFileToken(DashboardData.ItemCode)}_{DateTime.Now:yyyyMMdd_HHmm}.csv", sb.ToString());
        }

        private async Task DownloadCsvAsync(string fileName, string content)
        {
            try
            {
                await JSRuntime.InvokeVoidAsync("inventoryOneClickChart.downloadCsv", fileName, content);
            }
            catch (JSDisconnectedException)
            {
                // Circuit closed; safe to ignore
            }
        }

        // ── REPORT & ACTION HANDLERS ─────────────────────────────────────────

        public async Task PrintSpecs()
        {
            if (SelectedArticle == null) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.ItemSpecification,
                    SelectionFormula = $"{{Items.ItemID}}='{EscapeCrystal(SelectedArticle.Id)}'"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintDetailSpecs()
        {
            if (SelectedArticle == null) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.ItemSpecification_Detail,
                    SelectionFormula = $"{{Items.ItemID}}='{EscapeCrystal(SelectedArticle.Id)}'"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        private async Task<string> GetCurrentUserNameAsync()
        {
            try
            {
                if (AuthenticationStateProvider != null)
                {
                    var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                    return authState?.User?.Identity?.Name ?? Environment.UserName;
                }
            }
            catch { }
            return Environment.UserName;
        }

        public async Task PrintOrderBalance(string? orderNo)
        {
            if (string.IsNullOrWhiteSpace(orderNo)) return;
            try
            {
                string userName = await GetCurrentUserNameAsync();
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Export.ProdOrderWrangler,
                    SelectionFormula = $"{{CustOrders.OrderNo}}='{EscapeCrystal(orderNo)}' AND {{CustOrders.Qty}}>{{CustOrders.ShippedQty}}",
                    Parameters = new Dictionary<string, object>
                    {
                        { "@OrderNo", orderNo }
                    },
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "UserName", $"'{EscapeCrystal(userName)}'" }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintOrderPlanningReportR1(string? orderNo, bool r1)
        {
            if (string.IsNullOrWhiteSpace(orderNo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Export.OrderPlanningReport,
                    Parameters = new Dictionary<string, object>
                    {
                        { "@OrderNo", orderNo },
                        { "@FromItems", false },
                        { "@DTFrom", DateTime.Today.ToString("yyyy-MM-dd") },
                        { "@DTTo", DateTime.Today.ToString("yyyy-MM-dd") },
                        { "@CustCode", "" },
                        { "@Country", "" },
                        { "@NoDelivery", false },
                        { "@Both", false },
                        { "@ItemCode", "0" },
                        { "@Urgent", false },
                        { "@GroupID", 0 },
                        { "@templist_refid", 0 },
                        { "@TempList_RefID", 0 }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintOrderStatus(string? orderNo)
        {
            if (string.IsNullOrWhiteSpace(orderNo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Export.ProdOrderStatus,
                    Parameters = new Dictionary<string, object> { { "@OrderNo", orderNo } }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintPTC(string? lotNo, bool mini)
        {
            if (string.IsNullOrWhiteSpace(lotNo)) return;
            try
            {
                await ReportNavigationService.PrintPtcAsync(lotNo, mini ? PtcReportVariant.Mini : PtcReportVariant.Standard);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintPTCWithPrice(string? lotNo)
        {
            if (string.IsNullOrWhiteSpace(lotNo)) return;
            try
            {
                await ReportNavigationService.PrintPtcAsync(lotNo, PtcReportVariant.WithPrice);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintRunningLotsReport()
        {
            if (SelectedArticle == null) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.PPDashBoard_RunningLots,
                    SelectionFormula = $"{{VRunningLots_Simple.ItemCode}}='{EscapeCrystal(SelectedArticle.Id)}'"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintFinishStoreLots()
        {
            if (SelectedArticle == null) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.PPDashBoard_FinishStoreLots,
                    SelectionFormula = $"{{VItemsWithShelfWiseStock.ItemID}}='{EscapeCrystal(SelectedArticle.Id)}'"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintMakerPO(string? masterPONo)
        {
            await PrintMasterPOMaker(masterPONo);
        }

        public async Task PrintMasterPOOffice(string? masterPONo)
        {
            if (string.IsNullOrWhiteSpace(masterPONo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.IssList,
                    SelectionFormula = $"{{VendIssued.MasterPONo}} = '{EscapeCrystal(masterPONo)}'",
                    FormulaValues = new Dictionary<string, object> { { "Copy", "'OFFICE COPY'" } }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintMasterPOMaker(string? masterPONo)
        {
            if (string.IsNullOrWhiteSpace(masterPONo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.IssList,
                    SelectionFormula = $"{{VendIssued.MasterPONo}} = '{EscapeCrystal(masterPONo)}'",
                    FormulaValues = new Dictionary<string, object> { { "Copy", "'MAKER COPY'" } }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintMasterPOAccounts(string? masterPONo)
        {
            if (string.IsNullOrWhiteSpace(masterPONo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.IssList,
                    SelectionFormula = $"{{VendIssued.MasterPONo}} = '{EscapeCrystal(masterPONo)}'",
                    FormulaValues = new Dictionary<string, object> { { "Copy", "'ACCOUNTS COPY'" } }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintMasterPOHideRate(string? masterPONo)
        {
            if (string.IsNullOrWhiteSpace(masterPONo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.IssList,
                    SelectionFormula = $"{{VendIssued.MasterPONo}} = '{EscapeCrystal(masterPONo)}'",
                    FormulaValues = new Dictionary<string, object> { { "HideRate", true } }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintMasterPOStatus(string? masterPONo)
        {
            if (string.IsNullOrWhiteSpace(masterPONo)) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.MasterPOStatus,
                    SelectionFormula = $"{{VendIssued.MasterPONo}} = '{EscapeCrystal(masterPONo)}'"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintRMLinkedReport()
        {
            if (SelectedArticle == null) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.PPDashBoard_RMLinkedLots,
                    SelectionFormula = $"{{ItemsRMComp.ItemID}}='{EscapeCrystal(SelectedArticle.Id)}' AND {{VMaterialLocationWiseBalances.ShelfQty}}>0"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task PrintComplaint(long entryId)
        {
            if (entryId == 0) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.QMS.CustomerComplaint,
                    SelectionFormula = $"{{CustomerComplaints.EntryID}}={entryId}"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }

        public async Task ShowItemPicture()
        {
            if (SelectedArticle == null || string.IsNullOrWhiteSpace(SelectedArticle.Id)) return;
            await LoadMediaFromItemsAsync("ItemPic", $"Item Picture — {SelectedArticle.Id}", $"{SafeFileToken(SelectedArticle.Id)}_Picture");
        }

        public async Task ShowTechnicalDrawing()
        {
            if (SelectedArticle == null || string.IsNullOrWhiteSpace(SelectedArticle.Id)) return;
            await LoadMediaFromItemsAsync("TechnicalDrawing", $"Technical Drawing — {SelectedArticle.Id}", $"{SafeFileToken(SelectedArticle.Id)}_TechDraw");
        }

        private async Task LoadMediaFromItemsAsync(string columnName, string title, string baseFileName)
        {
            try
            {
                string safeItemId = EscapeCrystal(SelectedArticle!.Id);
                var bytes = await DbHelper.GetSingleValueAsync<byte[]>(columnName, "Items", $"WHERE ItemID = '{safeItemId}'");
                if (bytes == null || bytes.Length == 0)
                {
                    NotificationService.Notify(NotificationSeverity.Warning, "Not Found", $"No {title.Split('—')[0].Trim().ToLowerInvariant()} found for article {SelectedArticle.Id}.");
                    return;
                }

                string mime = DetectMimeType(bytes, out string ext, out bool isPdf);
                MediaModalTitle = title;
                MediaIsPdf = isPdf;
                MediaDataUrl = $"data:{mime};base64,{Convert.ToBase64String(bytes)}";
                MediaFileName = $"{baseFileName}.{ext}";
                ShowMediaModal = true;
                StateHasChanged();
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Load Failed", $"Could not load {title}: {ex.Message}");
            }
        }

        private static string DetectMimeType(byte[] bytes, out string ext, out bool isPdf)
        {
            if (bytes.Length >= 4 && bytes[0] == 0x25 && bytes[1] == 0x50 && bytes[2] == 0x44 && bytes[3] == 0x46)
            {
                ext = "pdf"; isPdf = true; return "application/pdf";
            }
            isPdf = false;
            if (bytes.Length >= 8 && bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47)
            {
                ext = "png"; return "image/png";
            }
            if (bytes.Length >= 3 && bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46)
            {
                ext = "gif"; return "image/gif";
            }
            if (bytes.Length >= 2 && bytes[0] == 0x42 && bytes[1] == 0x4D)
            {
                ext = "bmp"; return "image/bmp";
            }
            ext = "jpg";
            return "image/jpeg";
        }

        public async Task OpenDurationModal()
        {
            if (SelectedArticle == null) return;
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.ItemWiseAvgProcessDuration,
                    Parameters = new Dictionary<string, object>
                    {
                        { "@ItemID", SelectedArticle.Id },
                        { "@DTFrom", DateTime.Today.AddYears(-1) },
                        { "@DTTo", DateTime.Today }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message);
            }
        }
    }
}
