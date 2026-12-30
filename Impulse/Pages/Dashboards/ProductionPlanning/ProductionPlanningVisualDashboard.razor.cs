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
    public class ChartDataPoint
    {
        public string Category { get; set; } = string.Empty;
        public double Value { get; set; }
        public string SubText { get; set; } = string.Empty;
        public string Color { get; set; } = string.Empty;
    }

    public class StageWipChartPoint
    {
        public string StageName { get; set; } = string.Empty;
        public double Quantity { get; set; }
        public int LotCount { get; set; }
        public long ProcessID { get; set; }
        public double PercentageOfTotal { get; set; }
    }

    public class MakerLoadChartPoint
    {
        public string MakerName { get; set; } = string.Empty;
        public double Quantity { get; set; }
        public int PoCount { get; set; }
        public bool HasOverdue { get; set; }
        public int OverdueCount { get; set; }
        public double PercentageOfTotal { get; set; }
    }

    public class DeliveryTimelineChartPoint
    {
        public string TimelineBucket { get; set; } = string.Empty;
        public string BadgeClass { get; set; } = string.Empty;
        public string IconClass { get; set; } = string.Empty;
        public string BarColor { get; set; } = string.Empty;
        public double Quantity { get; set; }
        public int OrderCount { get; set; }
        public double PercentageOfDemand { get; set; }
    }

    public partial class ProductionPlanningVisualDashboard : ComponentBase, IAsyncDisposable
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

        // Slicer Filters (NO Country dropdown per user preference)
        public List<LookupItemString> Customers { get; set; } = new();
        public string SelectedCustCode { get; set; } = "0";
        public string SelectedCountry { get; set; } = "<Comp>";

        // Cached articles per Customer so SearchArticles never hits SQL per keystroke
        private List<LookupItemString> _cachedArticles = new();
        private string? _cachedArticlesCustCode;

        public LookupItemString? SelectedArticle { get; set; }
        public string? FilterOrderNo { get; set; }
        public string? SelectedStageFilter { get; set; }
        public DateTime? RunningLotsFromDate { get; set; }
        public DateTime? RunningLotsToDate { get; set; }
        public string RunningLotsTypeFilter { get; set; } = "All"; // "All", "Regular", "Rework"
        public string RunningLotsSearchText { get; set; } = string.Empty;

        public ProductionPlanningDashboardData? DashboardData { get; set; }
        public bool IsLoading { get; set; } = false;
        public long ElapsedLoadMs { get; set; } = 0;

        // View Mode: 0 = Visuals Only, 1 = Split View (Visuals + Matrix), 2 = Matrix Only
        public int ActiveViewMode { get; set; } = 1;

        // Matrix Tab: 0 = Orders, 1 = WIP Lots, 2 = Maker POs, 3 = Inventory, 4 = Raw Material / Forgings, 5 = Routing & Rates, 6 = Quality / Complaints
        public int ActiveMatrixTab { get; set; } = 0;
        public int InventorySubTab { get; set; } = 0;

        // Cross-Demand Modal
        public bool ShowCrossDemandModal { get; set; } = false;
        public bool IsCrossDemandLoading { get; set; } = false;
        public string ActiveForgingCode { get; set; } = string.Empty;
        public List<ForgingCrossDemandItem> CrossDemandItems { get; set; } = new();

        // Visual Calculations & Metrics
        public double DemandCoveragePercent { get; set; } = 0;
        public List<StageWipChartPoint> StageWipChartData { get; set; } = new();
        public List<ChartDataPoint> InventoryDonutData { get; set; } = new();
        public List<MakerLoadChartPoint> MakerLoadChartData { get; set; } = new();
        public List<DeliveryTimelineChartPoint> DeliveryTimelineChartData { get; set; } = new();

        private bool _chartsDirty = false;
        private static readonly string[] ChartCanvasIds =
        {
            "ppv-coverage-gauge",
            "ppv-inventory-donut"
        };

        protected static string ToCssPercent(double value) =>
            Math.Clamp(value, 0.0, 100.0).ToString("0.#", CultureInfo.InvariantCulture) + "%";

        private static string EscapeCrystal(string? value) =>
            (value ?? string.Empty).Replace("'", "''");

        private static string EscapeCsv(string? value) =>
            string.IsNullOrEmpty(value) ? string.Empty : "\"" + value.Replace("\"", "\"\"") + "\"";

        private static string SafeFileToken(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "Item";
            var chars = raw.Where(c => char.IsLetterOrDigit(c) || c == '-' || c == '_').ToArray();
            return chars.Length > 0 ? new string(chars) : "Item";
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
            SelectedStageFilter = null;
        }

        public bool HasActiveRunningLotsFilters =>
            RunningLotsFromDate.HasValue ||
            RunningLotsToDate.HasValue ||
            RunningLotsTypeFilter != "All" ||
            !string.IsNullOrWhiteSpace(RunningLotsSearchText) ||
            !string.IsNullOrWhiteSpace(SelectedStageFilter);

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

        protected override async Task OnAfterRenderAsync(bool firstRender)
        {
            if (_chartsDirty && DashboardData != null && !string.IsNullOrEmpty(DashboardData.ItemCode) && (ActiveViewMode == 0 || ActiveViewMode == 1))
            {
                _chartsDirty = false;
                await RenderAllChartsAsync();
            }
        }

        public void SetViewMode(int mode)
        {
            if (ActiveViewMode == mode) return;
            ActiveViewMode = mode;
            if ((mode == 0 || mode == 1) && DashboardData != null && !string.IsNullOrEmpty(DashboardData.ItemCode))
            {
                _chartsDirty = true;
            }
        }

        public void NavigateToGridDashboard()
        {
            NavigationManager.NavigateTo("/dashboards/production-planning");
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
            ClearChartData();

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
                ClearChartData();
                return;
            }

            var sw = Stopwatch.StartNew();
            try
            {
                IsLoading = true;
                DashboardData = await DashboardService.GetDashboardDataAsync(SelectedArticle.Id, FilterOrderNo);
                BuildChartProjections();
                _chartsDirty = true;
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
                try { await EnsureArticlesCachedAsync(); } catch { }
            }

            var match = _cachedArticles.FirstOrDefault(x => string.Equals(x.Id, itemId, StringComparison.OrdinalIgnoreCase));
            SelectedArticle = match ?? new LookupItemString { Id = itemId, Name = $"{{{itemId}}} {itemId}" };
            await RefreshDashboardAsync();
        }

        private void ClearChartData()
        {
            DemandCoveragePercent = 0;
            StageWipChartData.Clear();
            InventoryDonutData.Clear();
            MakerLoadChartData.Clear();
            DeliveryTimelineChartData.Clear();
        }

        private async Task RenderAllChartsAsync()
        {
            try
            {
                // 1. Demand Coverage Smooth 180° Arc Gauge
                string covColor = DemandCoveragePercent >= 100 ? "#10b981"
                    : (DemandCoveragePercent >= 50 ? "#f59e0b" : "#f43f5e");
                await JSRuntime.InvokeVoidAsync("executiveCharts.renderGauge", "ppv-coverage-gauge", new
                {
                    value = Math.Min(100.0, DemandCoveragePercent),
                    max = 100,
                    activeColor = covColor,
                    trackColor = "#e2e8f0"
                });

                // 2. Multi-Tier Inventory Thin-Ring Donut
                if (InventoryDonutData.Any())
                {
                    await JSRuntime.InvokeVoidAsync("executiveCharts.renderDonut", "ppv-inventory-donut", new
                    {
                        labels = InventoryDonutData.Select(x => x.Category).ToArray(),
                        values = InventoryDonutData.Select(x => x.Value).ToArray(),
                        colors = InventoryDonutData.Select(x => x.Color).ToArray(),
                        valueFormat = "units"
                    });
                }
                else
                {
                    await JSRuntime.InvokeVoidAsync("executiveCharts.destroy", "ppv-inventory-donut");
                }
            }
            catch (JSDisconnectedException) { }
            catch (TaskCanceledException) { }
        }

        private void BuildChartProjections()
        {
            ClearChartData();
            if (DashboardData == null) return;

            var sum = DashboardData.Summary;

            // 1. Demand Coverage Ratio
            if (sum.EffectiveDemand > 0)
                DemandCoveragePercent = Math.Round(((double)sum.TotalSuppliesInPipeline / sum.EffectiveDemand) * 100.0, 1);
            else
                DemandCoveragePercent = sum.TotalSuppliesInPipeline > 0 ? 100.0 : 0;

            // 2. Shop Floor WIP Bottleneck Distribution
            double totalWip = sum.TotalRunningLots > 0 ? sum.TotalRunningLots : 1;
            StageWipChartData = DashboardData.RunningLots
                .GroupBy(x => string.IsNullOrWhiteSpace(x.Description) ? "General Processing" : x.Description.Trim())
                .Select(g => new StageWipChartPoint
                {
                    StageName = g.Key,
                    Quantity = g.Sum(x => x.Qty),
                    LotCount = g.Count(),
                    ProcessID = g.FirstOrDefault()?.ProcessID ?? 0,
                    PercentageOfTotal = Math.Round(((double)g.Sum(x => x.Qty) / totalWip) * 100.0, 1)
                })
                .OrderByDescending(x => x.Quantity)
                .ToList();

            // 3. Multi-Tier Inventory Donut (AWM-Finance palette)
            var invList = new List<ChartDataPoint>();
            if (sum.TotalRFStock > 0)
                invList.Add(new ChartDataPoint { Category = "Ready Finish", Value = sum.TotalRFStock, Color = "#10b981" });
            if (DashboardData.ReadyFinishLookalikes.Any())
                invList.Add(new ChartDataPoint { Category = "RF Lookalikes", Value = DashboardData.ReadyFinishLookalikes.Sum(x => x.NetQty), Color = "#34d399" });
            if (sum.TotalSFStock > 0)
                invList.Add(new ChartDataPoint { Category = "Semi-Finish", Value = sum.TotalSFStock, Color = "#06b6d4" });
            if (DashboardData.SemiFinishLookalikes.Any())
                invList.Add(new ChartDataPoint { Category = "SF Lookalikes", Value = DashboardData.SemiFinishLookalikes.Sum(x => x.Qty), Color = "#6366f1" });
            if (sum.TotalForging > 0)
                invList.Add(new ChartDataPoint { Category = "Forgings / RM", Value = sum.TotalForging, Color = "#f59e0b" });
            InventoryDonutData = invList;

            // 4. Maker Subcontractor Load Distribution
            double totalPoQty = sum.TotalOpenPO > 0 ? sum.TotalOpenPO : 1;
            MakerLoadChartData = DashboardData.OpenPOs
                .GroupBy(x => string.IsNullOrWhiteSpace(x.MakerName) ? "Unassigned Maker" : x.MakerName.Trim())
                .Select(g => new MakerLoadChartPoint
                {
                    MakerName = g.Key,
                    Quantity = g.Sum(x => x.Qty),
                    PoCount = g.Count(),
                    HasOverdue = g.Any(x => x.IsOverdue),
                    OverdueCount = g.Count(x => x.IsOverdue),
                    PercentageOfTotal = Math.Round(((double)g.Sum(x => x.Qty) / totalPoQty) * 100.0, 1)
                })
                .OrderByDescending(x => x.Quantity)
                .ToList();

            // 5. Delivery Timeline Schedule Urgency
            var today = DateTime.Today;
            double effectiveDemand = sum.TotalCustOrders > 0 ? sum.TotalCustOrders : 1;

            var overdueOrders = DashboardData.CustomerOrders.Where(x => x.DeliveryDT.HasValue && x.DeliveryDT.Value.Date < today).ToList();
            var next30Days = DashboardData.CustomerOrders.Where(x => x.DeliveryDT.HasValue && x.DeliveryDT.Value.Date >= today && x.DeliveryDT.Value.Date <= today.AddDays(30)).ToList();
            var next60Days = DashboardData.CustomerOrders.Where(x => x.DeliveryDT.HasValue && x.DeliveryDT.Value.Date > today.AddDays(30) && x.DeliveryDT.Value.Date <= today.AddDays(60)).ToList();
            var beyond60Days = DashboardData.CustomerOrders.Where(x => !x.DeliveryDT.HasValue || x.DeliveryDT.Value.Date > today.AddDays(60)).ToList();

            var timelineList = new List<DeliveryTimelineChartPoint>();
            if (overdueOrders.Any())
            {
                long qty = overdueOrders.Sum(x => x.UnshippedQty);
                timelineList.Add(new DeliveryTimelineChartPoint
                {
                    TimelineBucket = "Overdue / Critical",
                    BadgeClass = "bg-danger-subtle text-danger border border-danger-subtle",
                    IconClass = "fas fa-triangle-exclamation text-danger",
                    BarColor = "#f43f5e",
                    Quantity = qty,
                    OrderCount = overdueOrders.Count,
                    PercentageOfDemand = Math.Round(((double)qty / effectiveDemand) * 100.0, 1)
                });
            }
            if (next30Days.Any())
            {
                long qty = next30Days.Sum(x => x.UnshippedQty);
                timelineList.Add(new DeliveryTimelineChartPoint
                {
                    TimelineBucket = "Next 30 Days",
                    BadgeClass = "bg-warning-subtle text-warning-emphasis border border-warning-subtle",
                    IconClass = "fas fa-bolt text-warning",
                    BarColor = "#f59e0b",
                    Quantity = qty,
                    OrderCount = next30Days.Count,
                    PercentageOfDemand = Math.Round(((double)qty / effectiveDemand) * 100.0, 1)
                });
            }
            if (next60Days.Any())
            {
                long qty = next60Days.Sum(x => x.UnshippedQty);
                timelineList.Add(new DeliveryTimelineChartPoint
                {
                    TimelineBucket = "31 to 60 Days",
                    BadgeClass = "bg-info-subtle text-info-emphasis border border-info-subtle",
                    IconClass = "fas fa-calendar-days text-info",
                    BarColor = "#06b6d4",
                    Quantity = qty,
                    OrderCount = next60Days.Count,
                    PercentageOfDemand = Math.Round(((double)qty / effectiveDemand) * 100.0, 1)
                });
            }
            if (beyond60Days.Any())
            {
                long qty = beyond60Days.Sum(x => x.UnshippedQty);
                timelineList.Add(new DeliveryTimelineChartPoint
                {
                    TimelineBucket = "60+ Days / Open",
                    BadgeClass = "bg-light text-secondary border",
                    IconClass = "fas fa-clock text-secondary",
                    BarColor = "#64748b",
                    Quantity = qty,
                    OrderCount = beyond60Days.Count,
                    PercentageOfDemand = Math.Round(((double)qty / effectiveDemand) * 100.0, 1)
                });
            }
            DeliveryTimelineChartData = timelineList;
        }

        // Cross-Filtering Interactions
        public async Task OnOrderRowClicked(string orderNo)
        {
            if (string.IsNullOrEmpty(orderNo)) return;
            FilterOrderNo = FilterOrderNo == orderNo ? null : orderNo;
            await RefreshDashboardAsync();
        }

        public async Task ClearOrderFilter()
        {
            FilterOrderNo = null;
            await RefreshDashboardAsync();
        }

        public void FilterByStage(string stageName)
        {
            if (SelectedStageFilter == stageName)
                SelectedStageFilter = null;
            else
            {
                SelectedStageFilter = stageName;
                if (ActiveViewMode == 0)
                    ActiveViewMode = 1;
                ActiveMatrixTab = 1;
            }
        }

        public void ClearStageFilter()
        {
            SelectedStageFilter = null;
        }

        public IEnumerable<RunningLotItem> GetFilteredRunningLots()
        {
            if (DashboardData?.RunningLots == null) return Enumerable.Empty<RunningLotItem>();

            var query = DashboardData.RunningLots.AsEnumerable();

            if (!string.IsNullOrWhiteSpace(SelectedStageFilter))
                query = query.Where(x => string.Equals(x.Description, SelectedStageFilter, StringComparison.OrdinalIgnoreCase));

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
                    EscapeCsv(o.CustCode), EscapeCsv(o.OrderNo), EscapeCsv(o.InternalRefNo),
                    EscapeCsv(o.DT?.ToString("yyyy-MM-dd")),
                    o.Qty.ToString(CultureInfo.InvariantCulture),
                    o.ShippedQty.ToString(CultureInfo.InvariantCulture),
                    o.UnshippedQty.ToString(CultureInfo.InvariantCulture),
                    EscapeCsv(o.DeliveryDT?.ToString("yyyy-MM-dd")),
                    o.IsUrgent ? "Yes" : "No", EscapeCsv(o.Remarks)));
            }
            await DownloadCsvAsync($"PPV_Orders_{SafeFileToken(DashboardData.ItemCode)}_{DateTime.Now:yyyyMMdd_HHmm}.csv", sb.ToString());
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
                    EscapeCsv(lot.LotNo), EscapeCsv(lot.LotTypeDisplay), EscapeCsv(lot.Description),
                    lot.Qty.ToString(CultureInfo.InvariantCulture),
                    EscapeCsv(lot.OrderNo), EscapeCsv(lot.InternalRefNo), EscapeCsv(lot.CustCode),
                    EscapeCsv((lot.DT ?? lot.R2InDT)?.ToString("yyyy-MM-dd")), EscapeCsv(lot.OriginType)));
            }
            await DownloadCsvAsync($"PPV_RunningLots_{SafeFileToken(DashboardData.ItemCode)}_{DateTime.Now:yyyyMMdd_HHmm}.csv", sb.ToString());
        }

        public async Task ExportOpenPOsCsvAsync()
        {
            if (DashboardData == null || !DashboardData.OpenPOs.Any()) return;

            var sb = new StringBuilder();
            sb.AppendLine("ReceiptID,MakerName,OrderNo,InternalRefNo,Qty,ReturnDate,Overdue,MasterPONo");
            foreach (var po in DashboardData.OpenPOs)
            {
                sb.AppendLine(string.Join(",",
                    EscapeCsv(po.ReceiptID), EscapeCsv(po.MakerName), EscapeCsv(po.OrderNo),
                    EscapeCsv(po.InternalRefNo), po.Qty.ToString(CultureInfo.InvariantCulture),
                    EscapeCsv(po.ReturnDT?.ToString("yyyy-MM-dd")),
                    po.IsOverdue ? "Yes" : "No", EscapeCsv(po.MasterPONo)));
            }
            await DownloadCsvAsync($"PPV_OpenPOs_{SafeFileToken(DashboardData.ItemCode)}_{DateTime.Now:yyyyMMdd_HHmm}.csv", sb.ToString());
        }

        private async Task DownloadCsvAsync(string fileName, string content)
        {
            try
            {
                await JSRuntime.InvokeVoidAsync("inventoryOneClickChart.downloadCsv", fileName, content);
            }
            catch (JSDisconnectedException) { }
        }

        // ── REPORT & ACTION HANDLERS (ReportNames.* constants) ───────────────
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
                    Parameters = new Dictionary<string, object> { { "@OrderNo", orderNo } },
                    FormulaValues = new Dictionary<string, object> { { "UserName", $"'{EscapeCrystal(userName)}'" } }
                });
            }
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
        }

        public async Task PrintPTC(string? lotNo, bool mini)
        {
            if (string.IsNullOrWhiteSpace(lotNo)) return;
            try { await ReportNavigationService.PrintPtcAsync(lotNo, mini ? PtcReportVariant.Mini : PtcReportVariant.Standard); }
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
        }

        public async Task PrintPTCWithPrice(string? lotNo)
        {
            if (string.IsNullOrWhiteSpace(lotNo)) return;
            try { await ReportNavigationService.PrintPtcAsync(lotNo, PtcReportVariant.WithPrice); }
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
        }

        public Task PrintMakerPO(string? masterPONo) => PrintMasterPOMaker(masterPONo);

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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Load Failed", $"Could not load {title}: {ex.Message}"); }
        }

        private static string DetectMimeType(byte[] bytes, out string ext, out bool isPdf)
        {
            if (bytes.Length >= 4 && bytes[0] == 0x25 && bytes[1] == 0x50 && bytes[2] == 0x44 && bytes[3] == 0x46)
            { ext = "pdf"; isPdf = true; return "application/pdf"; }
            isPdf = false;
            if (bytes.Length >= 8 && bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47)
            { ext = "png"; return "image/png"; }
            if (bytes.Length >= 3 && bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46)
            { ext = "gif"; return "image/gif"; }
            if (bytes.Length >= 2 && bytes[0] == 0x42 && bytes[1] == 0x4D)
            { ext = "bmp"; return "image/bmp"; }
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
            catch (Exception ex) { NotificationService.Notify(NotificationSeverity.Error, "Print Error", ex.Message); }
        }

        public async ValueTask DisposeAsync()
        {
            try
            {
                await JSRuntime.InvokeVoidAsync("executiveCharts.destroyAll", (object)ChartCanvasIds);
            }
            catch (JSDisconnectedException) { }
            catch (TaskCanceledException) { }
        }
    }
}
