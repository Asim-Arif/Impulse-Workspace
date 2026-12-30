using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ReportModels;
using DataAccessLibrary.Models.ViewModels.Dashboard;
using Impulse.Constants;
using Impulse.Services;
using Impulse.Services.Dashboard;
using Microsoft.AspNetCore.Components;
using Microsoft.JSInterop;
using Radzen;

namespace Impulse.Pages.Dashboards.CommandCenter
{
    public class FinancialAssetChartPoint
    {
        public string Category { get; set; } = string.Empty;
        public double Value { get; set; }
        public string Color { get; set; } = string.Empty;
    }

    public class ExportTurnoverChartPoint
    {
        public string Category { get; set; } = string.Empty;
        public double ValueInMillions { get; set; }
        public string FormattedValue { get; set; } = string.Empty;
        public string Color { get; set; } = string.Empty;
    }

    public class InventoryValuationChartPoint
    {
        public string TierName { get; set; } = string.Empty;
        public double ValueInMillions { get; set; }
        public long Quantity { get; set; }
        public string FormattedValue { get; set; } = string.Empty;
        public string Color { get; set; } = string.Empty;
        public int StockType { get; set; }
    }

    public class ManufacturingStationPoint
    {
        public string StationName { get; set; } = string.Empty;
        public int LotCount { get; set; }
        public long Quantity { get; set; }
        public double PercentageOfWip { get; set; }
        public long ProcessID { get; set; }
        public string Color { get; set; } = string.Empty;
        public string Icon { get; set; } = string.Empty;
    }

    public partial class CommandCenterVisualDashboard : ComponentBase, IAsyncDisposable
    {
        [Inject] public ICommandCenterDashboardService DashboardService { get; set; } = default!;
        [Inject] public IReportNavigationService ReportNavigationService { get; set; } = default!;
        [Inject] public NotificationService NotificationService { get; set; } = default!;
        [Inject] public NavigationManager NavigationManager { get; set; } = default!;
        [Inject] public IJSRuntime JSRuntime { get; set; } = default!;

        public CommandCenterDashboardData Data { get; set; } = new();
        public bool IsLoading { get; set; } = false;
        public bool IsDataLoaded { get; set; } = false;
        public long ElapsedLoadMs { get; set; } = 0;

        // View Mode: 0 = Visuals Cockpit, 1 = Executive Actions
        public int ActiveViewMode { get; set; } = 0;

        // Interactive AWM-Finance Chart Toggles & Cross-Highlight
        public bool ShowVolumeSeries { get; set; } = true;
        public bool ShowInvoicesSeries { get; set; } = true;
        public string? SelectedMonthLabel { get; set; }
        public bool ShowConfiguredStations { get; set; } = false;

        // Chart Projections (preserved for compatibility)
        public int SelectedTrendMetric { get; set; } = 0;
        public int SelectedBarMetric { get; set; } = 0;
        public List<FinancialAssetChartPoint> FinancialAssetChartData { get; set; } = new();
        public List<ExportTurnoverChartPoint> ExportTurnoverChartData { get; set; } = new();
        public List<InventoryValuationChartPoint> InventoryValuationChartData { get; set; } = new();
        public List<ManufacturingStationPoint> BottleneckStationsData { get; set; } = new();

        private bool _chartsDirty = false;
        private static readonly string[] ChartCanvasIds =
        {
            "ccv-export-line",
            "ccv-treasury-donut",
            "ccv-attendance-gauge",
            "ccv-inventory-donut"
        };

        // ── 2-Level Stock Drilldown Modal State ──────────────────────────────
        public bool IsStockModalOpen { get; set; } = false;
        public bool IsModalLoading { get; set; } = false;
        public string ModalStockTitle { get; set; } = "Inventory Valuation Breakdown";
        public int CurrentStockType { get; set; } = 0;
        public bool IsShowingItemDetail { get; set; } = false;
        public string SelectedGroupName { get; set; } = string.Empty;
        public int SelectedGroupID { get; set; } = 0;
        public string ModalSearchText { get; set; } = string.Empty;

        public List<StockGroupSummaryItem> GroupSummaries { get; set; } = new();
        public List<StockGroupItemDetail> ItemDetails { get; set; } = new();

        public IEnumerable<StockGroupSummaryItem> FilteredGroupSummary =>
            string.IsNullOrWhiteSpace(ModalSearchText)
                ? GroupSummaries
                : GroupSummaries.Where(x => x.GroupName.Contains(ModalSearchText, StringComparison.OrdinalIgnoreCase));

        public IEnumerable<StockGroupItemDetail> FilteredItemDetails =>
            string.IsNullOrWhiteSpace(ModalSearchText)
                ? ItemDetails
                : ItemDetails.Where(x =>
                    x.ItemID.Contains(ModalSearchText, StringComparison.OrdinalIgnoreCase) ||
                    x.ItemName.Contains(ModalSearchText, StringComparison.OrdinalIgnoreCase));

        public MonthlyExportSalesTrendItem? SelectedMonthData =>
            string.IsNullOrEmpty(SelectedMonthLabel)
                ? null
                : Data.Export.MonthlyTrend?.FirstOrDefault(x => x.MonthLabel == SelectedMonthLabel);

        protected override async Task OnInitializedAsync()
        {
            await RefreshDataAsync();
        }

        protected override async Task OnAfterRenderAsync(bool firstRender)
        {
            if (_chartsDirty && IsDataLoaded && ActiveViewMode == 0)
            {
                _chartsDirty = false;
                await RenderAllChartsAsync();
            }
        }

        public async Task RefreshDataAsync()
        {
            IsLoading = true;
            var sw = Stopwatch.StartNew();
            try
            {
                Data = await DashboardService.GetCommandCenterDataAsync(includeMonthlyTrend: true);
                BuildVisualProjections();
                IsDataLoaded = true;
                if (!string.IsNullOrEmpty(SelectedMonthLabel) &&
                    (Data.Export.MonthlyTrend == null || !Data.Export.MonthlyTrend.Any(x => x.MonthLabel == SelectedMonthLabel)))
                {
                    SelectedMonthLabel = null;
                }
                _chartsDirty = true;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Command Center Sync Error",
                    Detail = ex.Message,
                    Duration = 4000
                });
            }
            finally
            {
                sw.Stop();
                ElapsedLoadMs = sw.ElapsedMilliseconds;
                IsLoading = false;
            }
        }

        public void SetViewMode(int mode)
        {
            if (ActiveViewMode == mode) return;
            ActiveViewMode = mode;
            if (mode == 0 && IsDataLoaded)
            {
                _chartsDirty = true;
            }
        }

        public void ToggleVolumeSeries()
        {
            ShowVolumeSeries = !ShowVolumeSeries;
            if (!ShowVolumeSeries && !ShowInvoicesSeries)
                ShowInvoicesSeries = true;
            _chartsDirty = true;
        }

        public void ToggleInvoicesSeries()
        {
            ShowInvoicesSeries = !ShowInvoicesSeries;
            if (!ShowVolumeSeries && !ShowInvoicesSeries)
                ShowVolumeSeries = true;
            _chartsDirty = true;
        }

        public void ToggleMonthHighlight(string monthLabel)
        {
            SelectedMonthLabel = SelectedMonthLabel == monthLabel ? null : monthLabel;
        }

        public void NavigateToGridDashboard()
        {
            NavigationManager.NavigateTo("/dashboards/command-center");
        }

        private async Task RenderAllChartsAsync()
        {
            try
            {
                // 1. 12-Month Export Smooth Area/Line Chart (AWM-Finance MonthlyLineChart style)
                if (Data.Export.MonthlyTrend != null && Data.Export.MonthlyTrend.Any())
                {
                    var datasets = new List<object>();
                    if (ShowVolumeSeries)
                    {
                        datasets.Add(new
                        {
                            label = "Shipped Volume",
                            data = Data.Export.MonthlyTrend.Select(x => x.TotalShippedQty).ToArray(),
                            color = "#6366f1",
                            rgb = "99, 102, 241",
                            fill = true,
                            dashed = false,
                            topAlpha = 0.16,
                            yAxisID = "y",
                            valueFormat = "units"
                        });
                    }
                    if (ShowInvoicesSeries)
                    {
                        datasets.Add(new
                        {
                            label = "Invoices",
                            data = Data.Export.MonthlyTrend.Select(x => x.InvoiceCount).ToArray(),
                            color = "#10b981",
                            rgb = "16, 185, 129",
                            fill = !ShowVolumeSeries,
                            dashed = ShowVolumeSeries,
                            topAlpha = 0.14,
                            yAxisID = ShowVolumeSeries ? "y1" : "y",
                            valueFormat = "count"
                        });
                    }

                    await JSRuntime.InvokeVoidAsync("executiveCharts.renderAreaLine", "ccv-export-line", new
                    {
                        labels = Data.Export.MonthlyTrend.Select(x => x.MonthLabel).ToArray(),
                        datasets,
                        dualAxis = ShowVolumeSeries && ShowInvoicesSeries,
                        valueFormat = ShowVolumeSeries ? "units" : "count"
                    });
                }

                // 2. Treasury & Liquidity Donut
                var treasuryLabels = new List<string>();
                var treasuryValues = new List<decimal>();
                var treasuryColors = new List<string>();
                if (Data.Financial.CashInHand > 0)
                {
                    treasuryLabels.Add("Cash-in-Hand");
                    treasuryValues.Add(Data.Financial.CashInHand);
                    treasuryColors.Add("#10b981");
                }
                if (Data.Financial.BankBalance > 0)
                {
                    treasuryLabels.Add("Bank Balances");
                    treasuryValues.Add(Data.Financial.BankBalance);
                    treasuryColors.Add("#6366f1");
                }
                if (Data.Financial.AccountsReceivable > 0)
                {
                    treasuryLabels.Add("Receivables");
                    treasuryValues.Add(Data.Financial.AccountsReceivable);
                    treasuryColors.Add("#f59e0b");
                }
                if (treasuryValues.Any())
                {
                    await JSRuntime.InvokeVoidAsync("executiveCharts.renderDonut", "ccv-treasury-donut", new
                    {
                        labels = treasuryLabels.ToArray(),
                        values = treasuryValues.ToArray(),
                        colors = treasuryColors.ToArray(),
                        valueFormat = "money"
                    });
                }

                // 3. Attendance 180° Arc Gauge
                string attColor = Data.HR.AttendancePercentage >= 85 ? "#10b981"
                    : (Data.HR.AttendancePercentage >= 65 ? "#f59e0b" : "#f43f5e");
                await JSRuntime.InvokeVoidAsync("executiveCharts.renderGauge", "ccv-attendance-gauge", new
                {
                    value = Data.HR.AttendancePercentage,
                    max = 100,
                    activeColor = attColor,
                    trackColor = "#e2e8f0"
                });

                // 4. Multi-Tier Inventory Donut
                var invLabels = new List<string>();
                var invValues = new List<decimal>();
                var invColors = new List<string>();
                if (Data.Stock.FinishedStockValue > 0)
                {
                    invLabels.Add("Finished Goods");
                    invValues.Add(Data.Stock.FinishedStockValue);
                    invColors.Add("#6366f1");
                }
                if (Data.Stock.SFStockValue > 0)
                {
                    invLabels.Add("Semi-Finished");
                    invValues.Add(Data.Stock.SFStockValue);
                    invColors.Add("#06b6d4");
                }
                if (Data.Stock.ForgingStockValue > 0)
                {
                    invLabels.Add("Forgings");
                    invValues.Add(Data.Stock.ForgingStockValue);
                    invColors.Add("#f59e0b");
                }
                if (Data.Stock.OtherStockValue > 0)
                {
                    invLabels.Add("Other Materials");
                    invValues.Add(Data.Stock.OtherStockValue);
                    invColors.Add("#8b5cf6");
                }
                if (invValues.Any())
                {
                    await JSRuntime.InvokeVoidAsync("executiveCharts.renderDonut", "ccv-inventory-donut", new
                    {
                        labels = invLabels.ToArray(),
                        values = invValues.ToArray(),
                        colors = invColors.ToArray(),
                        valueFormat = "money"
                    });
                }
            }
            catch (JSDisconnectedException) { }
            catch (TaskCanceledException) { }
        }

        private void BuildVisualProjections()
        {
            FinancialAssetChartData = new List<FinancialAssetChartPoint>
            {
                new() { Category = "Cash-in-Hand", Value = (double)Data.Financial.CashInHand, Color = "#10b981" },
                new() { Category = "Bank Balances", Value = (double)Data.Financial.BankBalance, Color = "#6366f1" },
                new() { Category = "Accounts Receivable", Value = (double)Data.Financial.AccountsReceivable, Color = "#f59e0b" }
            };

            ExportTurnoverChartData = new List<ExportTurnoverChartPoint>
            {
                new() { Category = "In-Hand Orders", ValueInMillions = Math.Round((double)Data.Export.InHandValue / 1_000_000.0, 2), FormattedValue = FormatCompact(Data.Export.InHandValue), Color = "#6366f1" },
                new() { Category = "Current FY Sales", ValueInMillions = Math.Round((double)Data.Export.TotalSalesCurrentFY / 1_000_000.0, 2), FormattedValue = FormatCompact(Data.Export.TotalSalesCurrentFY), Color = "#10b981" },
                new() { Category = "Lifetime Sales", ValueInMillions = Math.Round((double)Data.Export.LifetimeTotalSales / 1_000_000.0, 2), FormattedValue = FormatCompact(Data.Export.LifetimeTotalSales), Color = "#0f172a" }
            };

            InventoryValuationChartData = new List<InventoryValuationChartPoint>
            {
                new() { TierName = "Finished Goods", ValueInMillions = (double)Data.Stock.FinishedStockValue, Quantity = Data.Stock.FinishedStockQty, FormattedValue = FormatCompact(Data.Stock.FinishedStockValue), Color = "#6366f1", StockType = 0 },
                new() { TierName = "Semi-Finished", ValueInMillions = (double)Data.Stock.SFStockValue, Quantity = Data.Stock.SFStockQty, FormattedValue = FormatCompact(Data.Stock.SFStockValue), Color = "#06b6d4", StockType = 1 },
                new() { TierName = "Forgings Stock", ValueInMillions = (double)Data.Stock.ForgingStockValue, Quantity = Data.Stock.ForgingStockQty, FormattedValue = FormatCompact(Data.Stock.ForgingStockValue), Color = "#f59e0b", StockType = 2 },
                new() { TierName = "Other Materials", ValueInMillions = (double)Data.Stock.OtherStockValue, Quantity = Data.Stock.OtherStockQty, FormattedValue = FormatCompact(Data.Stock.OtherStockValue), Color = "#8b5cf6", StockType = 3 }
            };

            double totalWip = Data.Production.RunningLotsQty > 0 ? Data.Production.RunningLotsQty : 1;
            BottleneckStationsData = new List<ManufacturingStationPoint>
            {
                new() { StationName = string.IsNullOrWhiteSpace(Data.Production.HeatTreatmentProcessName) ? "Heat Treatment" : Data.Production.HeatTreatmentProcessName, LotCount = Data.Production.LotsAtTemperCount, Quantity = Data.Production.LotsAtTemperQty, PercentageOfWip = Math.Round(((double)Data.Production.LotsAtTemperQty / totalWip) * 100.0, 1), ProcessID = Data.Production.HeatTreatmentProcessID, Color = "#f43f5e", Icon = "fas fa-fire-flame-curved" },
                new() { StationName = string.IsNullOrWhiteSpace(Data.Production.PolishingProcessName) ? "Polishing" : Data.Production.PolishingProcessName, LotCount = Data.Production.LotsAtPolishingCount, Quantity = Data.Production.LotsAtPolishingQty, PercentageOfWip = Math.Round(((double)Data.Production.LotsAtPolishingQty / totalWip) * 100.0, 1), ProcessID = Data.Production.PolishingProcessID, Color = "#6366f1", Icon = "fas fa-wand-magic-sparkles" },
                new() { StationName = string.IsNullOrWhiteSpace(Data.Production.QCProcessName) ? "QC Inspection" : Data.Production.QCProcessName, LotCount = Data.Production.LotsAtQCCount, Quantity = Data.Production.LotsAtQCQty, PercentageOfWip = Math.Round(((double)Data.Production.LotsAtQCQty / totalWip) * 100.0, 1), ProcessID = Data.Production.QCProcessID, Color = "#10b981", Icon = "fas fa-clipboard-check" },
                new() { StationName = string.IsNullOrWhiteSpace(Data.Production.PackingProcessName) ? "Packaging" : Data.Production.PackingProcessName, LotCount = Data.Production.LotsAtPackedCount, Quantity = Data.Production.LotsAtPackedQty, PercentageOfWip = Math.Round(((double)Data.Production.LotsAtPackedQty / totalWip) * 100.0, 1), ProcessID = Data.Production.PackingProcessID, Color = "#8b5cf6", Icon = "fas fa-box" }
            };
        }

        // ── Formatting Helpers ───────────────────────────────────────────────
        public static string FormatCompact(decimal value)
        {
            string sign = value < 0 ? "-" : string.Empty;
            decimal abs = Math.Abs(value);
            if (abs >= 1_000_000_000m) return $"{sign}Rs. {(abs / 1_000_000_000m):N2}B";
            if (abs >= 1_000_000m) return $"{sign}Rs. {(abs / 1_000_000m):N2}M";
            if (abs >= 1_000m) return $"{sign}Rs. {(abs / 1_000m):N1}K";
            return $"{sign}Rs. {abs:N0}";
        }

        public static string FormatExact(decimal value) => $"Rs. {value:N0}";

        public static string ToCssPercent(double value) =>
            Math.Clamp(value, 0.0, 100.0).ToString("0.##", CultureInfo.InvariantCulture) + "%";

        public double GetTierSharePercent(decimal tierValue)
        {
            decimal total = Data.Stock.TotalInventoryValue;
            if (total <= 0m || tierValue <= 0m) return 0.0;
            return Math.Min(100.0, Math.Round((double)(tierValue / total) * 100.0, 1));
        }

        public double GetStageSharePercent(long stageQty)
        {
            long total = Data.Production.RunningLotsQty;
            if (total <= 0 || stageQty <= 0) return 0.0;
            return Math.Min(100.0, Math.Round(((double)stageQty / total) * 100.0, 1));
        }

        // ── 2-Level Stock Drilldown Modal ────────────────────────────────────
        public async Task OpenStockGroupModal(int stockType, string title)
        {
            CurrentStockType = stockType;
            ModalStockTitle = title;
            IsShowingItemDetail = false;
            SelectedGroupName = string.Empty;
            SelectedGroupID = 0;
            ModalSearchText = string.Empty;
            IsStockModalOpen = true;
            IsModalLoading = true;

            try
            {
                GroupSummaries = await DashboardService.GetStockGroupSummaryAsync(stockType);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Error Loading Stock Groups",
                    Detail = ex.Message,
                    Duration = 3500
                });
            }
            finally
            {
                IsModalLoading = false;
            }
        }

        public async Task DrillDownIntoGroup(StockGroupSummaryItem group)
        {
            SelectedGroupID = group.GroupID;
            SelectedGroupName = group.GroupName;
            IsShowingItemDetail = true;
            ModalSearchText = string.Empty;
            IsModalLoading = true;

            try
            {
                ItemDetails = await DashboardService.GetStockGroupDetailAsync(CurrentStockType, group.GroupID);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Error Loading Item Details",
                    Detail = ex.Message,
                    Duration = 3500
                });
            }
            finally
            {
                IsModalLoading = false;
            }
        }

        public void BackToGroupSummary()
        {
            IsShowingItemDetail = false;
            ModalSearchText = string.Empty;
        }

        public void CloseStockModal()
        {
            IsStockModalOpen = false;
            IsShowingItemDetail = false;
            ModalSearchText = string.Empty;
            GroupSummaries.Clear();
            ItemDetails.Clear();
        }

        public async Task ExportStockModalCsvAsync()
        {
            static string Esc(string? s) => string.IsNullOrEmpty(s) ? "" : "\"" + s.Replace("\"", "\"\"") + "\"";

            var sb = new StringBuilder();
            string safeTitle = new string(ModalStockTitle.Where(c => char.IsLetterOrDigit(c) || c == '_').ToArray());
            string fileName;

            if (IsShowingItemDetail)
            {
                var rows = FilteredItemDetails.ToList();
                if (rows.Count == 0) return;

                sb.AppendLine("ItemID,ItemName,StockUnits,ValuationPKR");
                foreach (var itm in rows)
                {
                    sb.AppendLine(string.Join(",",
                        Esc(itm.ItemID),
                        Esc(itm.ItemName),
                        itm.TotalStock.ToString(CultureInfo.InvariantCulture),
                        itm.TotalValue.ToString("0.00", CultureInfo.InvariantCulture)));
                }
                string safeGroup = new string(SelectedGroupName.Where(c => char.IsLetterOrDigit(c) || c == '_').ToArray());
                fileName = $"{safeTitle}_{safeGroup}_{DateTime.Now:yyyyMMdd_HHmm}.csv";
            }
            else
            {
                var rows = FilteredGroupSummary.ToList();
                if (rows.Count == 0) return;

                sb.AppendLine("GroupID,GroupName,StockUnits,ValuationPKR");
                foreach (var g in rows)
                {
                    sb.AppendLine(string.Join(",",
                        g.GroupID.ToString(CultureInfo.InvariantCulture),
                        Esc(g.GroupName),
                        g.TotalStock.ToString(CultureInfo.InvariantCulture),
                        g.TotalValue.ToString("0.00", CultureInfo.InvariantCulture)));
                }
                fileName = $"{safeTitle}_Groups_{DateTime.Now:yyyyMMdd_HHmm}.csv";
            }

            try
            {
                await JSRuntime.InvokeVoidAsync("inventoryOneClickChart.downloadCsv", fileName, sb.ToString());
            }
            catch (JSDisconnectedException) { }
        }

        // ── Report Integrations (ReportNames.* constants) ────────────────────
        public async Task PrintCashBookReport()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Accounts.CashBookReport,
                    Parameters = new Dictionary<string, object>
                    {
                        { "@DTFrom", DateTime.Today },
                        { "@DTTo", DateTime.Today }
                    },
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "FromTo", $"'{DateTime.Today:dd-MMM-yyyy} to {DateTime.Today:dd-MMM-yyyy}'" }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintUnshippedOrderList()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Export.FOrderList,
                    SelectionFormula = "{VFOrderList.TotalShippedQty} < {VFOrderList.TotalOrderQty} AND (IsNull({VFOrderList.Cancelled}) OR {VFOrderList.Cancelled} = 0) AND {VFOrderList.CustCode} <> 'Stock'",
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "ForCustomer", "'<All Customers>'" },
                        { "ForFromTo", "'All Pending'" }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintAbsentSheet()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Payroll.EmpAbsentSheetSummary,
                    Parameters = new Dictionary<string, object>
                    {
                        { "@DTFrom", DateTime.Today },
                        { "@DTTo", DateTime.Today }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintLoanBalance()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Payroll.EmpLoanBalance,
                    Parameters = new Dictionary<string, object>
                    {
                        { "@DT", DateTime.Today },
                        { "@InActive", false }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintTotalExportCurrentFY()
        {
            try
            {
                DateTime today = DateTime.Today;
                DateTime fyFrom = today.Month >= 7 ? new DateTime(today.Year, 7, 1) : new DateTime(today.Year - 1, 7, 1);
                DateTime fyTo = today.Month >= 7 ? new DateTime(today.Year + 1, 6, 30) : new DateTime(today.Year, 6, 30);

                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Export.TotalExport,
                    SelectionFormula = $"{{VTotalExport.DT}} in Date({fyFrom.Year}, {fyFrom.Month}, {fyFrom.Day}) to Date({fyTo.Year}, {fyTo.Month}, {fyTo.Day})",
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "CustomAmt", "false" },
                        { "SubHeading", $"'{fyFrom:dd-MMM-yyyy} to {fyTo:dd-MMM-yyyy}'" }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintRunningLots(long processId = 0)
        {
            try
            {
                string formula = processId > 0 ? $"{{VRunningLots.ProcessID}} = {processId}" : string.Empty;
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.RunningLots,
                    SelectionFormula = formula
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintReWorkLots()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.ReWorkLots,
                    SelectionFormula = "{VVendRcvdDetailReWorkDetail.Qty} > {VVendRcvdDetailReWorkDetail.IssQty}"
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintOpenMakerOrders()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.Maker_Open_POs
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
        }

        public async Task PrintForgingOpenOrders()
        {
            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = ReportNames.Production.RM_PO_List,
                    SelectionFormula = "{VVendOrdersToRcv.OrderNo} = {VVendOrders.OrderNo} AND {@BalanceQty} > 0 AND {Material.ForgingGroupID} <> 0",
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "Heading", "'Forging Open Orders'" }
                    }
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage { Severity = NotificationSeverity.Error, Summary = "Report Error", Detail = ex.Message, Duration = 3500 });
            }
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
