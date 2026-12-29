using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Dashboards;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services;
using Impulse.Services.Dashboards;
using Impulse.Services.Production;
using Microsoft.AspNetCore.Components;
using Microsoft.JSInterop;
using Radzen;

namespace Impulse.Pages.Dashboards.InventoryOneClick
{
    public partial class InventoryOneClickDashboard : ComponentBase, IAsyncDisposable
    {
        [Inject] private IInventoryOneClickService DashboardService { get; set; } = null!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = null!;
        [Inject] private IProductionStockReportService ProductionStockReportService { get; set; } = null!;
        [Inject] private NotificationService NotificationService { get; set; } = null!;
        [Inject] private NavigationManager NavigationManager { get; set; } = null!;
        [Inject] private IJSRuntime JSRuntime { get; set; } = null!;

        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        private InventoryOneClickSummaryResponse Summary { get; set; } = new();
        private bool IsLoading { get; set; } = false;
        private bool HasLoadedOnce { get; set; } = false;
        private bool _pendingChartRender = false;

        // Date Filter State (Default: All Time)
        private string SelectedPreset { get; set; } = "ALL";
        private DateTime? FilterFrom { get; set; } = null;
        private DateTime? FilterTo { get; set; } = null;
        private DateTime CustomFrom { get; set; } = DateTime.Today.AddDays(-90);
        private DateTime CustomTo { get; set; } = DateTime.Today;

        // Interactive Chart Series Toggles
        private bool ShowBilledSeries { get; set; } = true;
        private bool ShowUnbilledSeries { get; set; } = true;
        private bool ShowDispatchedSeries { get; set; } = true;
        private bool ShowMakerPoSeries { get; set; } = true;

        // In-App Detail Modal State
        private bool IsDetailModalOpen { get; set; } = false;
        private bool IsDetailLoading { get; set; } = false;
        private InventoryOneClickRow? ActiveDetailRow { get; set; }
        private List<InventoryOneClickDetailRow> DetailRows { get; set; } = new();
        private string DetailSearchText { get; set; } = string.Empty;

        // Section Slices
        private List<InventoryOneClickRow> SectionARows => Summary.Rows.Where(r => r.SectionCode == "A").OrderBy(r => r.SortOrder).ToList();
        private List<InventoryOneClickRow> SectionBRows => Summary.Rows.Where(r => r.SectionCode == "B").OrderBy(r => r.SortOrder).ToList();
        private List<InventoryOneClickRow> SectionCRows => Summary.Rows.Where(r => r.SectionCode == "C").OrderBy(r => r.SortOrder).ToList();

        // KPI Computations
        private decimal RunningWipValue => GetRowSum(new[] { "A5_OpenStockLots", "A6_RunningAgainstOrders", "A7_ShippedNotClosed" }, r => r.TotalValue);
        private int RunningWipLots => (int)GetRowSum(new[] { "A5_OpenStockLots", "A6_RunningAgainstOrders", "A7_ShippedNotClosed" }, r => r.RecordCount);
        private decimal RunningWipQty => GetRowSum(new[] { "A5_OpenStockLots", "A6_RunningAgainstOrders", "A7_ShippedNotClosed" }, r => r.TotalQty);

        private decimal OpenMakerPoValue => GetRowSum(new[] { "B1_OpenMakerPO_Orders", "B2_OpenMakerPO_Stock" }, r => r.TotalValue);
        private int OverdueMakerPoCount => (int)GetRowSum(new[] { "B3_OverdueMakerPO_Orders", "B4_OverdueMakerPO_Stock" }, r => r.RecordCount);
        private decimal OverdueMakerPoValue => GetRowSum(new[] { "B3_OverdueMakerPO_Orders", "B4_OverdueMakerPO_Stock" }, r => r.TotalValue);

        private decimal DispatchNotShippedValue => GetRowValue("A4_DispatchNotShipped", r => r.TotalValue);
        private int DispatchNotShippedLots => (int)GetRowValue("A4_DispatchNotShipped", r => r.RecordCount);
        private decimal DispatchNotShippedQty => GetRowValue("A4_DispatchNotShipped", r => r.TotalQty);

        private decimal TotalStoreRmValue => SectionCRows.Sum(r => r.TotalValue);
        private decimal FinishedStoreValue => GetRowValue("C2_LahoreStore_Finished", r => r.TotalValue);
        private decimal SemiFinishStoresValue => GetRowSum(new[] { "C1_LahoreStore_SemiFinish", "C3_LahoreStore_RejRework", "C4_SFMGoods" }, r => r.TotalValue);
        private decimal RawMaterialValue => GetRowValue("C5_RawMaterial", r => r.TotalValue);

        // Trend Totals
        private decimal TrendBilledTotal => Summary.MonthlyTrend.Sum(t => t.BilledValue);
        private decimal TrendUnbilledTotal => Summary.MonthlyTrend.Sum(t => t.UnbilledValue);
        private decimal TrendMakerPoTotal => Summary.MonthlyTrend.Sum(t => t.MakerPOIssuedValue);

        // Allocation Breakdown
        private decimal TotalAllocationValue =>
            RunningWipValue + DispatchNotShippedValue + OpenMakerPoValue + FinishedStoreValue + SemiFinishStoresValue + RawMaterialValue;

        private sealed class AllocationBarItem
        {
            public string Label { get; set; } = string.Empty;
            public decimal Value { get; set; }
            public decimal Percent { get; set; }
            public string Color { get; set; } = "#6366f1";
        }

        private List<AllocationBarItem> AllocationBars
        {
            get
            {
                decimal total = TotalAllocationValue;
                decimal Pct(decimal v) => total > 0 ? Math.Round(v / total * 100m, 1) : 0m;
                return new List<AllocationBarItem>
                {
                    new() { Label = "Running WIP (Lots)",     Value = RunningWipValue,         Percent = Pct(RunningWipValue),         Color = "#6366f1" },
                    new() { Label = "Open Maker POs",         Value = OpenMakerPoValue,        Percent = Pct(OpenMakerPoValue),        Color = "#f43f5e" },
                    new() { Label = "Semi-Finished Stores",   Value = SemiFinishStoresValue,   Percent = Pct(SemiFinishStoresValue),   Color = "#f59e0b" },
                    new() { Label = "Finished Store",         Value = FinishedStoreValue,      Percent = Pct(FinishedStoreValue),      Color = "#10b981" },
                    new() { Label = "Dispatched Not Shipped", Value = DispatchNotShippedValue, Percent = Pct(DispatchNotShippedValue), Color = "#0ea5e9" },
                    new() { Label = "Raw Material",           Value = RawMaterialValue,        Percent = Pct(RawMaterialValue),        Color = "#64748b" }
                };
            }
        }

        private string CurrentScopeLabel => SelectedPreset switch
        {
            "ALL" => "All Time",
            "FY" => FilterFrom.HasValue && FilterTo.HasValue ? $"FY ({FilterFrom:dd-MMM-yy} to {FilterTo:dd-MMM-yy})" : "Current FY",
            "90D" => "Last 90 Days",
            "30D" => "Last 30 Days",
            "CUSTOM" => FilterFrom.HasValue && FilterTo.HasValue ? $"{FilterFrom:dd-MMM-yy} to {FilterTo:dd-MMM-yy}" : "Custom Range",
            _ => "All Time"
        };

        private List<InventoryOneClickDetailRow> FilteredDetailRows
        {
            get
            {
                if (string.IsNullOrWhiteSpace(DetailSearchText))
                    return DetailRows;

                string term = DetailSearchText.Trim();
                return DetailRows.Where(r =>
                    r.RefNo.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    r.SecondaryRef.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    r.PartyOrLocation.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    r.ItemCode.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    r.ItemName.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                    r.ProcessOrStatus.Contains(term, StringComparison.OrdinalIgnoreCase)
                ).ToList();
            }
        }

        protected override async Task OnInitializedAsync()
        {
            await LoadDashboardAsync();
        }

        protected override async Task OnAfterRenderAsync(bool firstRender)
        {
            if (_pendingChartRender && HasLoadedOnce)
            {
                _pendingChartRender = false;
                await RenderTrendChartAsync();
            }
        }

        private async Task LoadDashboardAsync()
        {
            IsLoading = true;
            StateHasChanged();

            try
            {
                Summary = await DashboardService.GetSummaryAsync(FilterFrom, FilterTo);
                HasLoadedOnce = true;
                _pendingChartRender = true;
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Dashboard Load Failed",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsLoading = false;
                StateHasChanged();
            }
        }

        private async Task ApplyPresetAsync(string preset)
        {
            SelectedPreset = preset;
            var today = DateTime.Today;

            switch (preset)
            {
                case "ALL":
                    FilterFrom = null;
                    FilterTo = null;
                    break;
                case "FY":
                    int fyStartYear = today.Month >= 7 ? today.Year : today.Year - 1;
                    FilterFrom = new DateTime(fyStartYear, 7, 1);
                    FilterTo = today;
                    break;
                case "90D":
                    FilterFrom = today.AddDays(-90);
                    FilterTo = today;
                    break;
                case "30D":
                    FilterFrom = today.AddDays(-30);
                    FilterTo = today;
                    break;
            }

            await LoadDashboardAsync();
        }

        private void SelectCustomMode()
        {
            SelectedPreset = "CUSTOM";
            CustomFrom = FilterFrom ?? DateTime.Today.AddDays(-90);
            CustomTo = FilterTo ?? DateTime.Today;
        }

        private async Task ApplyCustomDatesAsync()
        {
            if (CustomFrom > CustomTo)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Warning,
                    Summary = "Invalid Date Range",
                    Detail = "From Date cannot be greater than To Date.",
                    Duration = 4000
                });
                return;
            }

            FilterFrom = CustomFrom.Date;
            FilterTo = CustomTo.Date;
            await LoadDashboardAsync();
        }

        private async Task ToggleSeriesAsync(string key)
        {
            switch (key)
            {
                case "billed": ShowBilledSeries = !ShowBilledSeries; break;
                case "unbilled": ShowUnbilledSeries = !ShowUnbilledSeries; break;
                case "dispatched": ShowDispatchedSeries = !ShowDispatchedSeries; break;
                case "makerpo": ShowMakerPoSeries = !ShowMakerPoSeries; break;
            }

            await RenderTrendChartAsync();
        }

        private async Task RenderTrendChartAsync()
        {
            if (Summary.MonthlyTrend == null || Summary.MonthlyTrend.Count == 0)
                return;

            try
            {
                var payload = new
                {
                    labels = Summary.MonthlyTrend.Select(t => t.MonthLabel).ToArray(),
                    billed = Summary.MonthlyTrend.Select(t => t.BilledValue).ToArray(),
                    unbilled = Summary.MonthlyTrend.Select(t => t.UnbilledValue).ToArray(),
                    dispatched = Summary.MonthlyTrend.Select(t => t.DispatchedValue).ToArray(),
                    makerPO = Summary.MonthlyTrend.Select(t => t.MakerPOIssuedValue).ToArray(),
                    showBilled = ShowBilledSeries,
                    showUnbilled = ShowUnbilledSeries,
                    showDispatched = ShowDispatchedSeries,
                    showMakerPO = ShowMakerPoSeries
                };

                await JSRuntime.InvokeVoidAsync("inventoryOneClickChart.renderTrend", "invOneClickTrendChart", payload);
            }
            catch (JSDisconnectedException)
            {
                // Circuit closed; safe to ignore
            }
        }

        private async Task HandleViewClickAsync(InventoryOneClickRow row)
        {
            try
            {
                switch (row.RowKey)
                {
                    case "A1_BilledNotClosed":
                        await PrintReceivingMilestoneAsync(
                            "ReceivingList_Milestore_Billed_NotClosed.rpt",
                            "{VVendReceivingList.LotNo} <> '0' and (not IsNull({VVendReceivingList.MPB_D_EntryID}) and {VVendReceivingList.MPB_D_EntryID} > 0) and (IsNull({VVendReceivingList.DispatchListNo}) or Trim({VVendReceivingList.DispatchListNo}) = '') and (IsNull({VVendReceivingList.TTRFD_EntryID}) or {VVendReceivingList.TTRFD_EntryID} = 0) and {VVendReceivingList.IsLotClosed} = false",
                            "Billed - Not Closed");
                        break;

                    case "A2_OpenLotsNonBilled":
                        await PrintReceivingMilestoneAsync(
                            "ReceivingList_Milestore_OpenLots.rpt",
                            "{VVendReceivingList.LotNo} <> '0' and (IsNull({VVendReceivingList.MPB_D_EntryID}) or {VVendReceivingList.MPB_D_EntryID} = 0) and (IsNull({VVendReceivingList.DispatchListNo}) or Trim({VVendReceivingList.DispatchListNo}) = '') and (IsNull({VVendReceivingList.TTRFD_EntryID}) or {VVendReceivingList.TTRFD_EntryID} = 0) and {VVendReceivingList.IsLotClosed} = false",
                            "Open Lots (Non-Billed)");
                        break;

                    case "A3_CloseLotsNonBilled":
                        await PrintReceivingMilestoneAsync(
                            "ReceivingList_NonBilled_Mature.rpt",
                            "{VVendReceivingList.LotNo} <> '0' and (IsNull({VVendReceivingList.MPB_D_EntryID}) or {VVendReceivingList.MPB_D_EntryID} = 0) and ((not IsNull({VVendReceivingList.DispatchListNo}) and Trim({VVendReceivingList.DispatchListNo}) <> '') or (not IsNull({VVendReceivingList.TTRFD_EntryID}) and {VVendReceivingList.TTRFD_EntryID} > 0) or {VVendReceivingList.IsLotClosed} = true)",
                            "Close Lots (Non-Billed)");
                        break;

                    case "A4_DispatchNotShipped":
                    case "A7_ShippedNotClosed":
                        await PrintCustomReportAsync(row.RowKey);
                        break;

                    case "A5_OpenStockLots":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "RunningLotsStock.rpt",
                            SelectionFormula = "{VRunningLots.OrderNo} IN ['Stock-Order', 'Stock-OrderIss']"
                        });
                        break;

                    case "A6_RunningAgainstOrders":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "RunningLots_Value.rpt",
                            SelectionFormula = "NOT ({VRunningLots.OrderNo} IN ['Stock-Order', 'Stock-OrderIss'])"
                        });
                        break;

                    case "B1_OpenMakerPO_Orders":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "InventoryOneClick_Maker_Open_POs.rpt",
                            SelectionFormula = "NOT ({VItemOpenPOs_Ex.OrderNo} IN ['Stock-Order', 'Stock-OrderIss', 'Stock']) and Trim({VItemOpenPOs_Ex.OrderNo}) <> ''"
                        });
                        break;

                    case "B2_OpenMakerPO_Stock":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "InventoryOneClick_Maker_Open_POs.rpt",
                            SelectionFormula = "({VItemOpenPOs_Ex.OrderNo} IN ['Stock-Order', 'Stock-OrderIss', 'Stock'] or IsNull({VItemOpenPOs_Ex.OrderNo}) or Trim({VItemOpenPOs_Ex.OrderNo}) = '')"
                        });
                        break;

                    case "B3_OverdueMakerPO_Orders":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "InventoryOneClick_Maker_Open_POs.rpt",
                            SelectionFormula = "NOT ({VItemOpenPOs_Ex.OrderNo} IN ['Stock-Order', 'Stock-OrderIss', 'Stock']) and Trim({VItemOpenPOs_Ex.OrderNo}) <> '' and Date({VItemOpenPOs_Ex.ReturnDT}) < CurrentDate"
                        });
                        break;

                    case "B4_OverdueMakerPO_Stock":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "InventoryOneClick_Maker_Open_POs.rpt",
                            SelectionFormula = "({VItemOpenPOs_Ex.OrderNo} IN ['Stock-Order', 'Stock-OrderIss', 'Stock'] or IsNull({VItemOpenPOs_Ex.OrderNo}) or Trim({VItemOpenPOs_Ex.OrderNo}) = '') and Date({VItemOpenPOs_Ex.ReturnDT}) < CurrentDate"
                        });
                        break;

                    case "C1_LahoreStore_SemiFinish":
                    case "C3_LahoreStore_RejRework":
                    case "C4_SFMGoods":
                        await PrintStoreStockReportAsync(row, isFinished: false);
                        break;

                    case "C2_LahoreStore_Finished":
                        await PrintStoreStockReportAsync(row, isFinished: true);
                        break;

                    case "C5_RawMaterial":
                        await ReportNavigationService.PrintReportAsync(new ReportRequest
                        {
                            ReportName = "RMList_Value.rpt",
                            SelectionFormula = "{VRM.QtyInStock} > 0"
                        });
                        break;
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
        }

        private async Task PrintReceivingMilestoneAsync(string reportName, string condition, string filterLabel)
        {
            string dateRangeStr = "All Time";
            string formula = condition;

            if (FilterFrom.HasValue && FilterTo.HasValue)
            {
                var f = FilterFrom.Value;
                var t = FilterTo.Value;
                formula = $"({condition}) and {{VVendReceivingList.OnlyDT}} in Date({f.Year}, {f.Month}, {f.Day}) to Date({t.Year}, {t.Month}, {t.Day})";
                dateRangeStr = $"{f:dd-MMM-yyyy} to {t:dd-MMM-yyyy}";
            }

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = reportName,
                SelectionFormula = formula,
                FormulaValues = new Dictionary<string, object>
                {
                    { "Filters", $"'{filterLabel}'" },
                    { "DateRange", $"'{dateRangeStr}'" }
                }
            });
        }

        private async Task PrintStoreStockReportAsync(InventoryOneClickRow row, bool isFinished)
        {
            if (!row.StoreId.HasValue || row.StoreId.Value <= 0)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Warning,
                    Summary = "Store Not Mapped",
                    Detail = $"Store '{row.ReportName}' was not found in the Stores table.",
                    Duration = 4000
                });
                return;
            }

            var filter = new LocationWiseStockFilterSelection
            {
                Confirmed = true,
                AllStores = false,
                SelectedStoreIds = new List<int> { row.StoreId.Value }
            };

            var req = isFinished
                ? ProductionStockReportService.BuildFinishLocationWiseReportRequest(filter, useProdStatsReport: true)
                : ProductionStockReportService.BuildSemiFinishLocationWiseReportRequest(filter, useProdStatsReport: true);

            await ReportNavigationService.PrintReportAsync(req);
        }

        private async Task PrintCustomReportAsync(string rowKey)
        {
            bool isDispatch = rowKey == "A4_DispatchNotShipped";
            string reportName = isDispatch
                ? "InventoryOneClick_DispatchNotShipped.rpt"
                : "InventoryOneClick_ShippedNotClosed.rpt";

            string formula = string.Empty;
            if (FilterFrom.HasValue && FilterTo.HasValue)
            {
                var f = FilterFrom.Value;
                var t = FilterTo.Value;
                string dtField = isDispatch
                    ? "{VInventoryOneClick_DispatchNotShipped.DispatchDT}"
                    : "{VInventoryOneClick_ShippedNotClosed.LastActivityDT}";
                formula = $"{dtField} in Date({f.Year}, {f.Month}, {f.Day}) to Date({t.Year}, {t.Month}, {t.Day})";
            }

            try
            {
                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = reportName,
                    SelectionFormula = formula
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
        }

        private async Task OpenDetailModalAsync(InventoryOneClickRow row)
        {
            ActiveDetailRow = row;
            DetailSearchText = string.Empty;
            DetailRows = new List<InventoryOneClickDetailRow>();
            IsDetailModalOpen = true;
            IsDetailLoading = true;
            StateHasChanged();

            try
            {
                DetailRows = await DashboardService.GetDetailAsync(row.RowKey, FilterFrom, FilterTo);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Detail Load Failed",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsDetailLoading = false;
                StateHasChanged();
            }
        }

        private void CloseDetailModal()
        {
            IsDetailModalOpen = false;
            ActiveDetailRow = null;
            DetailRows.Clear();
            DetailSearchText = string.Empty;
        }

        private async Task ExportDetailCsvAsync()
        {
            if (ActiveDetailRow == null || FilteredDetailRows.Count == 0) return;

            var sb = new StringBuilder();
            sb.AppendLine("RefNo,OrderOrStore,PartyOrLocation,ItemCode,ItemName,ProcessOrStatus,Date,Qty,UnitRate,TotalValue");

            static string Esc(string? s)
            {
                if (string.IsNullOrEmpty(s)) return "";
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }

            foreach (var r in FilteredDetailRows)
            {
                sb.AppendLine(string.Join(",",
                    Esc(r.RefNo),
                    Esc(r.SecondaryRef),
                    Esc(r.PartyOrLocation),
                    Esc(r.ItemCode),
                    Esc(r.ItemName),
                    Esc(r.ProcessOrStatus),
                    Esc(r.ActivityDT?.ToString("yyyy-MM-dd") ?? ""),
                    r.Qty.ToString("0.00"),
                    r.UnitRate.ToString("0.0000"),
                    r.TotalValue.ToString("0.00")
                ));
            }

            string fileName = $"{ActiveDetailRow.RowKey}_{DateTime.Now:yyyyMMdd_HHmm}.csv";
            await JSRuntime.InvokeVoidAsync("inventoryOneClickChart.downloadCsv", fileName, sb.ToString());
        }

        private void NavigateBack()
        {
            if (!string.IsNullOrWhiteSpace(ReturnUrl))
            {
                NavigationManager.NavigateTo(ReturnUrl);
            }
        }

        private decimal GetRowValue(string rowKey, Func<InventoryOneClickRow, decimal> selector)
        {
            var r = Summary.Rows.FirstOrDefault(x => x.RowKey == rowKey);
            return r != null ? selector(r) : 0m;
        }

        private decimal GetRowSum(string[] rowKeys, Func<InventoryOneClickRow, decimal> selector)
            => Summary.Rows.Where(r => rowKeys.Contains(r.RowKey)).Sum(selector);

        private static string FormatMoney(decimal value) => value.ToString("N2");

        private static string FormatCompact(decimal value)
        {
            var abs = Math.Abs(value);
            if (abs >= 1_000_000_000m) return $"{(value / 1_000_000_000m):N2}B";
            if (abs >= 1_000_000m) return $"{(value / 1_000_000m):N2}M";
            if (abs >= 1_000m) return $"{(value / 1_000m):N1}K";
            return value.ToString("N0");
        }

        public async ValueTask DisposeAsync()
        {
            try
            {
                await JSRuntime.InvokeVoidAsync("inventoryOneClickChart.destroy", "invOneClickTrendChart");
            }
            catch
            {
                // Ignore disconnect errors on dispose
            }
        }
    }
}
