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
    public partial class CommandCenterDashboard : ComponentBase
    {
        [Inject]
        public ICommandCenterDashboardService DashboardService { get; set; } = default!;

        [Inject]
        public IReportNavigationService ReportNavigationService { get; set; } = default!;

        [Inject]
        public NotificationService NotificationService { get; set; } = default!;

        [Inject]
        public NavigationManager NavigationManager { get; set; } = default!;

        [Inject]
        public IJSRuntime JSRuntime { get; set; } = default!;

        protected CommandCenterDashboardData Data { get; set; } = new();
        protected bool IsLoading { get; set; } = false;
        protected bool IsDataLoaded { get; set; } = false;
        protected long ElapsedLoadMs { get; set; } = 0;
        protected bool ShowWarningsPanel { get; set; } = false;
        protected bool ShowConfiguredStations { get; set; } = false;

        // ── 2-Level Stock Drilldown Modal State ──────────────────────────────
        protected bool IsStockModalOpen { get; set; } = false;
        protected bool IsModalLoading { get; set; } = false;
        protected string ModalStockTitle { get; set; } = "Inventory Breakdown";
        protected int CurrentStockType { get; set; } = 0;
        protected bool IsShowingItemDetail { get; set; } = false;
        protected string SelectedGroupName { get; set; } = string.Empty;
        protected int SelectedGroupID { get; set; } = 0;
        protected string ModalSearchText { get; set; } = string.Empty;

        protected List<StockGroupSummaryItem> GroupSummaries { get; set; } = new();
        protected List<StockGroupItemDetail> ItemDetails { get; set; } = new();

        protected IEnumerable<StockGroupSummaryItem> FilteredGroupSummary =>
            string.IsNullOrWhiteSpace(ModalSearchText)
                ? GroupSummaries
                : GroupSummaries.Where(x => x.GroupName.Contains(ModalSearchText, StringComparison.OrdinalIgnoreCase));

        protected IEnumerable<StockGroupItemDetail> FilteredItemDetails =>
            string.IsNullOrWhiteSpace(ModalSearchText)
                ? ItemDetails
                : ItemDetails.Where(x =>
                    x.ItemID.Contains(ModalSearchText, StringComparison.OrdinalIgnoreCase) ||
                    x.ItemName.Contains(ModalSearchText, StringComparison.OrdinalIgnoreCase));

        protected decimal AverageMonthlySalary =>
            Data.HR.TotalActiveEmployees > 0
                ? Data.HR.TotalMonthlyPayroll / Data.HR.TotalActiveEmployees
                : 0m;

        protected override async Task OnInitializedAsync()
        {
            await RefreshDataAsync();
        }

        protected async Task RefreshDataAsync()
        {
            IsLoading = true;
            var sw = Stopwatch.StartNew();
            try
            {
                Data = await DashboardService.GetCommandCenterDataAsync(includeMonthlyTrend: false);
                IsDataLoaded = true;
                if (!Data.LoadWarnings.Any())
                {
                    ShowWarningsPanel = false;
                }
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

        protected void ToggleWarningsPanel() => ShowWarningsPanel = !ShowWarningsPanel;

        protected void NavigateToVisualAnalytics()
        {
            NavigationManager.NavigateTo("/dashboards/command-center-analytics");
        }

        // ── Formatting & Share Helpers ───────────────────────────────────────
        protected static string FormatCompact(decimal value)
        {
            string sign = value < 0 ? "-" : string.Empty;
            decimal abs = Math.Abs(value);
            if (abs >= 1_000_000_000m) return $"{sign}Rs. {(abs / 1_000_000_000m):N2}B";
            if (abs >= 1_000_000m) return $"{sign}Rs. {(abs / 1_000_000m):N2}M";
            if (abs >= 1_000m) return $"{sign}Rs. {(abs / 1_000m):N1}K";
            return $"{sign}Rs. {abs:N0}";
        }

        protected static string FormatExact(decimal value) => $"Rs. {value:N0}";

        protected decimal GetTierSharePercent(decimal tierValue)
        {
            decimal total = Data.Stock.TotalInventoryValue;
            if (total <= 0m || tierValue <= 0m) return 0m;
            return Math.Min(100m, Math.Round((tierValue / total) * 100m, 1));
        }

        protected decimal GetStageSharePercent(long stageQty)
        {
            long total = Data.Production.RunningLotsQty;
            if (total <= 0 || stageQty <= 0) return 0m;
            return Math.Min(100m, Math.Round(((decimal)stageQty / total) * 100m, 1));
        }

        protected static string ToCssPercent(decimal value) =>
            Math.Clamp(value, 0m, 100m).ToString("0.##", CultureInfo.InvariantCulture) + "%";

        // ── Inventory Modal Drilldowns ───────────────────────────────────────
        protected async Task OpenStockGroupModal(int stockType, string title)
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

        protected async Task DrillDownIntoGroup(StockGroupSummaryItem group)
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

        protected void BackToGroupSummary()
        {
            IsShowingItemDetail = false;
            ModalSearchText = string.Empty;
        }

        protected void CloseStockModal()
        {
            IsStockModalOpen = false;
            IsShowingItemDetail = false;
            ModalSearchText = string.Empty;
            GroupSummaries.Clear();
            ItemDetails.Clear();
        }

        protected async Task ExportStockModalCsvAsync()
        {
            static string Esc(string? s)
            {
                if (string.IsNullOrEmpty(s)) return "";
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }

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
            catch (JSDisconnectedException)
            {
                // Circuit closed; safe to ignore
            }
        }

        // ── Reports Integration ──────────────────────────────────────────────
        protected async Task PrintCashBookReport()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Cash Book: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintUnshippedOrderList()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Order List: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintAbsentSheet()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Absent Sheet: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintLoanBalance()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Loan Balance: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintTotalExportCurrentFY()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Total Export: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintRunningLots(long processId = 0)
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Running Lots: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintReWorkLots()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Re-Work Lots: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintOpenMakerOrders()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Maker Orders: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        protected async Task PrintForgingOpenOrders()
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
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Report Error",
                    Detail = $"Could not open Forging Orders: {ex.Message}",
                    Duration = 4000
                });
            }
        }
    }
}
