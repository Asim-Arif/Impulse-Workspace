using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Dashboard;
using DataAccessLibrary.Models.ViewModels.Dashboard;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace DataAccessLibrary.DAC.Dashboard
{
    public class CommandCenterDashboardDataAccess : ICommandCenterDashboardDataAccess
    {
        private readonly IConfiguration _config;
        private readonly ILogger<CommandCenterDashboardDataAccess>? _logger;

        public CommandCenterDashboardDataAccess(
            IConfiguration config,
            ILogger<CommandCenterDashboardDataAccess>? logger = null)
        {
            _config = config;
            _logger = logger;
        }

        private string ConnectionString => _config.GetConnectionString("DefaultConnection")
            ?? throw new InvalidOperationException("DefaultConnection string is not configured.");

        public async Task<CommandCenterDashboardData> GetCommandCenterDataAsync(bool includeMonthlyTrend = true)
        {
            var data = new CommandCenterDashboardData { AsOfDate = DateTime.Now };
            var warnings = new ConcurrentBag<string>();

            var hrTask = LoadHrPillarAsync(data.HR, warnings);
            var stockTask = LoadStockPillarAsync(data.Stock, warnings);
            var financialTask = LoadFinancialPillarAsync(data.Financial, data.Export, warnings);
            var exportTask = LoadExportPillarAsync(data.Export, includeMonthlyTrend, warnings);
            var productionTask = LoadProductionPillarAsync(data.Production, warnings);

            await Task.WhenAll(hrTask, stockTask, financialTask, exportTask, productionTask);

            data.LoadWarnings = warnings.OrderBy(w => w).ToList();
            return data;
        }

        private void RecordWarning(ConcurrentBag<string> warnings, string section, Exception ex)
        {
            _logger?.LogWarning(ex, "Command Center failed loading section {Section}.", section);
            warnings.Add($"{section}: {ex.Message}");
        }

        private async Task LoadHrPillarAsync(HRPillarData hr, ConcurrentBag<string> warnings)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            try
            {
                var hrStats = await db.QueryFirstOrDefaultAsync<(int TotalActive, decimal TotalSalary)>(@"
                    SELECT COUNT(EmpID) AS TotalActive, ISNULL(SUM(StartingSalary), 0) AS TotalSalary
                    FROM dbo.Employees WITH (NOLOCK)
                    WHERE Active = 1");
                hr.TotalActiveEmployees = hrStats.TotalActive;
                hr.TotalMonthlyPayroll = hrStats.TotalSalary;
            }
            catch (Exception ex) { RecordWarning(warnings, "HR Employees", ex); }

            try
            {
                hr.TotalPresentEmployees = await db.ExecuteScalarAsync<int>(@"
                    SELECT COUNT(EmpID)
                    FROM dbo.AttendanceSheet WITH (NOLOCK)
                    WHERE Attendance = 1 AND DT = CAST(GETDATE() AS DATE)");
            }
            catch (Exception ex) { RecordWarning(warnings, "HR Attendance", ex); }

            try
            {
                hr.LongTermLoansBalance = await db.ExecuteScalarAsync<decimal>(
                    "SELECT ISNULL(SUM(LongTermBalance), 0) FROM dbo.VLongTermBalance WITH (NOLOCK)");
            }
            catch (Exception ex) { RecordWarning(warnings, "HR Long-Term Loans", ex); }

            try
            {
                hr.ShortTermAdvancesBalance = await db.ExecuteScalarAsync<decimal>(
                    "SELECT ISNULL(SUM(Amount), 0) FROM dbo.Advances WITH (NOLOCK) WHERE Type = 0 AND Cleared = 0");
            }
            catch (Exception ex) { RecordWarning(warnings, "HR Short-Term Advances", ex); }
        }

        private async Task LoadStockPillarAsync(StockPillarData stock, ConcurrentBag<string> warnings)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            try
            {
                var finished = await db.QueryFirstOrDefaultAsync<(long Qty, decimal Val)>(@"
                    SELECT ISNULL(SUM(CAST(s.NetQty AS BIGINT)), 0) AS Qty,
                           ISNULL(SUM(CAST(s.NetQty AS DECIMAL(18, 4)) * CAST(COALESCE(NULLIF(i.PriceForCost, 0), ISNULL(i.ReadyFinishPrice, 0)) AS DECIMAL(18, 4))), 0) AS Val
                    FROM dbo.VItemsWithShelfWiseStock s WITH (NOLOCK)
                    INNER JOIN dbo.Items i WITH (NOLOCK) ON s.ItemID = i.ItemID");
                stock.FinishedStockQty = finished.Qty;
                stock.FinishedStockValue = finished.Val;
            }
            catch (Exception ex) { RecordWarning(warnings, "Finished Stock", ex); }

            try
            {
                var sf = await db.QueryFirstOrDefaultAsync<(long Qty, decimal Val)>(@"
                    SELECT ISNULL(SUM(CAST(vrd.RcvdQty - vrd.IssQty AS BIGINT)), 0) AS Qty,
                           ISNULL(SUM(CAST(vrd.RcvdQty - vrd.IssQty AS DECIMAL(18, 4)) * CAST(COALESCE(NULLIF(i.PriceForCost, 0), ISNULL(i.FillingPrice, 0)) AS DECIMAL(18, 4))), 0) AS Val
                    FROM dbo.VendRcvdDetail vrd WITH (NOLOCK)
                    INNER JOIN dbo.VStockOrderOpening soo WITH (NOLOCK) ON vrd.Opening_RefID = soo.EntryID
                    INNER JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
                    WHERE (vrd.RcvdQty - vrd.IssQty) > 0");
                stock.SFStockQty = sf.Qty;
                stock.SFStockValue = sf.Val;
            }
            catch (Exception ex) { RecordWarning(warnings, "Semi-Finished Stock", ex); }

            // Single consolidated VRM scan for Forgings vs Other Materials
            try
            {
                var rmStats = await db.QueryFirstOrDefaultAsync<(long ForgingQty, decimal ForgingVal, long OtherQty, decimal OtherVal)>(@"
                    SELECT
                        ISNULL(SUM(CASE WHEN fg.Group_ID IS NOT NULL THEN CAST(v.QtyInStock AS BIGINT) ELSE 0 END), 0) AS ForgingQty,
                        ISNULL(SUM(CASE WHEN fg.Group_ID IS NOT NULL THEN CAST(v.QtyInStock AS DECIMAL(18, 4)) * CAST(ISNULL(v.Rate, 0) AS DECIMAL(18, 4)) ELSE 0 END), 0) AS ForgingVal,
                        ISNULL(SUM(CASE WHEN fg.Group_ID IS NULL THEN CAST(v.QtyInStock AS BIGINT) ELSE 0 END), 0) AS OtherQty,
                        ISNULL(SUM(CASE WHEN fg.Group_ID IS NULL THEN CAST(v.QtyInStock AS DECIMAL(18, 4)) * CAST(ISNULL(v.Rate, 0) AS DECIMAL(18, 4)) ELSE 0 END), 0) AS OtherVal
                    FROM dbo.VRM v WITH (NOLOCK)
                    LEFT JOIN (SELECT DISTINCT Group_ID FROM dbo.RMGroupIDsForForging WITH (NOLOCK)) fg
                        ON v.GroupID = fg.Group_ID");
                stock.ForgingStockQty = rmStats.ForgingQty;
                stock.ForgingStockValue = rmStats.ForgingVal;
                stock.OtherStockQty = rmStats.OtherQty;
                stock.OtherStockValue = rmStats.OtherVal;
            }
            catch (Exception ex) { RecordWarning(warnings, "RM / Forgings Stock", ex); }

            try
            {
                var rework = await db.QueryFirstOrDefaultAsync<(int Lots, long Qty)>(@"
                    SELECT COUNT(*) AS Lots,
                           ISNULL(SUM(CAST(Qty - IssQty AS BIGINT)), 0) AS Qty
                    FROM dbo.VVendRcvdDetailReWorkDetail WITH (NOLOCK)
                    WHERE Qty > IssQty");
                stock.TotalReWorkLots = rework.Lots;
                stock.TotalReWorkQty = rework.Qty;
            }
            catch (Exception ex) { RecordWarning(warnings, "Rework Lots", ex); }
        }

        private async Task LoadFinancialPillarAsync(FinancialPillarData fin, ExportPillarData export, ConcurrentBag<string> warnings)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            // Single consolidated Accounts scan (replaces 5 separate scans)
            try
            {
                var acct = await db.QueryFirstOrDefaultAsync<(decimal Cash, decimal Bank, decimal AR, decimal AP, decimal ExportSales)>(@"
                    WITH CashParents AS (
                        SELECT AccNo
                        FROM dbo.Accounts WITH (NOLOCK)
                        WHERE Parent = 1
                          AND [Type] = '15'
                          AND LTRIM(RTRIM(AccTitle)) LIKE 'Cash In Hand%'
                        UNION
                        SELECT '15-001'
                    )
                    SELECT
                        ISNULL(SUM(CASE WHEN cp.AccNo IS NOT NULL THEN a.Balance ELSE 0 END), 0) AS Cash,
                        ISNULL(SUM(CASE WHEN a.SubAccOf = '15-002' THEN a.Balance ELSE 0 END), 0) AS Bank,
                        ISNULL(SUM(CASE WHEN a.SubAccOf = '15-003' THEN a.Balance ELSE 0 END), 0) AS AR,
                        ISNULL(SUM(CASE WHEN LEFT(a.AccNo, 6) = '24-004' THEN a.Balance ELSE 0 END), 0) AS AP,
                        ABS(ISNULL(SUM(CASE WHEN a.SubAccOf = '31-001' THEN a.Balance ELSE 0 END), 0)) AS ExportSales
                    FROM dbo.Accounts a WITH (NOLOCK)
                    LEFT JOIN CashParents cp ON cp.AccNo = a.SubAccOf
                    WHERE a.SubAccOf IN ('15-002', '15-003', '31-001')
                       OR cp.AccNo IS NOT NULL
                       OR LEFT(a.AccNo, 6) = '24-004'");
                fin.CashInHand = acct.Cash;
                fin.BankBalance = acct.Bank;
                fin.AccountsReceivable = acct.AR;
                fin.AccountsPayable = acct.AP;
                export.LifetimeTotalSales = acct.ExportSales;
            }
            catch (Exception ex) { RecordWarning(warnings, "Treasury / Accounts", ex); }

            try
            {
                fin.FixedAssetsCost = await db.ExecuteScalarAsync<decimal>(
                    "SELECT ISNULL(SUM(AcquisitionCost), 0) FROM dbo.FixedAssets WITH (NOLOCK)");
            }
            catch (Exception ex) { RecordWarning(warnings, "Fixed Assets", ex); }
        }

        private async Task LoadExportPillarAsync(ExportPillarData export, bool includeMonthlyTrend, ConcurrentBag<string> warnings)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            try
            {
                var exportInHand = await db.QueryFirstOrDefaultAsync<(long Qty, decimal Val)>(@"
                    SELECT ISNULL(SUM(CAST(Qty - ShippedQty AS BIGINT)), 0) AS Qty,
                           ISNULL(SUM(CAST(Qty - ShippedQty AS DECIMAL(18, 4)) * CAST(Price * ExchRate AS DECIMAL(18, 4))), 0) AS Val
                    FROM dbo.VFOrderItemsWithShippedQty WITH (NOLOCK)
                    WHERE OrderNo IN (SELECT OrderNo FROM dbo.VUnShippedOrderList WITH (NOLOCK))
                      AND Qty > ShippedQty
                      AND CustCode <> 'Stock'");
                export.InHandQty = exportInHand.Qty;
                export.InHandValue = exportInHand.Val;
            }
            catch (Exception ex) { RecordWarning(warnings, "Unshipped Export Demand", ex); }

            try
            {
                DateTime today = DateTime.Today;
                DateTime fyFrom = today.Month >= 7 ? new DateTime(today.Year, 7, 1) : new DateTime(today.Year - 1, 7, 1);
                DateTime fyTo = today.Month >= 7 ? new DateTime(today.Year + 1, 6, 30) : new DateTime(today.Year, 6, 30);

                export.TotalSalesCurrentFY = await db.ExecuteScalarAsync<decimal>(@"
                    SELECT ISNULL(SUM(Credit - Debit), 0)
                    FROM dbo.Vouchers WITH (NOLOCK)
                    WHERE LEFT(AccNo, 6) = '31-001' AND VDate BETWEEN @From AND @To",
                    new { From = fyFrom, To = fyTo });
            }
            catch (Exception ex) { RecordWarning(warnings, "FY Export Sales", ex); }

            if (includeMonthlyTrend)
            {
                try
                {
                    // Most recent 12 months ordered chronologically for charting
                    var monthlyTrend = await db.QueryAsync<MonthlyExportSalesTrendItem>(@"
                        SELECT *
                        FROM (
                            SELECT TOP 12
                                FORMAT(ci.DT, 'MMM yy') AS MonthLabel,
                                YEAR(ci.DT) AS [Year],
                                MONTH(ci.DT) AS [Month],
                                COUNT(DISTINCT ci.CustomInvoice) AS InvoiceCount,
                                ISNULL(SUM(q.TotalQty), 0) AS TotalShippedQty,
                                ISNULL(SUM(a.TotalAmt), 0) AS TotalAmountForeign,
                                ISNULL(SUM(a.TotalCustomAmt), 0) AS TotalAmountPKR
                            FROM dbo.CustomInvoice ci WITH (NOLOCK)
                            INNER JOIN dbo.VCustomInvoiceTotalQty q WITH (NOLOCK) ON ci.CustomInvoice = q.CustomInvoice
                            INNER JOIN dbo.VCustomInvoiceAmt a WITH (NOLOCK) ON ci.CustomInvoice = a.CustomInvoice
                            GROUP BY FORMAT(ci.DT, 'MMM yy'), YEAR(ci.DT), MONTH(ci.DT)
                            ORDER BY YEAR(ci.DT) DESC, MONTH(ci.DT) DESC
                        ) recent
                        ORDER BY recent.[Year] ASC, recent.[Month] ASC");

                    export.MonthlyTrend = monthlyTrend.ToList();
                }
                catch (Exception ex) { RecordWarning(warnings, "Export Monthly Trend", ex); }
            }
        }

        private async Task LoadProductionPillarAsync(ProductionPillarData prod, ConcurrentBag<string> warnings)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            try
            {
                var forgOrders = await db.QueryFirstOrDefaultAsync<(int Count, long Qty)>(@"
                    SELECT COUNT(*) AS Count, ISNULL(SUM(CAST(QtyToRcv AS BIGINT)), 0) AS Qty
                    FROM dbo.VVendOrdersToRcv WITH (NOLOCK)
                    WHERE GroupID IN (SELECT Group_ID FROM dbo.RMGroupIDsForForging WITH (NOLOCK))");
                prod.ForgingOrdersCount = forgOrders.Count;
                prod.ForgingOrdersQty = forgOrders.Qty;
            }
            catch (Exception ex) { RecordWarning(warnings, "Forging Open Orders", ex); }

            try
            {
                var makerOrders = await db.QueryFirstOrDefaultAsync<(int Count, long Qty)>(@"
                    SELECT COUNT(DISTINCT MasterPONo) AS Count,
                           ISNULL(SUM(CAST(Qty AS BIGINT)), 0) AS Qty
                    FROM dbo.VItemOpenPOs WITH (NOLOCK)
                    WHERE Qty > 0");
                prod.MakerOrdersCount = makerOrders.Count;
                prod.MakerOrdersQty = makerOrders.Qty;
            }
            catch (Exception ex) { RecordWarning(warnings, "Open Maker POs", ex); }

            // Single consolidated VRunningLots_Simple scan (replaces 5 separate scans)
            List<BottleneckStageItem> stageRows = new();
            try
            {
                stageRows = (await db.QueryAsync<BottleneckStageItem>(@"
                    SELECT
                        r.ProcessID,
                        ISNULL(MAX(NULLIF(LTRIM(RTRIM(r.Description)), '')), 'Process #' + CAST(r.ProcessID AS VARCHAR(20))) AS ProcessName,
                        COUNT(*) AS LotCount,
                        ISNULL(SUM(CAST(r.Qty AS BIGINT)), 0) AS TotalQty
                    FROM dbo.VRunningLots_Simple r WITH (NOLOCK)
                    GROUP BY r.ProcessID")).ToList();

                prod.RunningLotsCount = stageRows.Sum(x => x.LotCount);
                prod.RunningLotsQty = stageRows.Sum(x => x.TotalQty);
                prod.TopBottleneckStages = stageRows
                    .Where(x => x.TotalQty > 0)
                    .OrderByDescending(x => x.TotalQty)
                    .Take(6)
                    .ToList();
            }
            catch (Exception ex) { RecordWarning(warnings, "Running Lots", ex); }

            try
            {
                var procConfigs = (await db.QueryAsync<(string DataName, long? ProcessID, string ProcessName)>(@"
                    SELECT
                        gd.DataName,
                        TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS BIGINT) AS ProcessID,
                        ISNULL(NULLIF(LTRIM(RTRIM(p.Description)), ''), gd.DataName) AS ProcessName
                    FROM dbo.GeneralData gd WITH (NOLOCK)
                    LEFT JOIN dbo.Processes p WITH (NOLOCK)
                        ON p.ProcessID = TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT)
                    WHERE gd.DataName IN ('HeatTreatmentProcessID', 'PolishingProcessID', 'Q.CInspection100%', 'PackingProcessID')"))
                    .ToDictionary(x => x.DataName, x => (Id: x.ProcessID ?? 0, Name: x.ProcessName));

                var byProcId = stageRows
                    .GroupBy(x => x.ProcessID)
                    .ToDictionary(g => g.Key, g => g.First());

                if (procConfigs.TryGetValue("HeatTreatmentProcessID", out var ht) && ht.Id > 0)
                {
                    prod.HeatTreatmentProcessID = ht.Id;
                    prod.HeatTreatmentProcessName = ht.Name;
                }
                if (procConfigs.TryGetValue("PolishingProcessID", out var pol) && pol.Id > 0)
                {
                    prod.PolishingProcessID = pol.Id;
                    prod.PolishingProcessName = pol.Name;
                }
                if (procConfigs.TryGetValue("Q.CInspection100%", out var qc) && qc.Id > 0)
                {
                    prod.QCProcessID = qc.Id;
                    prod.QCProcessName = qc.Name;
                }
                if (procConfigs.TryGetValue("PackingProcessID", out var pk) && pk.Id > 0)
                {
                    prod.PackingProcessID = pk.Id;
                    prod.PackingProcessName = pk.Name;
                }

                if (byProcId.TryGetValue(prod.HeatTreatmentProcessID, out var sHt))
                {
                    prod.LotsAtTemperCount = sHt.LotCount;
                    prod.LotsAtTemperQty = sHt.TotalQty;
                }
                if (byProcId.TryGetValue(prod.PolishingProcessID, out var sPol))
                {
                    prod.LotsAtPolishingCount = sPol.LotCount;
                    prod.LotsAtPolishingQty = sPol.TotalQty;
                }
                if (byProcId.TryGetValue(prod.QCProcessID, out var sQc))
                {
                    prod.LotsAtQCCount = sQc.LotCount;
                    prod.LotsAtQCQty = sQc.TotalQty;
                }
                if (byProcId.TryGetValue(prod.PackingProcessID, out var sPk))
                {
                    prod.LotsAtPackedCount = sPk.LotCount;
                    prod.LotsAtPackedQty = sPk.TotalQty;
                }
            }
            catch (Exception ex) { RecordWarning(warnings, "Configured Stations", ex); }
        }

        public async Task<List<StockGroupSummaryItem>> GetStockGroupSummaryAsync(int stockType)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql;

            if (stockType == 0) // Finished Goods
            {
                sql = @"
                    SELECT Items.GroupID, ItemGroups.Description AS GroupName,
                           ISNULL(SUM(CAST(NetQty AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(NetQty AS DECIMAL(18, 4)) * CAST(COALESCE(NULLIF(Items.PriceForCost, 0), ISNULL(Items.ReadyFinishPrice, 0)) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VItemsWithShelfWiseStock WITH (NOLOCK)
                    INNER JOIN dbo.Items WITH (NOLOCK) ON VItemsWithShelfWiseStock.ItemID = Items.ItemID
                    INNER JOIN dbo.ItemGroups WITH (NOLOCK) ON Items.GroupID = ItemGroups.ID
                    GROUP BY Items.GroupID, ItemGroups.Description
                    ORDER BY TotalValue DESC";
            }
            else if (stockType == 1) // Semi-Finished Goods
            {
                sql = @"
                    SELECT Items.GroupID, ItemGroups.Description AS GroupName,
                           ISNULL(SUM(CAST(Qty - IssdQty AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(Qty - IssdQty AS DECIMAL(18, 4)) * CAST(COALESCE(NULLIF(Items.PriceForCost, 0), ISNULL(Items.FillingPrice, 0)) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VStockOrderOpening WITH (NOLOCK)
                    INNER JOIN (SELECT Opening_RefID FROM dbo.VendRcvdDetail WITH (NOLOCK) GROUP BY Opening_RefID) T1 ON T1.Opening_RefID = VStockOrderOpening.EntryID
                    INNER JOIN dbo.Items WITH (NOLOCK) ON VStockOrderOpening.ItemID = Items.ItemID
                    INNER JOIN dbo.ItemGroups WITH (NOLOCK) ON Items.GroupID = ItemGroups.ID
                    WHERE Qty > IssdQty
                    GROUP BY Items.GroupID, ItemGroups.Description
                    ORDER BY TotalValue DESC";
            }
            else if (stockType == 2) // Forgings
            {
                sql = @"
                    SELECT VRM.GroupID, VRM.GroupName AS GroupName,
                           ISNULL(SUM(CAST(QtyInStock AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(QtyInStock AS DECIMAL(18, 4)) * CAST(ISNULL(Rate, 0) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VRM WITH (NOLOCK)
                    WHERE GroupID IN (SELECT Group_ID FROM dbo.RMGroupIDsForForging WITH (NOLOCK)) AND QtyInStock > 0
                    GROUP BY VRM.GroupID, VRM.GroupName
                    ORDER BY TotalValue DESC";
            }
            else // Other Inventory
            {
                sql = @"
                    SELECT VRM.GroupID, VRM.GroupName AS GroupName,
                           ISNULL(SUM(CAST(QtyInStock AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(QtyInStock AS DECIMAL(18, 4)) * CAST(ISNULL(Rate, 0) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VRM WITH (NOLOCK)
                    WHERE GroupID NOT IN (SELECT Group_ID FROM dbo.RMGroupIDsForForging WITH (NOLOCK)) AND QtyInStock > 0
                    GROUP BY VRM.GroupID, VRM.GroupName
                    ORDER BY TotalValue DESC";
            }

            var result = await db.QueryAsync<StockGroupSummaryItem>(sql);
            return result.ToList();
        }

        public async Task<List<StockGroupItemDetail>> GetStockGroupDetailAsync(int stockType, int groupID)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql;

            if (stockType == 0) // Finished Goods
            {
                sql = @"
                    SELECT Items.ItemID, Items.ItemName,
                           ISNULL(SUM(CAST(NetQty AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(NetQty AS DECIMAL(18, 4)) * CAST(COALESCE(NULLIF(Items.PriceForCost, 0), ISNULL(Items.ReadyFinishPrice, 0)) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VItemsWithShelfWiseStock WITH (NOLOCK)
                    INNER JOIN dbo.Items WITH (NOLOCK) ON VItemsWithShelfWiseStock.ItemID = Items.ItemID
                    WHERE Items.GroupID = @GroupID
                    GROUP BY Items.ItemID, Items.ItemName
                    ORDER BY TotalValue DESC";
            }
            else if (stockType == 1) // Semi-Finished Goods
            {
                sql = @"
                    SELECT Items.ItemID, Items.ItemName,
                           ISNULL(SUM(CAST(Qty - IssdQty AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(Qty - IssdQty AS DECIMAL(18, 4)) * CAST(COALESCE(NULLIF(Items.PriceForCost, 0), ISNULL(Items.FillingPrice, 0)) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VStockOrderOpening WITH (NOLOCK)
                    INNER JOIN (SELECT Opening_RefID FROM dbo.VendRcvdDetail WITH (NOLOCK) GROUP BY Opening_RefID) T1 ON T1.Opening_RefID = VStockOrderOpening.EntryID
                    INNER JOIN dbo.Items WITH (NOLOCK) ON VStockOrderOpening.ItemID = Items.ItemID
                    WHERE Items.GroupID = @GroupID AND Qty > IssdQty
                    GROUP BY Items.ItemID, Items.ItemName
                    ORDER BY TotalValue DESC";
            }
            else if (stockType == 2 || stockType == 3) // Forgings or Other RM
            {
                sql = @"
                    SELECT VRM.RMID1 AS ItemID, VRM.RMName AS ItemName,
                           ISNULL(SUM(CAST(QtyInStock AS BIGINT)), 0) AS TotalStock,
                           ISNULL(SUM(CAST(QtyInStock AS DECIMAL(18, 4)) * CAST(ISNULL(Rate, 0) AS DECIMAL(18, 4))), 0) AS TotalValue
                    FROM dbo.VRM WITH (NOLOCK)
                    WHERE VRM.GroupID = @GroupID AND QtyInStock > 0
                    GROUP BY VRM.RMID1, VRM.RMName
                    ORDER BY TotalValue DESC";
            }
            else
            {
                return new List<StockGroupItemDetail>();
            }

            var result = await db.QueryAsync<StockGroupItemDetail>(sql, new { GroupID = groupID });
            return result.ToList();
        }
    }
}
