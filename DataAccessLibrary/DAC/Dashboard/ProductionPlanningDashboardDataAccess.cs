using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Dashboard;
using DataAccessLibrary.Models.ViewModels.Dashboard;
using DataAccessLibrary.Models.ViewModels.Production;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;

namespace DataAccessLibrary.DAC.Dashboard
{
    public class ProductionPlanningDashboardDataAccess : IProductionPlanningDashboardDataAccess
    {
        private readonly IConfiguration _config;

        public ProductionPlanningDashboardDataAccess(IConfiguration config)
        {
            _config = config;
        }

        private string ConnectionString => _config.GetConnectionString("DefaultConnection")
            ?? throw new InvalidOperationException("DefaultConnection string is not configured.");

        public async Task<List<LookupItemString>> GetCustomersAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT '0' AS Id, '<Comp>' AS Name
                UNION ALL
                SELECT CustCode AS Id, CustCode AS Name
                FROM ForeignCustomers WITH (NOLOCK)
                WHERE Active = 1
                ORDER BY Id";
            var result = await db.QueryAsync<LookupItemString>(sql);
            return result.ToList();
        }

        public async Task<List<string>> GetCountriesByCustomerAsync(string custCode)
        {
            if (string.IsNullOrWhiteSpace(custCode) || custCode == "0")
                return new List<string> { "<Comp>" };

            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT DISTINCT ISNULL(Country, '<Comp>') AS Country
                FROM ForeignCustomers WITH (NOLOCK)
                WHERE CustCode = @CustCode
                ORDER BY Country";
            var result = await db.QueryAsync<string>(sql, new { CustCode = custCode });
            var list = result.ToList();
            if (!list.Any()) list.Add("<Comp>");
            return list;
        }

        public async Task<List<LookupItemString>> GetArticlesAsync(string custCode, string country)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            if (string.IsNullOrWhiteSpace(custCode) || custCode == "0")
            {
                const string sql = @"
                    SELECT ItemID AS Id, '{' + ItemID + '} ' + ISNULL(ItemName, '') AS Name
                    FROM Items WITH (NOLOCK)
                    WHERE InActive = 0
                    ORDER BY ItemID";
                var result = await db.QueryAsync<LookupItemString>(sql);
                return result.ToList();
            }
            else
            {
                const string sql = @"
                    SELECT CompItemID AS Id,
                           '{' + CompItemID + '} ' + ISNULL(ItemID, '') +
                           CASE WHEN ISNULL(OCR, '') <> '' THEN ' {' + OCR + '}' ELSE '' END +
                           CASE WHEN ISNULL(OCR2, '') <> '' THEN ' {' + OCR2 + '}' ELSE '' END +
                           ' ' + ISNULL(CompDesc, '') AS Name
                    FROM VFCustomerCatalog WITH (NOLOCK)
                    WHERE CustCode = @CustCode AND (@Country = '<Comp>' OR Country = @Country)
                    ORDER BY CompItemID";
                var result = await db.QueryAsync<LookupItemString>(sql, new { CustCode = custCode, Country = country });
                return result.ToList();
            }
        }

        public async Task<ProductionPlanningDashboardData> GetDashboardDataAsync(string itemCode, string? filterOrderNo = null)
        {
            var data = new ProductionPlanningDashboardData { ItemCode = itemCode };
            if (string.IsNullOrWhiteSpace(itemCode)) return data;

            string? normalizedOrderFilter = string.IsNullOrWhiteSpace(filterOrderNo) ? null : filterOrderNo;

            // Run 5 independent connection tasks in parallel for maximum throughput.
            var metaAndSpecsTask = LoadMetaAndSpecsAsync(itemCode);
            var ordersAndCatalogTask = LoadOrdersAndCatalogAsync(itemCode, normalizedOrderFilter);
            var runningLotsTask = LoadRunningLotsAsync(itemCode, normalizedOrderFilter);
            var openPOsTask = LoadOpenPOsAsync(itemCode, normalizedOrderFilter);
            var stocksAndForgingsTask = LoadStocksAndForgingsAsync(itemCode);

            await Task.WhenAll(
                metaAndSpecsTask,
                ordersAndCatalogTask,
                runningLotsTask,
                openPOsTask,
                stocksAndForgingsTask);

            var (itemMeta, routings, makerRates, complaints) = await metaAndSpecsTask;
            var (custOrders, catalogs) = await ordersAndCatalogTask;
            var runningLots = await runningLotsTask;
            var openPOs = await openPOsTask;
            var (sfStocks, sfLookalikes, rfStocks, rfLookalikes, forgings) = await stocksAndForgingsTask;

            data.ItemName = itemMeta.ItemName ?? itemCode;
            data.Summary.MinStock = itemMeta.MinLevel ?? 0;

            data.ProcessRoutings = routings;
            data.MakerRates = makerRates;
            data.Complaints = complaints;

            data.CustomerOrders = custOrders;
            data.CustomerCatalogs = catalogs;
            data.Summary.TotalCustOrders = custOrders.Sum(x => x.UnshippedQty);
            data.Summary.UrgentOrderCount = custOrders.Count(x => x.IsUrgent);

            data.RunningLots = runningLots;
            data.Summary.TotalRunningLots = runningLots.Sum(x => x.Qty);
            data.Summary.RegularRunningLotsQty = runningLots.Where(x => !x.IsRework).Sum(x => x.Qty);
            data.Summary.ReworkRunningLotsQty = runningLots.Where(x => x.IsRework).Sum(x => x.Qty);

            data.OpenPOs = openPOs;
            data.Summary.TotalOpenPO = openPOs.Sum(x => x.Qty);
            data.Summary.OverduePOCount = openPOs.Count(x => x.IsOverdue);

            data.SemiFinishStocks = sfStocks;
            data.SemiFinishLookalikes = sfLookalikes;
            data.Summary.TotalSFStock = sfStocks.Sum(x => x.Qty);

            data.ReadyFinishStocks = rfStocks;
            data.ReadyFinishLookalikes = rfLookalikes;
            data.Summary.TotalRFStock = rfStocks.Sum(x => x.NetQty);

            data.Forgings = forgings;
            data.Summary.TotalForging = forgings.Sum(x => x.ShelfQty);

            // Net Planning Equation:
            // QtyRequired = CustOrders + MinStock - (RunningLots + OpenPOs + SFStock + RFStock)
            data.Summary.QtyRequired = data.Summary.TotalCustOrders + data.Summary.MinStock -
                (data.Summary.TotalRunningLots + data.Summary.TotalOpenPO + data.Summary.TotalSFStock + data.Summary.TotalRFStock);

            // Active Running Lots WIP Completion % (stage-weighted, 0 extra SQL queries, respects FilterOrderNo)
            data.Summary.CompletionPercentage = CalculateActiveWipCompletion(data.RunningLots, data.ProcessRoutings);

            return data;
        }

        private static double CalculateActiveWipCompletion(List<RunningLotItem> runningLots, List<ItemProcessRoutingItem> processRoutings)
        {
            if (processRoutings.Count == 0 || runningLots.Count == 0)
                return 0;

            int totalStages = processRoutings.Count;
            var stageRankByProcessId = processRoutings
                .OrderBy(p => p.SNo)
                .Select((p, i) => new { p.ProcessID, Rank = i + 1 })
                .GroupBy(x => x.ProcessID)
                .ToDictionary(g => g.Key, g => g.First().Rank);

            long weightedQtyTotal = 0;
            double weightedProgressSum = 0;

            foreach (var lot in runningLots)
            {
                if (lot.Qty <= 0) continue;
                if (stageRankByProcessId.TryGetValue(lot.ProcessID, out int rank))
                {
                    weightedQtyTotal += lot.Qty;
                    weightedProgressSum += lot.Qty * ((double)rank / totalStages * 100.0);
                }
            }

            if (weightedQtyTotal <= 0) return 0;
            return Math.Round(Math.Min(100.0, weightedProgressSum / weightedQtyTotal), 1);
        }

        private async Task<((string? ItemName, long? MinLevel) ItemMeta, List<ItemProcessRoutingItem> Routings, List<MakerRateAssignmentItem> MakerRates, List<CustomerComplaintItem> Complaints)> LoadMetaAndSpecsAsync(string itemCode)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT ItemName, MinLevel
                FROM Items WITH (NOLOCK)
                WHERE ItemID = @ItemCode;

                SELECT ProcessID, ItemSNo AS SNo, Description, ISNULL(Rate, 0) AS Rate
                FROM VItemProcesses WITH (NOLOCK)
                WHERE IsExist = @ItemCode
                ORDER BY ItemSNo;

                SELECT Makers.VenderName AS MakerName, Processes.Description AS ProcessDescription,
                       CAST(ISNULL(VendAssItems.Rate, 0) AS varchar(20)) AS RateDisplay
                FROM VendAssItems WITH (NOLOCK)
                INNER JOIN Makers WITH (NOLOCK) ON VendAssItems.VendID = Makers.VendID
                INNER JOIN Processes WITH (NOLOCK) ON VendAssItems.ProcessID = Processes.ProcessID
                WHERE VendAssItems.ItemID = @ItemCode
                ORDER BY Processes.ProcessID;

                SELECT CustomerComplaints.EntryID, CustomerComplaints.ComplaintNo,
                       ISNULL(CustomerComplaints.Description, ISNULL(CustomerComplaints_Detail.ItemReason, '')) AS Description
                FROM CustomerComplaints WITH (NOLOCK)
                INNER JOIN CustomerComplaints_Detail WITH (NOLOCK) ON CustomerComplaints.EntryID = CustomerComplaints_Detail.RefID
                WHERE CustomerComplaints_Detail.ItemID = @ItemCode AND CustomerComplaints.CustCode <> 'Stock';";

            using var multi = await db.QueryMultipleAsync(sql, new { ItemCode = itemCode });
            var itemMeta = await multi.ReadFirstOrDefaultAsync<(string? ItemName, long? MinLevel)>();
            var routings = (await multi.ReadAsync<ItemProcessRoutingItem>()).ToList();
            var makerRates = (await multi.ReadAsync<MakerRateAssignmentItem>()).ToList();
            var complaints = (await multi.ReadAsync<CustomerComplaintItem>()).ToList();
            return (itemMeta, routings, makerRates, complaints);
        }

        private async Task<(List<CustOrderDemandItem> CustOrders, List<CustomerCatalogRefItem> Catalogs)> LoadOrdersAndCatalogAsync(string itemCode, string? filterOrderNo)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT ID, CustCode, OrderNo, ISNULL(InternalRefNo, OrderNo) AS InternalRefNo,
                       DT, Qty, ShippedQty, DeliveryDT, ISNULL(DeliveryStatus, 0) AS DeliveryStatus,
                       ISNULL(Remarks, '') AS Remarks
                FROM VFOrderItems WITH (NOLOCK)
                WHERE CompItemCode = @ItemCode
                  AND OrderNo NOT IN ('Stock-Order', 'Stock-OrderIss')
                  AND EXISTS (SELECT 1 FROM VUnshippedOrderList u WITH (NOLOCK) WHERE u.OrderNo = VFOrderItems.OrderNo)
                  AND Qty > ShippedQty
                  AND (@FilterOrderNo IS NULL OR OrderNo = @FilterOrderNo)
                ORDER BY DeliveryDT ASC, DT ASC;

                SELECT FCustomerCatalog.CustCode, FCustomerCatalog.ItemID, ISNULL(FCustomerCatalog.OCR, '') AS OCR,
                       ISNULL(TOrders.Qty, 0) AS OrderedQty
                FROM FCustomerCatalog WITH (NOLOCK)
                LEFT OUTER JOIN (
                    SELECT FCustomerOrders.CustCode, FOrderItems.CompItemCode, SUM(FOrderItems.Qty) AS Qty
                    FROM FOrderItems WITH (NOLOCK)
                    INNER JOIN FCustomerOrders WITH (NOLOCK) ON FCustomerOrders.OrderNo = FOrderItems.OrderNo
                    WHERE FOrderItems.CompItemCode = @ItemCode
                      AND FCustomerOrders.DT >= '2012-01-01'
                    GROUP BY FCustomerOrders.CustCode, FOrderItems.CompItemCode
                ) TOrders ON FCustomerCatalog.CustCode = TOrders.CustCode AND FCustomerCatalog.CompItemID = TOrders.CompItemCode
                WHERE FCustomerCatalog.CompItemID = @ItemCode AND FCustomerCatalog.CustCode <> 'Stock';";

            using var multi = await db.QueryMultipleAsync(sql, new { ItemCode = itemCode, FilterOrderNo = filterOrderNo });
            var custOrders = (await multi.ReadAsync<CustOrderDemandItem>()).ToList();
            var catalogs = (await multi.ReadAsync<CustomerCatalogRefItem>()).ToList();
            return (custOrders, catalogs);
        }

        private async Task<List<RunningLotItem>> LoadRunningLotsAsync(string itemCode, string? filterOrderNo)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                ;WITH BaseLots AS (
                    SELECT ItemCode, LotNo, OrderNo, Description, InternalRefNo, IssQty - RcvdQty AS Qty, ProcessID,
                           EntryID AS IssuanceEntryID, 0 AS RcvEntryID, ISNULL(ReWorkLot, 0) AS ReWorkLot, DT
                    FROM VVendIssdDetail_ForRunningLots WITH (NOLOCK)
                    WHERE ItemCode = @ItemCode AND LotNo <> '0' AND IssQty - RcvdQty > 0
                      AND NOT EXISTS (SELECT 1 FROM VendRcvdDetail vrd WITH (NOLOCK) WHERE vrd.Issue_RefID = VVendIssdDetail_ForRunningLots.EntryID)
                      AND (@FilterOrderNo IS NULL OR OrderNo = @FilterOrderNo)
                    UNION ALL
                    SELECT ItemCode, LotNo, OrderNo, Description, InternalRefNo,
                           RcvdQty - IssQty - ISNULL(Wastage,0) - ISNULL(ReWorkQty,0) AS Qty, ProcessID,
                           0 AS IssuanceEntryID, EntryID AS RcvEntryID, ISNULL(ReWorkLot, 0) AS ReWorkLot, DT
                    FROM VVendRcvdDetail_Simple WITH (NOLOCK)
                    WHERE ItemCode = @ItemCode AND LotNo <> '0'
                      AND RcvdQty - IssQty - ISNULL(Wastage,0) - ISNULL(ReWorkQty,0) > 0
                      AND ISNULL(Opening_RefID, 0) = 0
                      AND NOT EXISTS (SELECT 1 FROM VendIssdDetail vid WITH (NOLOCK) WHERE vid.Rcvd_RefID = VVendRcvdDetail_Simple.EntryID)
                      AND (@FilterOrderNo IS NULL OR OrderNo = @FilterOrderNo)
                )
                SELECT T1.LotNo, T1.Description, T1.Qty, T1.OrderNo, ISNULL(T1.InternalRefNo, T1.OrderNo) AS InternalRefNo,
                       FCustomerOrders.CustCode, T1.DT, VLotWithR2InDate.DT AS R2InDT,
                       CASE WHEN EXISTS (
                           SELECT 1
                           FROM StockOrderOpening_Issuance soi WITH (NOLOCK)
                           INNER JOIN VendIssdDetail vidFirst WITH (NOLOCK) ON vidFirst.EntryID = soi.VID_RefID
                           WHERE vidFirst.LotNo = T1.LotNo
                       ) THEN 'Semi' ELSE '' END AS OriginType,
                       T1.IssuanceEntryID, T1.RcvEntryID, T1.ProcessID,
                       CASE WHEN ISNULL(T1.ReWorkLot, 0) = 1 OR ISNULL(LL.Lot_Type, 0) = 5 THEN 1 ELSE 0 END AS IsRework
                FROM BaseLots T1
                LEFT OUTER JOIN VLotWithR2InDate WITH (NOLOCK) ON T1.LotNo = VLotWithR2InDate.LotNo
                LEFT OUTER JOIN Lots_List LL WITH (NOLOCK) ON T1.LotNo = LL.LotNo
                LEFT OUTER JOIN FCustomerOrders WITH (NOLOCK) ON T1.OrderNo = FCustomerOrders.OrderNo
                WHERE NOT EXISTS (SELECT 1 FROM Lots_Closed lc WITH (NOLOCK) WHERE lc.LotNo = T1.LotNo)
                ORDER BY T1.ProcessID;";

            var runningLots = await db.QueryAsync<RunningLotItem>(sql, new { ItemCode = itemCode, FilterOrderNo = filterOrderNo });
            return runningLots.ToList();
        }

        private async Task<List<OpenPOItem>> LoadOpenPOsAsync(string itemCode, string? filterOrderNo)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                ;WITH ItemPOs AS (
                    SELECT vi.EntryID, vi.RecieptID AS ReceiptID, m.VenderName AS MakerName,
                           vid.OrderNo, vi.MasterPONo, vi.ItemID,
                           rdt.IssQty, rdt.RcvQty, rdt.ReturnDT
                    FROM dbo.VendIssdDetail vid WITH (NOLOCK)
                    INNER JOIN dbo.VendIssued vi WITH (NOLOCK) ON vi.EntryID = vid.RefID
                    INNER JOIN dbo.VendIssdDetail_ReturnDTs rdt WITH (NOLOCK) ON rdt.VIS_RefID = vid.EntryID
                    INNER JOIN dbo.Makers m WITH (NOLOCK) ON m.VendID = vi.VendID
                    WHERE vid.ItemCode = @ItemCode
                      AND vi.Closed = 0
                      AND vid.LotNo = '0'
                      AND (@FilterOrderNo IS NULL OR vid.OrderNo = @FilterOrderNo)
                ),
                ItemLotsFirst AS (
                    SELECT vrd.LotNo, vi.MasterPONo, vid.ItemCode,
                           ROW_NUMBER() OVER (PARTITION BY vrd.LotNo ORDER BY vrd.EntryID ASC) AS rn
                    FROM dbo.VendRcvdDetail vrd WITH (NOLOCK)
                    INNER JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
                    INNER JOIN dbo.VendIssued vi WITH (NOLOCK) ON vid.RefID = vi.EntryID
                    WHERE vrd.ItemCode = @ItemCode
                ),
                WastageByPO AS (
                    SELECT lf.MasterPONo, lf.ItemCode, SUM(wd.Qty) AS Wastage
                    FROM ItemLotsFirst lf
                    INNER JOIN dbo.VendRcvdDetail vrd WITH (NOLOCK) ON vrd.LotNo = lf.LotNo
                    INNER JOIN dbo.VendRcvdDetailWastageDetail wd WITH (NOLOCK) ON wd.ReturnTo_VRD_RefID = vrd.EntryID
                    WHERE lf.rn = 1
                      AND lf.MasterPONo IN (SELECT MasterPONo FROM ItemPOs WHERE MasterPONo IS NOT NULL)
                    GROUP BY lf.MasterPONo, lf.ItemCode
                )
                SELECT p.EntryID, p.ReceiptID, p.MakerName, p.OrderNo,
                       ISNULL(fc.InternalRefNo, p.OrderNo) AS InternalRefNo,
                       p.IssQty + ISNULL(w.Wastage, 0) - p.RcvQty AS Qty,
                       p.ReturnDT, p.MasterPONo
                FROM ItemPOs p
                LEFT JOIN WastageByPO w ON w.MasterPONo = p.MasterPONo AND w.ItemCode = p.ItemID
                LEFT JOIN dbo.FCustomerOrders fc WITH (NOLOCK) ON fc.OrderNo = p.OrderNo
                WHERE (p.IssQty + ISNULL(w.Wastage, 0) - p.RcvQty) > 0
                ORDER BY p.ReturnDT ASC;";

            var openPos = await db.QueryAsync<OpenPOItem>(sql, new { ItemCode = itemCode, FilterOrderNo = filterOrderNo });
            return openPos.ToList();
        }

        private async Task<(List<SemiFinishStockItem> SF, List<SemiFinishStockItem> SFLa, List<ReadyFinishStockItem> RF, List<ReadyFinishStockItem> RFLa, List<ForgingRawMaterialItem> Forgings)> LoadStocksAndForgingsAsync(string itemCode)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT Description, Qty - IssdQty AS Qty,
                       ISNULL(StoreName, '') + ' (' + ISNULL(RackNo, '') + ') {' + ISNULL(ShelfNo, '') + '}' AS StoreName,
                       ISNULL(LotNo_Manual, '') AS LotNoManual, ISNULL(Remarks, '') AS Remarks, ItemID,
                       CASE WHEN ItemID = @ItemCode THEN 0 ELSE 1 END AS IsLookAlike
                FROM VStockOrderOpening WITH (NOLOCK)
                WHERE (ItemID = @ItemCode
                       OR ItemID IN (SELECT ItemID_LookAlike FROM ItemLookalikes WITH (NOLOCK) WHERE ItemID = @ItemCode))
                  AND Qty > IssdQty;

                SELECT ItemID, SUM(NetQty) AS NetQty,
                       ISNULL(StoreName, '') + ' (' + ISNULL(RackNo, '') + ') {' + ISNULL(ShelfNo, '') + '}' AS StoreName,
                       ISNULL(Remarks, '') AS Remarks,
                       CASE WHEN ItemID = @ItemCode THEN 0 ELSE 1 END AS IsLookAlike
                FROM VItemsWithShelfWiseStock WITH (NOLOCK)
                WHERE ItemID = @ItemCode
                   OR ItemID IN (SELECT ItemID_LookAlike FROM ItemLookalikes WITH (NOLOCK) WHERE ItemID = @ItemCode)
                GROUP BY ItemID, StoreName, RackNo, ShelfNo, Remarks
                HAVING SUM(NetQty) > 0;

                SELECT VMaterialLocationWiseBalances.RMID, MaterialID, ShelfQty,
                       ISNULL(StoreName, '') + ' - ' + ISNULL(RackNo, '') + ' - ' + ISNULL(ShelfNo, '') AS LocationDisplay,
                       CASE WHEN ISNULL(ItemsRMComp.Functional_Status, 0) = 1 THEN 1 ELSE 0 END AS IsInactive
                FROM VMaterialLocationWiseBalances WITH (NOLOCK)
                INNER JOIN ItemsRMComp WITH (NOLOCK) ON VMaterialLocationWiseBalances.RMID = ItemsRMComp.RMID
                WHERE ItemsRMComp.ItemID = @ItemCode AND ShelfQty > 0
                ORDER BY MaterialID;";

            using var multi = await db.QueryMultipleAsync(sql, new { ItemCode = itemCode });
            var allSf = (await multi.ReadAsync<SemiFinishStockItem>()).ToList();
            var allRf = (await multi.ReadAsync<ReadyFinishStockItem>()).ToList();
            var forgings = (await multi.ReadAsync<ForgingRawMaterialItem>()).ToList();

            var sf = allSf.Where(x => !x.IsLookAlike).ToList();
            var sfLa = allSf.Where(x => x.IsLookAlike).ToList();
            var rf = allRf.Where(x => !x.IsLookAlike).ToList();
            var rfLa = allRf.Where(x => x.IsLookAlike).ToList();
            return (sf, sfLa, rf, rfLa, forgings);
        }

        public async Task<List<ForgingCrossDemandItem>> GetForgingCrossDemandAsync(long rmid, string currentItemCode)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                ;WITH UnshippedOrders AS (
                    SELECT OrderNo
                    FROM VUnShippedOrderList WITH (NOLOCK)
                ),
                Demand AS (
                    SELECT fo.CompItemCode, SUM(fo.Qty - fo.ShippedQty) AS UnShippedQty
                    FROM VFOrderItems fo WITH (NOLOCK)
                    INNER JOIN UnshippedOrders u ON u.OrderNo = fo.OrderNo
                    WHERE fo.Qty > fo.ShippedQty
                      AND fo.OrderNo NOT IN ('Stock-Order', 'Stock-OrderIss')
                    GROUP BY fo.CompItemCode
                )
                SELECT v.ItemID, v.ItemName, ISNULL(d.UnShippedQty, 0) AS UnShippedQty
                FROM VItemsRMComp v WITH (NOLOCK)
                INNER JOIN Demand d ON v.ItemID = d.CompItemCode
                WHERE v.RMID = @RMID AND v.ItemID <> @CurrentItemCode
                ORDER BY d.UnShippedQty DESC;";

            var result = await db.QueryAsync<ForgingCrossDemandItem>(sql, new { RMID = rmid, CurrentItemCode = currentItemCode });
            return result.ToList();
        }

        public async Task<bool> ToggleForgingFunctionalStatusAsync(string itemCode, long rmid, bool isInactive)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = "UPDATE ItemsRMComp SET Functional_Status = @Status WHERE RMID = @RMID AND ItemID = @ItemID";
            int rows = await db.ExecuteAsync(sql, new { Status = isInactive ? 1 : 0, RMID = rmid, ItemID = itemCode });
            return rows > 0;
        }

        public async Task<bool> CloseLotAsync(string lotNo, string userName, string machineName)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                IF NOT EXISTS (SELECT 1 FROM Lots_Closed WHERE LotNo = @LotNo)
                    INSERT INTO Lots_Closed (LotNo, UserName, MachineName) VALUES (@LotNo, @UserName, @MachineName);";
            int rows = await db.ExecuteAsync(sql, new { LotNo = lotNo, UserName = userName, MachineName = machineName });
            return rows > 0;
        }

        public async Task<bool> ClosePOAsync(long entryID)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = "UPDATE VendIssued SET Closed = 1 WHERE EntryID = @EntryID";
            int rows = await db.ExecuteAsync(sql, new { EntryID = entryID });
            return rows > 0;
        }
    }
}
