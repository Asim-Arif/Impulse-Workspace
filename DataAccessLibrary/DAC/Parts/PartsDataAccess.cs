using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Parts;
using DataAccessLibrary.Models.ViewModels.Parts;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace DataAccessLibrary.DAC.Parts
{
    public class PartsDataAccess : IPartsDataAccess
    {
        private readonly string _connectionString;
        private readonly ILogger<PartsDataAccess> _logger;

        public PartsDataAccess(IConfiguration config, ILogger<PartsDataAccess> logger)
        {
            _connectionString = config.GetConnectionString("DefaultConnection")
                ?? throw new InvalidOperationException("DefaultConnection is not configured.");
            _logger = logger;
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        // ── Variable Part Groups ─────────────────────────────────────────────

        public async Task<List<PartsVariableGroupDto>> GetVariableGroupsAsync()
        {
            using var db = CreateConnection();
            const string grpSql = "SELECT EntryID, ISNULL(GroupName, '') AS GroupName FROM dbo.PartsVariableGroups ORDER BY GroupName";
            const string itemSql = @"
                SELECT i.EntryID, i.PVG_RefID, i.ItemID, ISNULL(it.ItemName, '') AS ItemName, ISNULL(i.Qty, 1) AS Qty
                FROM dbo.PartsVariableGroups_Items i
                LEFT JOIN dbo.Items it ON i.ItemID = it.ItemID
                ORDER BY i.PVG_RefID, i.EntryID";

            var groups = (await db.QueryAsync<PartsVariableGroupDto>(grpSql)).ToList();
            var items = (await db.QueryAsync<PartsVariableGroupItemDto>(itemSql)).ToList();

            var lookup = items.GroupBy(x => x.PVG_RefID).ToDictionary(g => g.Key, g => g.ToList());
            foreach (var g in groups)
            {
                if (lookup.TryGetValue(g.EntryID, out var list))
                    g.Items = list;
            }
            return groups;
        }

        public async Task<int> SaveVariableGroupAsync(PartsVariableGroupDto dto)
        {
            using var db = CreateConnection();
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                int groupId = dto.EntryID;
                if (groupId == 0)
                {
                    const string insGrp = @"
                        INSERT INTO dbo.PartsVariableGroups (GroupName) VALUES (@GroupName);
                        SELECT CAST(SCOPE_IDENTITY() AS INT);";
                    groupId = await db.ExecuteScalarAsync<int>(insGrp, new { GroupName = dto.GroupName.Trim() }, tx);
                }
                else
                {
                    const string updGrp = "UPDATE dbo.PartsVariableGroups SET GroupName = @GroupName WHERE EntryID = @EntryID";
                    await db.ExecuteAsync(updGrp, new { EntryID = groupId, GroupName = dto.GroupName.Trim() }, tx);
                    await db.ExecuteAsync("DELETE FROM dbo.PartsVariableGroups_Items WHERE PVG_RefID = @PVG_RefID", new { PVG_RefID = groupId }, tx);
                }

                const string insItem = @"
                    INSERT INTO dbo.PartsVariableGroups_Items (PVG_RefID, ItemID, Qty)
                    VALUES (@PVG_RefID, @ItemID, @Qty)";
                foreach (var it in dto.Items)
                {
                    if (string.IsNullOrWhiteSpace(it.ItemID)) continue;
                    await db.ExecuteAsync(insItem, new
                    {
                        PVG_RefID = groupId,
                        ItemID = it.ItemID.Trim(),
                        Qty = it.Qty <= 0 ? 1 : it.Qty
                    }, tx);
                }

                tx.Commit();
                return groupId;
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        public async Task<(bool CanDelete, string Reason)> DeleteVariableGroupAsync(int entryId)
        {
            using var db = CreateConnection();
            int usedInBom = await db.ExecuteScalarAsync<int>(
                "SELECT COUNT(1) FROM dbo.Items_Parts_Details WHERE PVG_RefID = @ID", new { ID = entryId });
            if (usedInBom > 0)
                return (false, $"Cannot delete: referenced in {usedInBom} Item Parts BOM row(s).");

            int usedInWo = await db.ExecuteScalarAsync<int>(
                "SELECT COUNT(1) FROM dbo.Parts_Work_Order_Items_Parts WHERE PVG_RefID = @ID", new { ID = entryId });
            if (usedInWo > 0)
                return (false, $"Cannot delete: referenced in {usedInWo} Parts Work Order line(s).");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                await db.ExecuteAsync("DELETE FROM dbo.PartsVariableGroups_Items WHERE PVG_RefID = @ID", new { ID = entryId }, tx);
                await db.ExecuteAsync("DELETE FROM dbo.PartsVariableGroups WHERE EntryID = @ID", new { ID = entryId }, tx);
                tx.Commit();
                return (true, "Variable group deleted.");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                return (false, ex.Message);
            }
        }

        public async Task<List<PartsLookupItem>> GetPartsCatalogLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT ItemID AS Code, ISNULL(ItemName, '') AS Name
                FROM dbo.Items
                WHERE ISNULL(Item_Catalog_Type, 0) = 1 AND ISNULL(InActive, 0) = 0
                ORDER BY ItemID";
            return (await db.QueryAsync<PartsLookupItem>(sql)).ToList();
        }

        public async Task<List<PartsLookupItem>> GetMainItemsWithBomLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT DISTINCT i.ItemID AS Code, ISNULL(i.ItemName, '') AS Name
                FROM dbo.Items i
                INNER JOIN dbo.Items_Parts_Details d ON i.ItemID = d.ItemID
                WHERE ISNULL(i.InActive, 0) = 0
                ORDER BY i.ItemID";
            return (await db.QueryAsync<PartsLookupItem>(sql)).ToList();
        }

        // ── Orders -> Parts Planning ─────────────────────────────────────────

        public async Task<List<PartsOrderListRow>> GetPartsOrderListAsync(
            string? custCode = null, string? statusFilter = null, DateTime? fromDate = null, DateTime? toDate = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    v.OrderNo,
                    v.DT,
                    ISNULL(v.CustCode, '') AS CustCode,
                    ISNULL(v.Country, '') AS Country,
                    v.InternalRefNo,
                    v.DeliveryDT,
                    ISNULL(v.TotalOrderQty, 0) AS TotalOrderQty,
                    ISNULL(v.TotalShippedQty, 0) AS TotalShippedQty,
                    ISNULL(v.TotalBalanceQty, 0) AS TotalBalanceQty,
                    ISNULL(v.Parts_Total_Qty, 0) AS Parts_Total_Qty,
                    ISNULL(v.Parts_PO_Qty, 0) AS Parts_PO_Qty,
                    ISNULL(v.TotalItems, 0) AS TotalItems,
                    ISNULL(v.TotalClosed, 0) AS TotalClosed,
                    v.OrderItemStatus,
                    v.OrderPriority,
                    ISNULL(wo.WoCnt, 0) AS WorkOrderCount
                FROM dbo.VFOrderList_Parts v
                OUTER APPLY (
                    SELECT COUNT(1) AS WoCnt FROM dbo.Parts_Work_Order pwo WHERE pwo.OrderNo = v.OrderNo
                ) wo
                WHERE ISNULL(v.Cancelled, 0) = 0
                  AND (@CustCode IS NULL OR v.CustCode = @CustCode)
                  AND (@FromDate IS NULL OR v.DT >= @FromDate)
                  AND (@ToDate IS NULL OR v.DT <= @ToDate)
                  AND (
                      @StatusFilter IS NULL OR @StatusFilter = 'All'
                      OR (@StatusFilter = 'Open' AND ISNULL(v.TotalBalanceQty, 0) > 0)
                      OR (@StatusFilter = 'Closed' AND ISNULL(v.TotalBalanceQty, 0) <= 0)
                  )
                ORDER BY v.DT DESC, v.OrderNo DESC";

            return (await db.QueryAsync<PartsOrderListRow>(sql, new
            {
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                StatusFilter = string.IsNullOrWhiteSpace(statusFilter) ? null : statusFilter.Trim(),
                FromDate = fromDate?.Date,
                ToDate = toDate?.Date.AddDays(1).AddSeconds(-1)
            }, commandTimeout: 60)).ToList();
        }

        public async Task<List<string>> GetCustomersLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = "SELECT DISTINCT CustCode FROM dbo.ForeignCustomers WHERE ISNULL(Active, 1) = 1 ORDER BY CustCode";
            return (await db.QueryAsync<string>(sql)).ToList();
        }

        public async Task<List<string>> GetOrdersByCustomerAsync(string custCode)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT OrderNo
                FROM dbo.FCustomerOrders
                WHERE CustCode = @CustCode
                ORDER BY DT DESC, OrderNo DESC";
            return (await db.QueryAsync<string>(sql, new { CustCode = custCode })).ToList();
        }

        // ── Parts Work Orders ────────────────────────────────────────────────

        public async Task<List<PartsWorkOrderListRow>> GetWorkOrdersAsync(
            string? custCode = null, string? orderNo = null, DateTime? fromDate = null, DateTime? toDate = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    w.EntryID,
                    w.CustCode,
                    w.OrderNo,
                    w.DT,
                    w.DT_Promise,
                    w.DTEntry,
                    ISNULL(mi.MainItemCount, 0) AS MainItemCount,
                    ISNULL(mi.TotalMainQty, 0) AS TotalMainQty,
                    ISNULL(pt.PartLineCount, 0) AS PartLineCount,
                    ISNULL(pt.TotalPartsQty, 0) AS TotalPartsQty,
                    ISNULL(dn.TotalDoneQty, 0) AS TotalDoneQty
                FROM dbo.Parts_Work_Order w
                OUTER APPLY (
                    SELECT COUNT(1) AS MainItemCount, SUM(ISNULL(Production_Qty, 0)) AS TotalMainQty
                    FROM dbo.Parts_Work_Order_Items i WHERE i.PWO_RefID = w.EntryID
                ) mi
                OUTER APPLY (
                    SELECT COUNT(1) AS PartLineCount, SUM(ISNULL(p.Production_Qty, 0)) AS TotalPartsQty
                    FROM dbo.Parts_Work_Order_Items i
                    INNER JOIN dbo.Parts_Work_Order_Items_Parts p ON p.PWOI_RefID = i.EntryID
                    WHERE i.PWO_RefID = w.EntryID
                ) pt
                OUTER APPLY (
                    SELECT SUM(ISNULL(vp.TotalDone, 0)) AS TotalDoneQty
                    FROM dbo.VParts_Work_Order_Items_Parts vp
                    WHERE vp.PWO_RefID = w.EntryID
                ) dn
                WHERE (@CustCode IS NULL OR w.CustCode = @CustCode)
                  AND (@OrderNo IS NULL OR w.OrderNo LIKE '%' + @OrderNo + '%')
                  AND (@FromDate IS NULL OR w.DT >= @FromDate)
                  AND (@ToDate IS NULL OR w.DT <= @ToDate)
                ORDER BY w.EntryID DESC";

            return (await db.QueryAsync<PartsWorkOrderListRow>(sql, new
            {
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                OrderNo = string.IsNullOrWhiteSpace(orderNo) ? null : orderNo.Trim(),
                FromDate = fromDate?.Date,
                ToDate = toDate?.Date.AddDays(1).AddSeconds(-1)
            }, commandTimeout: 60)).ToList();
        }

        public async Task<PartsWorkOrderDto?> GetWorkOrderByIdAsync(int workOrderId)
        {
            using var db = CreateConnection();
            const string hdrSql = "SELECT EntryID, CustCode, OrderNo, ISNULL(DT, GETDATE()) AS DT, ISNULL(DT_Promise, GETDATE()) AS DT_Promise, DTEntry FROM dbo.Parts_Work_Order WHERE EntryID = @ID";
            var header = await db.QueryFirstOrDefaultAsync<PartsWorkOrderDto>(hdrSql, new { ID = workOrderId });
            if (header == null) return null;

            const string itemsSql = @"
                SELECT woi.EntryID, woi.PWO_RefID, woi.FOI_RefID,
                       ISNULL(woi.ItemID_Main, '') AS ItemID_Main,
                       ISNULL(it.ItemName, '') AS MainItemName,
                       woi.Production_Qty
                FROM dbo.Parts_Work_Order_Items woi
                LEFT JOIN dbo.Items it ON woi.ItemID_Main = it.ItemID
                WHERE woi.PWO_RefID = @ID
                ORDER BY woi.EntryID";

            const string partsSql = @"
                SELECT p.EntryID, p.PWOI_RefID, p.ItemID_Part,
                       ISNULL(it.ItemName, '') AS PartName,
                       p.Production_Qty,
                       ISNULL(p.Parts_Type, 'Fix') AS Parts_Type,
                       ISNULL(p.PVG_RefID, 0) AS PVG_RefID,
                       ISNULL(vg.GroupName, '') AS VariableGroupName
                FROM dbo.Parts_Work_Order_Items_Parts p
                INNER JOIN dbo.Parts_Work_Order_Items woi ON p.PWOI_RefID = woi.EntryID
                LEFT JOIN dbo.Items it ON p.ItemID_Part = it.ItemID
                LEFT JOIN dbo.PartsVariableGroups vg ON p.PVG_RefID = vg.EntryID
                WHERE woi.PWO_RefID = @ID
                ORDER BY p.EntryID";

            var items = (await db.QueryAsync<PartsWorkOrderItemDto>(itemsSql, new { ID = workOrderId })).ToList();
            var parts = (await db.QueryAsync<PartsWorkOrderItemPartDto>(partsSql, new { ID = workOrderId })).ToList();

            var partsByItem = parts.GroupBy(x => x.PWOI_RefID).ToDictionary(g => g.Key, g => g.ToList());
            foreach (var it in items)
            {
                if (partsByItem.TryGetValue(it.EntryID, out var list))
                {
                    foreach (var p in list)
                    {
                        p.BomQtyPerUnit = it.Production_Qty > 0 ? Math.Max(1, p.Production_Qty / it.Production_Qty) : 1;
                    }
                    it.Parts = list;
                }
            }

            header.Items = items;
            return header;
        }

        public async Task<List<PartsWorkOrderItemPartDto>> GetWorkOrderPartsStatusAsync(int workOrderId)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID, PWOI_RefID, ItemID_Part,
                    ISNULL(ItemName_Part, '') AS PartName,
                    Production_Qty,
                    ISNULL(Parts_Type, 'Fix') AS Parts_Type,
                    ISNULL(PVG_RefID, 0) AS PVG_RefID,
                    ISNULL(GroupName, '') AS VariableGroupName,
                    ISNULL(TotalDone, 0) AS TotalDone,
                    ISNULL(InHand, 0) AS InHand,
                    ProcessName,
                    ProcessName_Next
                FROM dbo.VParts_Work_Order_Items_Parts
                WHERE PWO_RefID = @ID
                ORDER BY PWOI_RefID, EntryID";
            return (await db.QueryAsync<PartsWorkOrderItemPartDto>(sql, new { ID = workOrderId })).ToList();
        }

        public async Task<List<PartsOrderItemForWoDto>> GetOrderItemsForWorkOrderAsync(string orderNo)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    foi.ID AS FOI_RefID,
                    foi.OrderNo,
                    foi.CompItemCode AS ItemID_Main,
                    ISNULL(it.ItemName, '') AS ItemName,
                    CAST(ISNULL(foi.Qty, 0) AS INT) AS OrderQty,
                    ISNULL(wo.WoQty, 0) AS AlreadyWoQty,
                    ISNULL(bom.PartCnt, 0) AS BomPartCount
                FROM dbo.FOrderItems foi
                LEFT JOIN dbo.Items it ON foi.CompItemCode = it.ItemID
                OUTER APPLY (
                    SELECT SUM(ISNULL(wi.Production_Qty, 0)) AS WoQty
                    FROM dbo.Parts_Work_Order_Items wi
                    INNER JOIN dbo.Parts_Work_Order w ON wi.PWO_RefID = w.EntryID
                    WHERE w.OrderNo = foi.OrderNo AND wi.ItemID_Main = foi.CompItemCode
                ) wo
                OUTER APPLY (
                    SELECT COUNT(1) AS PartCnt
                    FROM dbo.Items_Parts_Details d
                    WHERE d.ItemID = foi.CompItemCode
                ) bom
                WHERE foi.OrderNo = @OrderNo
                ORDER BY foi.SortNo, foi.ID";
            return (await db.QueryAsync<PartsOrderItemForWoDto>(sql, new { OrderNo = orderNo })).ToList();
        }

        public async Task<List<PartsWorkOrderItemPartDto>> ExplodeMainItemBomAsync(string mainItemId, int mainQty)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    ISNULL(d.Part_Type, 'Fix') AS Parts_Type,
                    ISNULL(d.ItemID_Part, '') AS ItemID_Part,
                    ISNULL(p.ItemName, '') AS PartName,
                    ISNULL(d.PVG_RefID, 0) AS PVG_RefID,
                    ISNULL(vg.GroupName, '') AS VariableGroupName,
                    ISNULL(d.Qty, 1) AS BomQtyPerUnit
                FROM dbo.Items_Parts_Details d
                LEFT JOIN dbo.Items p ON d.ItemID_Part = p.ItemID
                LEFT JOIN dbo.PartsVariableGroups vg ON d.PVG_RefID = vg.EntryID
                WHERE d.ItemID = @ItemID
                ORDER BY d.EntryID";

            var bomRows = (await db.QueryAsync<PartsWorkOrderItemPartDto>(sql, new { ItemID = mainItemId })).ToList();
            int safeQty = mainQty <= 0 ? 1 : mainQty;

            foreach (var r in bomRows)
            {
                r.Production_Qty = safeQty * (r.BomQtyPerUnit <= 0 ? 1 : r.BomQtyPerUnit);
                // If Variable group, default to first part in that group so user can easily change it
                if (string.Equals(r.Parts_Type, "Variable", StringComparison.OrdinalIgnoreCase) && r.PVG_RefID > 0 && string.IsNullOrWhiteSpace(r.ItemID_Part))
                {
                    var firstVar = await db.QueryFirstOrDefaultAsync<(string ItemID, string ItemName)>(
                        @"SELECT TOP 1 vi.ItemID, ISNULL(it.ItemName, '') AS ItemName
                          FROM dbo.PartsVariableGroups_Items vi
                          LEFT JOIN dbo.Items it ON vi.ItemID = it.ItemID
                          WHERE vi.PVG_RefID = @VG ORDER BY vi.EntryID",
                        new { VG = r.PVG_RefID });
                    if (!string.IsNullOrWhiteSpace(firstVar.ItemID))
                    {
                        r.ItemID_Part = firstVar.ItemID;
                        r.PartName = firstVar.ItemName;
                    }
                }
            }

            return bomRows;
        }

        public async Task<int> SaveWorkOrderAsync(PartsWorkOrderDto dto)
        {
            using var db = CreateConnection();
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                int woId = dto.EntryID;
                if (woId == 0)
                {
                    const string insHdr = @"
                        INSERT INTO dbo.Parts_Work_Order (CustCode, OrderNo, DT, DT_Promise, DTEntry)
                        VALUES (@CustCode, @OrderNo, @DT, @DT_Promise, GETDATE());
                        SELECT CAST(SCOPE_IDENTITY() AS INT);";
                    woId = await db.ExecuteScalarAsync<int>(insHdr, new
                    {
                        CustCode = dto.CustCode.Trim(),
                        OrderNo = dto.OrderNo.Trim(),
                        dto.DT,
                        dto.DT_Promise
                    }, tx);
                }
                else
                {
                    const string updHdr = @"
                        UPDATE dbo.Parts_Work_Order
                        SET CustCode = @CustCode, OrderNo = @OrderNo, DT = @DT, DT_Promise = @DT_Promise
                        WHERE EntryID = @EntryID";
                    await db.ExecuteAsync(updHdr, new
                    {
                        EntryID = woId,
                        CustCode = dto.CustCode.Trim(),
                        OrderNo = dto.OrderNo.Trim(),
                        dto.DT,
                        dto.DT_Promise
                    }, tx);

                    // Replace unstarted child lines cleanly
                    await db.ExecuteAsync(@"
                        DELETE p FROM dbo.Parts_Work_Order_Items_Parts p
                        INNER JOIN dbo.Parts_Work_Order_Items i ON p.PWOI_RefID = i.EntryID
                        WHERE i.PWO_RefID = @PWO_RefID", new { PWO_RefID = woId }, tx);
                    await db.ExecuteAsync("DELETE FROM dbo.Parts_Work_Order_Items WHERE PWO_RefID = @PWO_RefID", new { PWO_RefID = woId }, tx);
                }

                const string insItem = @"
                    INSERT INTO dbo.Parts_Work_Order_Items (PWO_RefID, FOI_RefID, Production_Qty, ItemID_Main)
                    VALUES (@PWO_RefID, @FOI_RefID, @Production_Qty, @ItemID_Main);
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                const string insPart = @"
                    INSERT INTO dbo.Parts_Work_Order_Items_Parts (PWOI_RefID, ItemID_Part, Production_Qty, Parts_Type, PVG_RefID)
                    VALUES (@PWOI_RefID, @ItemID_Part, @Production_Qty, @Parts_Type, @PVG_RefID);";

                foreach (var item in dto.Items)
                {
                    if (string.IsNullOrWhiteSpace(item.ItemID_Main) || item.Production_Qty <= 0) continue;

                    int woiId = await db.ExecuteScalarAsync<int>(insItem, new
                    {
                        PWO_RefID = woId,
                        item.FOI_RefID,
                        item.Production_Qty,
                        ItemID_Main = item.ItemID_Main.Trim()
                    }, tx);

                    foreach (var p in item.Parts)
                    {
                        if (string.IsNullOrWhiteSpace(p.ItemID_Part) || p.Production_Qty <= 0) continue;
                        await db.ExecuteAsync(insPart, new
                        {
                            PWOI_RefID = woiId,
                            ItemID_Part = p.ItemID_Part.Trim(),
                            p.Production_Qty,
                            Parts_Type = string.IsNullOrWhiteSpace(p.Parts_Type) ? "Fix" : p.Parts_Type,
                            p.PVG_RefID
                        }, tx);
                    }
                }

                tx.Commit();
                return woId;
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        public async Task<(bool Success, string Message)> DeleteWorkOrderAsync(int workOrderId)
        {
            using var db = CreateConnection();
            int prodCount = await db.ExecuteScalarAsync<int>(@"
                SELECT COUNT(1)
                FROM dbo.Parts_Production_Association a
                INNER JOIN dbo.Parts_Work_Order_Items_Parts p ON a.P_W_O_I_P_RefID = p.EntryID
                INNER JOIN dbo.Parts_Work_Order_Items i ON p.PWOI_RefID = i.EntryID
                WHERE i.PWO_RefID = @ID", new { ID = workOrderId });

            if (prodCount > 0)
                return (false, $"Cannot delete Work Order #{workOrderId}: {prodCount} part production batch(es) are already linked.");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                await db.ExecuteAsync(@"
                    DELETE p FROM dbo.Parts_Work_Order_Items_Parts p
                    INNER JOIN dbo.Parts_Work_Order_Items i ON p.PWOI_RefID = i.EntryID
                    WHERE i.PWO_RefID = @ID", new { ID = workOrderId }, tx);
                await db.ExecuteAsync("DELETE FROM dbo.Parts_Work_Order_Items WHERE PWO_RefID = @ID", new { ID = workOrderId }, tx);
                await db.ExecuteAsync("DELETE FROM dbo.Parts_Work_Order WHERE EntryID = @ID", new { ID = workOrderId }, tx);
                tx.Commit();
                return (true, $"Work Order #{workOrderId} deleted.");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                return (false, ex.Message);
            }
        }

        // ── Phase 4: Shop-Floor Parts Production & Processwise Forwarding ────

        public async Task<List<PartsProductionWorkOrderPartRow>> GetWorkOrderPartsReadyForProductionAsync(
            string? custCode = null, string? orderNo = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID,
                    PWO_RefID,
                    PWOI_RefID,
                    ISNULL(CustCode, '') AS CustCode,
                    ISNULL(OrderNo, '') AS OrderNo,
                    DT,
                    DT_Promise,
                    ISNULL(ItemID_Main, '') AS ItemID_Main,
                    ISNULL(ItemName, '') AS ItemName,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(ItemName_Part, '') AS ItemName_Part,
                    ISNULL(Parts_Type, 'Fix') AS Parts_Type,
                    ISNULL(Production_Qty, 0) AS Production_Qty,
                    ISNULL(TotalDone, 0) AS TotalDone,
                    ISNULL(InHand, 0) AS InHand,
                    ProcessName,
                    ProcessName_Next
                FROM dbo.VParts_Work_Order_Items_Parts
                WHERE ISNULL(Production_Qty, 0) > ISNULL(TotalDone, 0)
                  AND (@CustCode IS NULL OR CustCode = @CustCode)
                  AND (@OrderNo IS NULL OR OrderNo LIKE '%' + @OrderNo + '%')
                ORDER BY PWO_RefID DESC, PWOI_RefID, EntryID";

            return (await db.QueryAsync<PartsProductionWorkOrderPartRow>(sql, new
            {
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                OrderNo = string.IsNullOrWhiteSpace(orderNo) ? null : orderNo.Trim()
            }, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> StartPartProductionBatchAsync(
            int pwoipRefId, int qty, DateTime prodDate, string userName, string machineName)
        {
            if (qty <= 0)
                return (false, "Batch quantity must be greater than zero.");

            using var db = CreateConnection();
            var partRow = await db.QueryFirstOrDefaultAsync<(int EntryID, string ItemID_Part, int Production_Qty)>(
                "SELECT EntryID, ItemID_Part, Production_Qty FROM dbo.Parts_Work_Order_Items_Parts WHERE EntryID = @ID",
                new { ID = pwoipRefId });
            if (partRow.EntryID == 0)
                return (false, "Work Order part line not found.");

            // Determine first process in ItemProcesses for this part
            int? firstProcessId = await db.QueryFirstOrDefaultAsync<int?>(@"
                SELECT TOP 1 ProcessID
                FROM dbo.ItemProcesses
                WHERE ItemID = @ItemID
                ORDER BY ISNULL(SNO, 9999), EntryID",
                new { ItemID = partRow.ItemID_Part });

            if (!firstProcessId.HasValue || firstProcessId.Value <= 0)
                return (false, $"Part '{partRow.ItemID_Part}' has no processes configured in Item Processes. Configure its process routing first.");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                const string insAssoc = @"
                    INSERT INTO dbo.Parts_Production_Association
                        (P_W_O_I_P_RefID, Qty, Forward, ItemID_Part, ProcessID, DT, UserName, MachineName, DTEntry)
                    VALUES
                        (@P_W_O_I_P_RefID, @Qty, 1, @ItemID_Part, @ProcessID, @DT, @UserName, @MachineName, GETDATE());
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int ppaId = await db.ExecuteScalarAsync<int>(insAssoc, new
                {
                    P_W_O_I_P_RefID = pwoipRefId,
                    Qty = qty,
                    ItemID_Part = partRow.ItemID_Part,
                    ProcessID = firstProcessId.Value,
                    DT = prodDate,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                const string insPpp = @"
                    INSERT INTO dbo.Parts_Production_Processwise
                        (P_P_A_RefID, P_W_O_I_P_RefID, ProcessID, DT, Qty, Rejection, ReWork,
                         Accepted, Accepted_Next, Accepted_QC, Forward, Forward_From_Production_Done,
                         UserName, MachineName, DTEntry, UserName_Accepted, MachineName_Accepted, DTEntry_Accepted)
                    VALUES
                        (@P_P_A_RefID, @P_W_O_I_P_RefID, @ProcessID, @DT, @Qty, 0, 0,
                         1, 0, 0, 0, 0,
                         @UserName, @MachineName, GETDATE(), @UserName, @MachineName, GETDATE());";

                await db.ExecuteAsync(insPpp, new
                {
                    P_P_A_RefID = ppaId,
                    P_W_O_I_P_RefID = pwoipRefId,
                    ProcessID = firstProcessId.Value,
                    DT = prodDate,
                    Qty = qty,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                tx.Commit();
                return (true, $"Started production batch #{ppaId} ({qty} pcs of {partRow.ItemID_Part}).");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error starting part production batch for PWOIP {Id}", pwoipRefId);
                return (false, ex.Message);
            }
        }

        public async Task<List<PartsProcesswiseRow>> GetProcesswiseProductionAsync(
            string? custCode = null, string? orderNo = null, int? processId = null, bool onlyActive = true)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP 500
                    EntryID,
                    P_P_A_RefID,
                    P_P_P_RefID,
                    P_W_O_I_P_RefID,
                    PWOI_RefID,
                    ISNULL(CustCode, '') AS CustCode,
                    ISNULL(OrderNo, '') AS OrderNo,
                    ISNULL(ItemID, '') AS ItemID,
                    ISNULL(ItemName, '') AS ItemName,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(ItemName_Part, '') AS ItemName_Part,
                    ProcessID,
                    ISNULL(ProcessName, '') AS ProcessName,
                    NextProcessID,
                    ProcessName_Next,
                    DT,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Rejection, 0) AS Rejection,
                    ISNULL(ReWork, 0) AS ReWork,
                    ISNULL(Accepted, 0) AS Accepted,
                    ISNULL(Forward, 0) AS Forward,
                    ISNULL(Accepted_QC, 0) AS Accepted_QC,
                    DT_QC,
                    ISNULL(Rejection_QC, 0) AS Rejection_QC,
                    ISNULL(ReWork_QC, 0) AS ReWork_QC,
                    ISNULL(Move_To_SF, 0) AS Move_To_SF,
                    ISNULL(ShowQCProcess, 0) AS ShowQCProcess,
                    UserName,
                    DTEntry
                FROM dbo.VParts_Production_Processwise
                WHERE (@OnlyActive = 0 OR ISNULL(Forward, 0) = 0)
                  AND (@CustCode IS NULL OR CustCode = @CustCode)
                  AND (@OrderNo IS NULL OR OrderNo LIKE '%' + @OrderNo + '%')
                  AND (@ProcessID IS NULL OR ProcessID = @ProcessID)
                ORDER BY EntryID DESC";

            return (await db.QueryAsync<PartsProcesswiseRow>(sql, new
            {
                OnlyActive = onlyActive ? 1 : 0,
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                OrderNo = string.IsNullOrWhiteSpace(orderNo) ? null : orderNo.Trim(),
                ProcessID = processId.HasValue && processId.Value > 0 ? processId : null
            }, commandTimeout: 60)).ToList();
        }

        public async Task<List<(int ProcessID, string ProcessName)>> GetPartsProcessesLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT ProcessID, ISNULL(Description, '') AS ProcessName
                FROM dbo.Processes
                WHERE ISNULL(Item_Catalog_Type, 0) = 1
                ORDER BY Description";
            return (await db.QueryAsync<(int ProcessID, string ProcessName)>(sql)).ToList();
        }

        public async Task<(bool Success, string Message)> AcceptProcesswiseRowAsync(
            int pppEntryId, string userName, string machineName)
        {
            using var db = CreateConnection();
            int rows = await db.ExecuteAsync(@"
                UPDATE dbo.Parts_Production_Processwise
                SET Accepted = 1,
                    UserName_Accepted = @UserName,
                    MachineName_Accepted = @MachineName,
                    DTEntry_Accepted = GETDATE()
                WHERE EntryID = @ID",
                new { ID = pppEntryId, UserName = userName, MachineName = machineName });
            return rows > 0 ? (true, "Process batch accepted.") : (false, "Batch not found.");
        }

        public async Task<(bool Success, string Message)> UpdateProcesswiseProgressAsync(
            int pppEntryId, int qty, int rejection, int rework, DateTime prodDate, string userName, string machineName)
        {
            if (qty <= 0) return (false, "Quantity must be greater than zero.");
            if (rejection < 0 || rework < 0 || (rejection + rework) > qty)
                return (false, "Rejection + Rework cannot exceed batch quantity.");

            using var db = CreateConnection();
            int rows = await db.ExecuteAsync(@"
                UPDATE dbo.Parts_Production_Processwise
                SET Qty = @Qty,
                    Rejection = @Rejection,
                    ReWork = @ReWork,
                    DT = @DT,
                    Accepted = 1,
                    UserName = @UserName,
                    MachineName = @MachineName
                WHERE EntryID = @ID AND ISNULL(Forward, 0) = 0",
                new
                {
                    ID = pppEntryId,
                    Qty = qty,
                    Rejection = rejection,
                    ReWork = rework,
                    DT = prodDate,
                    UserName = userName,
                    MachineName = machineName
                });
            return rows > 0 ? (true, "Production progress updated.") : (false, "Batch not found or already forwarded.");
        }

        public async Task<(bool Success, string Message)> ForwardProcesswiseRowAsync(
            int pppEntryId, string userName, string machineName)
        {
            using var db = CreateConnection();
            var row = await db.QueryFirstOrDefaultAsync<PartsProcesswiseRow>(@"
                SELECT EntryID, P_P_A_RefID, P_W_O_I_P_RefID, ProcessID, NextProcessID,
                       ISNULL(ItemID_Part, '') AS ItemID_Part,
                       ISNULL(ProcessName, '') AS ProcessName,
                       ProcessName_Next,
                       ISNULL(Qty, 0) AS Qty,
                       ISNULL(Rejection, 0) AS Rejection,
                       ISNULL(ReWork, 0) AS ReWork,
                       ISNULL(Move_To_SF, 0) AS Move_To_SF,
                       ISNULL(Forward, 0) AS Forward
                FROM dbo.VParts_Production_Processwise
                WHERE EntryID = @ID", new { ID = pppEntryId });

            if (row == null) return (false, "Process batch not found.");
            if (row.Forward) return (false, "This batch has already been forwarded.");

            int netQty = row.Qty - row.Rejection - row.ReWork - row.Move_To_SF;
            if (netQty <= 0)
                return (false, "Net forwardable quantity (Qty - Rejection - Rework - Moved to SF) must be greater than zero.");

            // Determine next process from view or ItemProcesses ordering
            int? nextProcessId = row.NextProcessID;
            if (!nextProcessId.HasValue && !string.IsNullOrWhiteSpace(row.ItemID_Part))
            {
                var orderedProcs = (await db.QueryAsync<int>(@"
                    SELECT ProcessID FROM dbo.ItemProcesses
                    WHERE ItemID = @ItemID
                    ORDER BY ISNULL(SNO, 9999), EntryID", new { ItemID = row.ItemID_Part })).ToList();
                int idx = orderedProcs.IndexOf(row.ProcessID);
                if (idx >= 0 && idx + 1 < orderedProcs.Count)
                    nextProcessId = orderedProcs[idx + 1];
            }

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                await db.ExecuteAsync(@"
                    UPDATE dbo.Parts_Production_Processwise
                    SET Forward = 1,
                        Accepted = 1,
                        UserName_Forward = @UserName,
                        MachineName_Forward = @MachineName,
                        DTEntry_Forward = GETDATE()
                    WHERE EntryID = @ID",
                    new { ID = pppEntryId, UserName = userName, MachineName = machineName }, tx);

                string destMessage;
                if (nextProcessId.HasValue && nextProcessId.Value > 0)
                {
                    await db.ExecuteAsync(@"
                        INSERT INTO dbo.Parts_Production_Processwise
                            (P_P_A_RefID, P_P_P_RefID, P_W_O_I_P_RefID, ProcessID, DT, Qty, Rejection, ReWork,
                             Accepted, Accepted_Next, Accepted_QC, Forward, Forward_From_Production_Done,
                             UserName, MachineName, DTEntry)
                        VALUES
                            (@P_P_A_RefID, @P_P_P_RefID, @P_W_O_I_P_RefID, @ProcessID, GETDATE(), @Qty, 0, 0,
                             0, 0, 0, 0, 0,
                             @UserName, @MachineName, GETDATE());",
                        new
                        {
                            row.P_P_A_RefID,
                            P_P_P_RefID = pppEntryId,
                            row.P_W_O_I_P_RefID,
                            ProcessID = nextProcessId.Value,
                            Qty = netQty,
                            UserName = userName,
                            MachineName = machineName
                        }, tx);
                    destMessage = $"Forwarded {netQty} pcs to next process{(string.IsNullOrWhiteSpace(row.ProcessName_Next) ? "" : $" ({row.ProcessName_Next})")}.";
                }
                else
                {
                    // Final process completed -> move to Parts_Production_Assembly
                    await db.ExecuteAsync(@"
                        INSERT INTO dbo.Parts_Production_Assembly
                            (P_P_P_RefID, DT, Qty, Forward, UserName, MachineName, DTEntry)
                        VALUES
                            (@P_P_P_RefID, GETDATE(), @Qty, 0, @UserName, @MachineName, GETDATE());",
                        new
                        {
                            P_P_P_RefID = pppEntryId,
                            Qty = netQty,
                            UserName = userName,
                            MachineName = machineName
                        }, tx);
                    destMessage = $"Final process completed — moved {netQty} pcs to Ready for Assembly.";
                }

                tx.Commit();
                return (true, destMessage);
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error forwarding PPP {Id}", pppEntryId);
                return (false, ex.Message);
            }
        }

        public async Task<(bool Success, string Message)> MoveProcesswiseToSemiFinishAsync(
            int pppEntryId, int qty, string? remarks, string userName, string machineName)
        {
            if (qty <= 0) return (false, "Quantity to move must be greater than zero.");

            using var db = CreateConnection();
            var row = await db.QueryFirstOrDefaultAsync<(int Qty, int Rejection, int ReWork, int Move_To_SF, bool Forward)>(@"
                SELECT ISNULL(Qty, 0), ISNULL(Rejection, 0), ISNULL(ReWork, 0), ISNULL(Move_To_SF, 0), ISNULL(Forward, 0)
                FROM dbo.Parts_Production_Processwise WHERE EntryID = @ID", new { ID = pppEntryId });

            int available = row.Qty - row.Rejection - row.ReWork - row.Move_To_SF;
            if (qty > available)
                return (false, $"Cannot move {qty} pcs — only {available} pcs available on this batch.");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                await db.ExecuteAsync(@"
                    INSERT INTO dbo.P_P_P_Move_To_Semi_Finish
                        (P_P_P_RefID, Qty, Opening, Remarks, UserName, MachineName, DTEntry)
                    VALUES
                        (@P_P_P_RefID, @Qty, 0, @Remarks, @UserName, @MachineName, GETDATE());",
                    new
                    {
                        P_P_P_RefID = pppEntryId,
                        Qty = qty,
                        Remarks = string.IsNullOrWhiteSpace(remarks) ? null : remarks.Trim(),
                        UserName = userName,
                        MachineName = machineName
                    }, tx);

                bool fullyMoved = (row.Move_To_SF + qty) >= (row.Qty - row.Rejection - row.ReWork);
                await db.ExecuteAsync(@"
                    UPDATE dbo.Parts_Production_Processwise
                    SET Move_To_SF = ISNULL(Move_To_SF, 0) + @Qty,
                        Forward = CASE WHEN @FullyMoved = 1 THEN 1 ELSE Forward END,
                        UserName_Forward = CASE WHEN @FullyMoved = 1 THEN @UserName ELSE UserName_Forward END,
                        MachineName_Forward = CASE WHEN @FullyMoved = 1 THEN @MachineName ELSE MachineName_Forward END,
                        DTEntry_Forward = CASE WHEN @FullyMoved = 1 THEN GETDATE() ELSE DTEntry_Forward END
                    WHERE EntryID = @ID",
                    new
                    {
                        ID = pppEntryId,
                        Qty = qty,
                        FullyMoved = fullyMoved ? 1 : 0,
                        UserName = userName,
                        MachineName = machineName
                    }, tx);

                tx.Commit();
                return (true, $"Moved {qty} pcs to Semi-Finish Store (awaiting shelf placement).");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error moving PPP {Id} to Semi-Finish", pppEntryId);
                return (false, ex.Message);
            }
        }

        // ── Phase 4: Parts QC ────────────────────────────────────────────────

        public async Task<List<PartsProcesswiseRow>> GetPartsQcQueueAsync(
            string? custCode = null, string? orderNo = null, bool includeApproved = false)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP 500
                    EntryID,
                    P_P_A_RefID,
                    P_P_P_RefID,
                    P_W_O_I_P_RefID,
                    PWOI_RefID,
                    ISNULL(CustCode, '') AS CustCode,
                    ISNULL(OrderNo, '') AS OrderNo,
                    ISNULL(ItemID, '') AS ItemID,
                    ISNULL(ItemName, '') AS ItemName,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(ItemName_Part, '') AS ItemName_Part,
                    ProcessID,
                    ISNULL(ProcessName, '') AS ProcessName,
                    NextProcessID,
                    ProcessName_Next,
                    DT,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Rejection, 0) AS Rejection,
                    ISNULL(ReWork, 0) AS ReWork,
                    ISNULL(Accepted, 0) AS Accepted,
                    ISNULL(Forward, 0) AS Forward,
                    ISNULL(Accepted_QC, 0) AS Accepted_QC,
                    DT_QC,
                    ISNULL(Rejection_QC, 0) AS Rejection_QC,
                    ISNULL(ReWork_QC, 0) AS ReWork_QC,
                    ISNULL(Move_To_SF, 0) AS Move_To_SF,
                    ISNULL(ShowQCProcess, 0) AS ShowQCProcess,
                    UserName,
                    DTEntry
                FROM dbo.VParts_Production_Processwise
                WHERE (@IncludeApproved = 1 OR ISNULL(Accepted_QC, 0) = 0)
                  AND (@CustCode IS NULL OR CustCode = @CustCode)
                  AND (@OrderNo IS NULL OR OrderNo LIKE '%' + @OrderNo + '%')
                ORDER BY ISNULL(Accepted_QC, 0) ASC, EntryID DESC";

            return (await db.QueryAsync<PartsProcesswiseRow>(sql, new
            {
                IncludeApproved = includeApproved ? 1 : 0,
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                OrderNo = string.IsNullOrWhiteSpace(orderNo) ? null : orderNo.Trim()
            }, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> ApprovePartsQcAsync(
            int pppEntryId, int rejectionQc, int reworkQc, DateTime qcDate, string userName, string machineName)
        {
            if (rejectionQc < 0 || reworkQc < 0)
                return (false, "QC Rejection and Rework quantities cannot be negative.");

            using var db = CreateConnection();
            int rows = await db.ExecuteAsync(@"
                UPDATE dbo.Parts_Production_Processwise
                SET Accepted_QC = 1,
                    DT_QC = @DT_QC,
                    Rejection_QC = @Rejection_QC,
                    ReWork_QC = @ReWork_QC,
                    UserName_QC = @UserName,
                    MachineName_QC = @MachineName,
                    DTEntry_QC = GETDATE(),
                    UserName_Accepted_QC = @UserName,
                    MachineName_Accepted_QC = @MachineName,
                    DTEntry_Accepted_QC = CONVERT(CHAR(10), GETDATE(), 120)
                WHERE EntryID = @ID",
                new
                {
                    ID = pppEntryId,
                    DT_QC = qcDate,
                    Rejection_QC = rejectionQc,
                    ReWork_QC = reworkQc,
                    UserName = userName,
                    MachineName = machineName
                });
            return rows > 0 ? (true, "Parts QC approved.") : (false, "Batch not found.");
        }

        public async Task<List<PartsLookupItem>> GetDepartmentsLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT deptid AS Code, ISNULL(name, '') AS Name
                FROM dbo.Departments
                WHERE ISNULL(Active, 1) = 1 AND ISNULL(TempDept, 0) = 0
                ORDER BY name";
            return (await db.QueryAsync<PartsLookupItem>(sql)).ToList();
        }

        public async Task<List<PartsLookupItem>> GetMainItemsCatalogLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT ItemID AS Code, ISNULL(ItemName, '') AS Name
                FROM dbo.Items
                WHERE ISNULL(Item_Catalog_Type, 0) = 0 AND ISNULL(InActive, 0) = 0
                ORDER BY ItemID";
            return (await db.QueryAsync<PartsLookupItem>(sql)).ToList();
        }

        public async Task<List<PartsProcesswiseRow>> GetPartsQcDashboardAsync(
            DateTime fromDate, DateTime toDate, string? custCode = null, string? orderNo = null,
            string? partId = null, string? mainItemId = null, string? deptId = null, int? processId = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID,
                    P_P_A_RefID,
                    P_P_P_RefID,
                    P_W_O_I_P_RefID,
                    PWOI_RefID,
                    ISNULL(CustCode, '') AS CustCode,
                    ISNULL(OrderNo, '') AS OrderNo,
                    ISNULL(ItemID, '') AS ItemID,
                    ISNULL(ItemName, '') AS ItemName,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(ItemName_Part, '') AS ItemName_Part,
                    ProcessID,
                    ISNULL(ProcessName, '') AS ProcessName,
                    NextProcessID,
                    ProcessName_Next,
                    DT,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Rejection, 0) AS Rejection,
                    ISNULL(ReWork, 0) AS ReWork,
                    ISNULL(Accepted, 0) AS Accepted,
                    ISNULL(Accepted_Next, 0) AS Accepted_Next,
                    ISNULL(Forward, 0) AS Forward,
                    ISNULL(Accepted_QC, 0) AS Accepted_QC,
                    DT_QC,
                    ISNULL(Rejection_QC, 0) AS Rejection_QC,
                    ISNULL(ReWork_QC, 0) AS ReWork_QC,
                    ISNULL(Move_To_SF, 0) AS Move_To_SF,
                    ISNULL(ShowQCProcess, 0) AS ShowQCProcess,
                    DeptID,
                    DeptName,
                    UserName,
                    DTEntry
                FROM dbo.VParts_Production_Processwise
                WHERE DT BETWEEN @FromDate AND @ToDate
                  AND (ISNULL(Forward, 0) = 0 OR (ISNULL(Forward, 0) = 1 AND ISNULL(Accepted_Next, 0) = 0))
                  AND DTEntry IS NOT NULL
                  AND (ISNULL(Qty, 0) - (ISNULL(Rejection, 0) + ISNULL(ReWork, 0) + ISNULL(Move_To_SF, 0))) > 0
                  AND (@CustCode IS NULL OR CustCode = @CustCode)
                  AND (@OrderNo IS NULL OR OrderNo = @OrderNo)
                  AND (@PartID IS NULL OR ItemID_Part = @PartID)
                  AND (@MainItemID IS NULL OR ItemID = @MainItemID)
                  AND (@DeptID IS NULL OR DeptID = @DeptID)
                  AND (@ProcessID IS NULL OR ProcessID = @ProcessID)
                ORDER BY DT, EntryID";

            return (await db.QueryAsync<PartsProcesswiseRow>(sql, new
            {
                FromDate = fromDate.Date,
                ToDate = toDate.Date.AddDays(1).AddSeconds(-1),
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                OrderNo = string.IsNullOrWhiteSpace(orderNo) ? null : orderNo.Trim(),
                PartID = string.IsNullOrWhiteSpace(partId) ? null : partId.Trim(),
                MainItemID = string.IsNullOrWhiteSpace(mainItemId) ? null : mainItemId.Trim(),
                DeptID = string.IsNullOrWhiteSpace(deptId) ? null : deptId.Trim(),
                ProcessID = processId.HasValue && processId.Value > 0 ? processId : null
            }, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> AcceptPartsQcRowAsync(
            int pppEntryId, string userName, string machineName)
        {
            using var db = CreateConnection();
            int rows = await db.ExecuteAsync(@"
                UPDATE dbo.Parts_Production_Processwise
                SET Accepted_QC = 1,
                    UserName_Accepted_QC = @UserName,
                    MachineName_Accepted_QC = @MachineName,
                    DTEntry_Accepted_QC = CONVERT(CHAR(10), GETDATE(), 120)
                WHERE EntryID = @ID",
                new { ID = pppEntryId, UserName = userName, MachineName = machineName });
            return rows > 0 ? (true, "Batch accepted into QC.") : (false, "Batch not found.");
        }

        public async Task<(bool Success, string Message)> ForwardSelectedQcRowsAsync(
            List<int> entryIds, string userName, string machineName)
        {
            if (entryIds == null || entryIds.Count == 0)
                return (false, "Select at least one accepted QC row to forward.");

            using var db = CreateConnection();
            var rows = (await db.QueryAsync<PartsProcesswiseRow>(@"
                SELECT EntryID, P_P_A_RefID, P_W_O_I_P_RefID, ProcessID, NextProcessID,
                       ISNULL(Qty, 0) AS Qty, ISNULL(Rejection, 0) AS Rejection, ISNULL(ReWork, 0) AS ReWork,
                       ISNULL(Rejection_QC, 0) AS Rejection_QC, ISNULL(ReWork_QC, 0) AS ReWork_QC,
                       ISNULL(Move_To_SF, 0) AS Move_To_SF,
                       ISNULL(Accepted_QC, 0) AS Accepted_QC, ISNULL(Forward, 0) AS Forward, ISNULL(Accepted_Next, 0) AS Accepted_Next
                FROM dbo.VParts_Production_Processwise
                WHERE EntryID IN @IDs", new { IDs = entryIds })).ToList();

            if (rows.Any(r => !r.Accepted_QC || r.Forward))
                return (false, "Can't Forward: Selected items include unaccepted (red) or already forwarded (blue) entries.");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                int forwardedCount = 0;
                foreach (var r in rows)
                {
                    int doneQty = r.QcDoneQty;
                    if (doneQty <= 0)
                    {
                        tx.Rollback();
                        return (false, $"Batch #{r.EntryID} has Done Qty <= 0 and cannot be forwarded.");
                    }

                    await db.ExecuteAsync(@"
                        UPDATE dbo.Parts_Production_Processwise
                        SET Forward = 1,
                            UserName_Forward = @UserName,
                            MachineName_Forward = @MachineName,
                            DTEntry_Forward = GETDATE()
                        WHERE EntryID = @ID",
                        new { ID = r.EntryID, UserName = userName, MachineName = machineName }, tx);

                    if (!r.NextProcessID.HasValue || r.NextProcessID.Value <= 0)
                    {
                        await db.ExecuteAsync(
                            "UPDATE dbo.Parts_Production_Processwise SET Accepted_Next = 1 WHERE EntryID = @ID",
                            new { ID = r.EntryID }, tx);

                        await db.ExecuteAsync(@"
                            INSERT INTO dbo.Parts_Production_Assembly (P_P_P_RefID, DT, Qty, Forward, UserName, MachineName, DTEntry)
                            VALUES (@P_P_P_RefID, GETDATE(), @Qty, 0, @UserName, @MachineName, GETDATE());",
                            new { P_P_P_RefID = r.EntryID, Qty = doneQty, UserName = userName, MachineName = machineName }, tx);
                    }
                    else
                    {
                        await db.ExecuteAsync(@"
                            INSERT INTO dbo.Parts_Production_Processwise
                                (P_P_A_RefID, DT, ProcessID, Qty, P_P_P_RefID, P_W_O_I_P_RefID,
                                 Rejection, ReWork, Accepted, Accepted_Next, Accepted_QC, Forward, Forward_From_Production_Done,
                                 UserName, MachineName, DTEntry)
                            VALUES
                                (@P_P_A_RefID, GETDATE(), @NextProcessID, @Qty, @P_P_P_RefID, @P_W_O_I_P_RefID,
                                 0, 0, 0, 0, 0, 0, 0,
                                 @UserName, @MachineName, GETDATE());",
                            new
                            {
                                r.P_P_A_RefID,
                                NextProcessID = r.NextProcessID.Value,
                                Qty = doneQty,
                                P_P_P_RefID = r.EntryID,
                                r.P_W_O_I_P_RefID,
                                UserName = userName,
                                MachineName = machineName
                            }, tx);
                    }
                    forwardedCount++;
                }

                tx.Commit();
                return (true, $"Forwarded {forwardedCount} QC batch(es) successfully.");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error forwarding selected QC rows");
                return (false, ex.Message);
            }
        }

        // ── Phase 4: Semi-Finish Stock & Shelf Placement ─────────────────────

        public async Task<List<PartsSemiFinishPendingRow>> GetPendingSemiFinishMovesAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID,
                    P_P_P_RefID,
                    ISNULL(CustCode, '') AS CustCode,
                    ISNULL(OrderNo, '') AS OrderNo,
                    ISNULL(ItemID, '') AS ItemID,
                    ISNULL(ItemName, '') AS ItemName,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(ItemName_Part, '') AS ItemName_Part,
                    ISNULL(ProcessName, '') AS ProcessName,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Qty_Placed, 0) AS Qty_Placed,
                    DTEntry,
                    UserName
                FROM dbo.VP_P_P_Move_To_Semi_Finish
                WHERE ISNULL(Qty, 0) > ISNULL(Qty_Placed, 0)
                ORDER BY EntryID DESC";
            return (await db.QueryAsync<PartsSemiFinishPendingRow>(sql, commandTimeout: 60)).ToList();
        }

        public async Task<List<PartsShelfLookup>> GetStoreShelfsLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    s.EntryID,
                    ISNULL(st.StoreName, '') AS StoreName,
                    ISNULL(r.RackNo, '') AS RackNo,
                    ISNULL(s.ShelfNo, '') AS ShelfNo
                FROM dbo.StoreShelfs s
                LEFT JOIN dbo.StoreRacks r ON s.Rack_RefID = r.EntryID
                LEFT JOIN dbo.Stores st ON r.Store_RefID = st.EntryID
                ORDER BY st.StoreName, r.RackNo, s.ShelfNo";
            return (await db.QueryAsync<PartsShelfLookup>(sql)).ToList();
        }

        public async Task<(bool Success, string Message)> PlaceSemiFinishOnShelfAsync(
            int mtsRefId, int shelfRefId, int qty, DateTime placeDate, string userName, string machineName)
        {
            if (shelfRefId <= 0) return (false, "Please select a store shelf.");
            if (qty <= 0) return (false, "Placement quantity must be greater than zero.");

            using var db = CreateConnection();
            var pending = await db.QueryFirstOrDefaultAsync<(int Qty, int QtyPlaced)>(@"
                SELECT ISNULL(Qty, 0), ISNULL(Qty_Placed, 0)
                FROM dbo.VP_P_P_Move_To_Semi_Finish
                WHERE EntryID = @ID", new { ID = mtsRefId });

            int remaining = pending.Qty - pending.QtyPlaced;
            if (qty > remaining)
                return (false, $"Cannot place {qty} pcs — only {remaining} pcs remaining unplaced.");

            await db.ExecuteAsync(@"
                INSERT INTO dbo.P_P_P_Move_To_Semi_Finish_Placement
                    (P_P_P_MTS_RefID, Shelf_RefID, Qty, DT, UserName, MachineName, DTEntry)
                VALUES
                    (@P_P_P_MTS_RefID, @Shelf_RefID, @Qty, @DT, @UserName, @MachineName, GETDATE());",
                new
                {
                    P_P_P_MTS_RefID = mtsRefId,
                    Shelf_RefID = shelfRefId,
                    Qty = qty,
                    DT = placeDate,
                    UserName = userName,
                    MachineName = machineName
                });
            return (true, $"Placed {qty} pcs onto shelf.");
        }

        public async Task<List<PartsSemiFinishStockRow>> GetSemiFinishStockSummaryAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    ISNULL(s.ItemID_Part, '') AS ItemID_Part,
                    ISNULL(i.ItemName, '') AS PartName,
                    ISNULL(s.NetQty, 0) AS NetQty
                FROM dbo.VParts_Semi_Finish_Stock s
                LEFT JOIN dbo.Items i ON s.ItemID_Part = i.ItemID
                WHERE ISNULL(s.NetQty, 0) <> 0
                ORDER BY s.ItemID_Part";
            return (await db.QueryAsync<PartsSemiFinishStockRow>(sql, commandTimeout: 60)).ToList();
        }

        public async Task<List<PartsSemiFinishShelfStockRow>> GetSemiFinishStockShelfwiseAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    ISNULL(s.ItemID_Part, '') AS ItemID_Part,
                    ISNULL(i.ItemName, '') AS PartName,
                    s.Shelf_RefID,
                    ISNULL(s.StoreName, '') AS StoreName,
                    ISNULL(s.RackNo, '') AS RackNo,
                    ISNULL(s.ShelfNo, '') AS ShelfNo,
                    ISNULL(s.NetQty, 0) AS NetQty
                FROM dbo.VParts_Semi_Finish_Stock_Shelfwise s
                LEFT JOIN dbo.Items i ON s.ItemID_Part = i.ItemID
                WHERE ISNULL(s.NetQty, 0) <> 0
                ORDER BY s.StoreName, s.RackNo, s.ShelfNo, s.ItemID_Part";
            return (await db.QueryAsync<PartsSemiFinishShelfStockRow>(sql, commandTimeout: 60)).ToList();
        }

        // ── Phase 4: Main Item Assembly & Finish Stock ───────────────────────

        public async Task<List<PartsAssemblyReadyRow>> GetAssemblyReadyPartsAsync(
            string? custCode = null, string? orderNo = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID,
                    P_P_P_RefID,
                    PWOI_RefID,
                    ISNULL(CustCode, '') AS CustCode,
                    ISNULL(OrderNo, '') AS OrderNo,
                    ISNULL(ItemID, '') AS ItemID,
                    ISNULL(ItemName, '') AS ItemName,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(ItemName_Part, '') AS ItemName_Part,
                    ISNULL(ProcessName, '') AS ProcessName,
                    DT,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Assembled_Qty, 0) AS Assembled_Qty,
                    ISNULL(BalanceQty, 0) AS BalanceQty,
                    ISNULL(Forward, 0) AS Forward
                FROM dbo.VParts_Production_Assembly
                WHERE ISNULL(BalanceQty, 0) > 0
                  AND (@CustCode IS NULL OR CustCode = @CustCode)
                  AND (@OrderNo IS NULL OR OrderNo LIKE '%' + @OrderNo + '%')
                ORDER BY PWOI_RefID DESC, EntryID DESC";

            return (await db.QueryAsync<PartsAssemblyReadyRow>(sql, new
            {
                CustCode = string.IsNullOrWhiteSpace(custCode) ? null : custCode.Trim(),
                OrderNo = string.IsNullOrWhiteSpace(orderNo) ? null : orderNo.Trim()
            }, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> AssembleMainItemAsync(
            int pwoiRefId, string mainItemId, int mainQty, DateTime assemblyDate, string? remarks,
            List<(int PpaRefId, int ConsumeQty)> consumedParts, string userName, string machineName)
        {
            if (string.IsNullOrWhiteSpace(mainItemId))
                return (false, "Main Item ID is required.");
            if (mainQty <= 0)
                return (false, "Assembled quantity must be greater than zero.");
            if (consumedParts == null || consumedParts.Count == 0)
                return (false, "Select at least one ready part batch to consume for assembly.");

            using var db = CreateConnection();
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                const string insMain = @"
                    INSERT INTO dbo.Parts_Main_Items
                        (ItemID, Qty, Remarks, PWOI_RefID, DT, Opening, UserName, MachineName, DTEntry)
                    VALUES
                        (@ItemID, @Qty, @Remarks, @PWOI_RefID, @DT, 0, @UserName, @MachineName, GETDATE());
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int pmiId = await db.ExecuteScalarAsync<int>(insMain, new
                {
                    ItemID = mainItemId.Trim(),
                    Qty = mainQty,
                    Remarks = string.IsNullOrWhiteSpace(remarks) ? null : remarks.Trim(),
                    PWOI_RefID = pwoiRefId,
                    DT = assemblyDate,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                foreach (var (ppaRefId, consumeQty) in consumedParts)
                {
                    if (consumeQty <= 0) continue;

                    await db.ExecuteAsync(@"
                        INSERT INTO dbo.Parts_Main_Items_PPA (P_M_I_RefID, P_P_A_RefID, Qty)
                        VALUES (@P_M_I_RefID, @P_P_A_RefID, @Qty);",
                        new { P_M_I_RefID = pmiId, P_P_A_RefID = ppaRefId, Qty = consumeQty }, tx);

                    // Mark Parts_Production_Assembly.Forward = 1 if fully consumed
                    await db.ExecuteAsync(@"
                        UPDATE a
                        SET Forward = 1,
                            UserName_Forward = @UserName,
                            MachineName_Forward = @MachineName,
                            DTEntry_Forward = GETDATE()
                        FROM dbo.Parts_Production_Assembly a
                        OUTER APPLY (
                            SELECT SUM(ISNULL(Qty, 0)) AS UsedQty
                            FROM dbo.Parts_Main_Items_PPA
                            WHERE P_P_A_RefID = a.EntryID
                        ) u
                        WHERE a.EntryID = @PpaRefId
                          AND ISNULL(u.UsedQty, 0) >= ISNULL(a.Qty, 0);",
                        new { PpaRefId = ppaRefId, UserName = userName, MachineName = machineName }, tx);
                }

                tx.Commit();
                return (true, $"Assembled {mainQty} pcs of {mainItemId} (Assembly #{pmiId}).");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error assembling Main Item {Item} for PWOI {Pwoi}", mainItemId, pwoiRefId);
                return (false, ex.Message);
            }
        }

        public async Task<List<PartsMainItemLedgerRow>> GetAssembledMainItemsLedgerAsync(
            DateTime? fromDate = null, DateTime? toDate = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP 500
                    m.EntryID,
                    m.PWOI_RefID,
                    ISNULL(w.CustCode, '') AS CustCode,
                    ISNULL(w.OrderNo, '') AS OrderNo,
                    m.ItemID,
                    ISNULL(i.ItemName, '') AS ItemName,
                    m.Qty,
                    m.DT,
                    m.Remarks,
                    m.UserName,
                    m.DTEntry
                FROM dbo.Parts_Main_Items m
                LEFT JOIN dbo.Items i ON m.ItemID = i.ItemID
                LEFT JOIN dbo.Parts_Work_Order_Items woi ON m.PWOI_RefID = woi.EntryID
                LEFT JOIN dbo.Parts_Work_Order w ON woi.PWO_RefID = w.EntryID
                WHERE (@FromDate IS NULL OR m.DT >= @FromDate)
                  AND (@ToDate IS NULL OR m.DT <= @ToDate)
                ORDER BY m.EntryID DESC";

            return (await db.QueryAsync<PartsMainItemLedgerRow>(sql, new
            {
                FromDate = fromDate?.Date,
                ToDate = toDate?.Date.AddDays(1).AddSeconds(-1)
            }, commandTimeout: 60)).ToList();
        }

        public async Task<List<PartsFinishStockRow>> GetPartsFinishStockAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    f.ItemID,
                    ISNULL(i.ItemName, '') AS ItemName,
                    ISNULL(f.NetQty, 0) AS NetQty
                FROM dbo.VParts_Finish_Stock f
                LEFT JOIN dbo.Items i ON f.ItemID = i.ItemID
                WHERE ISNULL(f.NetQty, 0) <> 0
                ORDER BY f.ItemID";
            return (await db.QueryAsync<PartsFinishStockRow>(sql, commandTimeout: 60)).ToList();
        }

        // ── Phase 5: Machine/Emp/RM Batch Header, Skip Process, SF Adjustment, Finish Adjustment & Opening Stock ──

        public async Task<List<PartsMachineLookup>> GetMachinesLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT EntryID, ISNULL(AssetID, '') AS AssetID, ISNULL(Description, '') AS Description
                FROM dbo.FixedAssets
                WHERE ISNULL(InActive, 0) = 0
                ORDER BY AssetID, Description";
            return (await db.QueryAsync<PartsMachineLookup>(sql)).ToList();
        }

        public async Task<List<PartsEmployeeLookup>> GetEmployeesLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT empid AS EmpID, ISNULL(name, '') AS Name, ISNULL(fname, '') AS FName, ISNULL(Designation, '') AS Designation
                FROM dbo.Employees
                WHERE ISNULL(empid, '') <> ''
                ORDER BY name";
            return (await db.QueryAsync<PartsEmployeeLookup>(sql)).ToList();
        }

        public async Task<List<PartsRmLookup>> GetPartsRmLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT RMID, ISNULL(RMID1, '') AS RMCode, ISNULL(RMName, '') AS RMName
                FROM dbo.RM
                WHERE ISNULL(InActive, 0) = 0
                ORDER BY ISNULL(Item_Catalog_Type, 0) DESC, RMName";
            return (await db.QueryAsync<PartsRmLookup>(sql)).ToList();
        }

        public async Task<(bool Success, string Message)> StartPartProductionBatchDetailedAsync(
            int pwoipRefId, int qty, DateTime prodDate, int? faRefId, string? empId, int? rmId, int qtyRm,
            string userName, string machineName)
        {
            if (qty <= 0) return (false, "Batch quantity must be greater than zero.");

            using var db = CreateConnection();
            var partRow = await db.QueryFirstOrDefaultAsync<(int EntryID, string ItemID_Part, int Production_Qty)>(
                "SELECT EntryID, ItemID_Part, Production_Qty FROM dbo.Parts_Work_Order_Items_Parts WHERE EntryID = @ID",
                new { ID = pwoipRefId });
            if (partRow.EntryID == 0) return (false, "Work Order part line not found.");

            int? firstProcessId = await db.QueryFirstOrDefaultAsync<int?>(@"
                SELECT TOP 1 ProcessID FROM dbo.ItemProcesses
                WHERE ItemID = @ItemID ORDER BY ISNULL(SNO, 9999), EntryID",
                new { ItemID = partRow.ItemID_Part });

            if (!firstProcessId.HasValue || firstProcessId.Value <= 0)
                return (false, $"Part '{partRow.ItemID_Part}' has no processes configured in Item Processes.");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                const string insAssoc = @"
                    INSERT INTO dbo.Parts_Production_Association
                        (P_W_O_I_P_RefID, Qty, Forward, ItemID_Part, ProcessID, DT, UserName, MachineName, DTEntry)
                    VALUES
                        (@P_W_O_I_P_RefID, @Qty, 1, @ItemID_Part, @ProcessID, @DT, @UserName, @MachineName, GETDATE());
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int ppaId = await db.ExecuteScalarAsync<int>(insAssoc, new
                {
                    P_W_O_I_P_RefID = pwoipRefId,
                    Qty = qty,
                    ItemID_Part = partRow.ItemID_Part,
                    ProcessID = firstProcessId.Value,
                    DT = prodDate,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                // Optional Parts_Production + Parts_Production_Association_Detail when Machine / Operator / RM provided
                if ((faRefId.HasValue && faRefId.Value > 0) || !string.IsNullOrWhiteSpace(empId) || (rmId.HasValue && rmId.Value > 0))
                {
                    const string insProd = @"
                        INSERT INTO dbo.Parts_Production
                            (DT, FA_RefID, ItemID_Part, Qty_Part, RMID, Qty_RM, ProcessID, EmpID, Rejection, ReWork)
                        VALUES
                            (@DT, @FA_RefID, @ItemID_Part, @Qty_Part, @RMID, @Qty_RM, @ProcessID, @EmpID, 0, 0);
                        SELECT CAST(SCOPE_IDENTITY() AS INT);";

                    int ppId = await db.ExecuteScalarAsync<int>(insProd, new
                    {
                        DT = prodDate,
                        FA_RefID = faRefId ?? 0,
                        ItemID_Part = partRow.ItemID_Part,
                        Qty_Part = qty,
                        RMID = rmId ?? 0,
                        Qty_RM = qtyRm < 0 ? 0 : qtyRm,
                        ProcessID = firstProcessId.Value,
                        EmpID = string.IsNullOrWhiteSpace(empId) ? "" : empId.Trim()
                    }, tx);

                    await db.ExecuteAsync(@"
                        INSERT INTO dbo.Parts_Production_Association_Detail (P_P_A_RefID, P_P_RefID, Qty)
                        VALUES (@P_P_A_RefID, @P_P_RefID, @Qty);",
                        new { P_P_A_RefID = ppaId, P_P_RefID = ppId, Qty = qty }, tx);
                }

                const string insPpp = @"
                    INSERT INTO dbo.Parts_Production_Processwise
                        (P_P_A_RefID, P_W_O_I_P_RefID, ProcessID, DT, Qty, Rejection, ReWork,
                         Accepted, Accepted_Next, Accepted_QC, Forward, Forward_From_Production_Done,
                         UserName, MachineName, DTEntry, UserName_Accepted, MachineName_Accepted, DTEntry_Accepted)
                    VALUES
                        (@P_P_A_RefID, @P_W_O_I_P_RefID, @ProcessID, @DT, @Qty, 0, 0,
                         1, 0, 0, 0, 0,
                         @UserName, @MachineName, GETDATE(), @UserName, @MachineName, GETDATE());";

                await db.ExecuteAsync(insPpp, new
                {
                    P_P_A_RefID = ppaId,
                    P_W_O_I_P_RefID = pwoipRefId,
                    ProcessID = firstProcessId.Value,
                    DT = prodDate,
                    Qty = qty,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                tx.Commit();
                return (true, $"Started production batch #{ppaId} ({qty} pcs of {partRow.ItemID_Part}).");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error starting detailed part production batch for PWOIP {Id}", pwoipRefId);
                return (false, ex.Message);
            }
        }

        public async Task<(bool Success, string Message)> SkipProcesswiseStepAsync(
            int pppEntryId, int newProcessId, string userName, string machineName)
        {
            if (newProcessId <= 0) return (false, "Select a target process to skip to.");

            using var db = CreateConnection();
            var current = await db.QueryFirstOrDefaultAsync<(int ProcessID, bool Forward)>(
                "SELECT ProcessID, ISNULL(Forward, 0) FROM dbo.Parts_Production_Processwise WHERE EntryID = @ID",
                new { ID = pppEntryId });
            if (current.ProcessID == 0) return (false, "Batch not found.");
            if (current.Forward) return (false, "Cannot skip process on an already forwarded batch.");
            if (current.ProcessID == newProcessId) return (false, "Target process is the same as the current process.");

            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                await db.ExecuteAsync(@"
                    INSERT INTO dbo.P_P_P_Skip_Process
                        (P_P_P_RefID, ProcessID_Old, ProcessID_New, UserName, MachineName, DTEntry)
                    VALUES
                        (@P_P_P_RefID, @ProcessID_Old, @ProcessID_New, @UserName, @MachineName, GETDATE());",
                    new
                    {
                        P_P_P_RefID = pppEntryId,
                        ProcessID_Old = current.ProcessID,
                        ProcessID_New = newProcessId,
                        UserName = userName,
                        MachineName = machineName
                    }, tx);

                await db.ExecuteAsync(@"
                    UPDATE dbo.Parts_Production_Processwise
                    SET ProcessID = @ProcessID_New
                    WHERE EntryID = @ID",
                    new { ID = pppEntryId, ProcessID_New = newProcessId }, tx);

                tx.Commit();
                return (true, "Process skipped and routing updated.");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                return (false, ex.Message);
            }
        }

        public async Task<List<PartsSfPlacementAvailableRow>> GetAvailableSfPlacementsForPartAsync(string? partId = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID,
                    ISNULL(ItemID_Part, '') AS ItemID_Part,
                    ISNULL(PartName, '') AS PartName,
                    ISNULL(ProcessName, '') AS ProcessName,
                    ISNULL(StoreName, '') AS StoreName,
                    ISNULL(RackNo, '') AS RackNo,
                    ISNULL(ShelfNo, '') AS ShelfNo,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Qty_Adjusted, 0) AS Qty_Adjusted,
                    ISNULL(NetQty, 0) AS NetQty,
                    DT
                FROM dbo.VP_P_P_Move_To_Semi_Finish_Placement
                WHERE ISNULL(NetQty, 0) > 0
                  AND (@PartID IS NULL OR ItemID_Part = @PartID)
                ORDER BY StoreName, RackNo, ShelfNo, EntryID";
            return (await db.QueryAsync<PartsSfPlacementAvailableRow>(sql, new
            {
                PartID = string.IsNullOrWhiteSpace(partId) ? null : partId.Trim()
            }, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> SaveSfToProductionAdjustmentAsync(
            int pwoipRefId, List<(int MtsfpRefId, int Qty)> shelfAllocations, string userName, string machineName)
        {
            var valid = shelfAllocations?.Where(x => x.Qty > 0).ToList() ?? new();
            if (valid.Count == 0) return (false, "Enter an adjustment quantity for at least one semi-finish shelf lot.");

            int totalQty = valid.Sum(x => x.Qty);
            using var db = CreateConnection();
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                const string insMtp = @"
                    INSERT INTO dbo.P_P_P_Move_To_Production
                        (PWOIP_RefID, Qty, UserName, MachineName, DTEntry)
                    VALUES
                        (@PWOIP_RefID, @Qty, @UserName, @MachineName, GETDATE());
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int mtpId = await db.ExecuteScalarAsync<int>(insMtp, new
                {
                    PWOIP_RefID = pwoipRefId,
                    Qty = totalQty,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                foreach (var (mtsfpRefId, qty) in valid)
                {
                    await db.ExecuteAsync(@"
                        INSERT INTO dbo.P_P_P_Move_To_Production_Detail
                            (P_P_P_MTSFP_RefID, P_P_P_MTP_RefID, Qty)
                        VALUES
                            (@P_P_P_MTSFP_RefID, @P_P_P_MTP_RefID, @Qty);",
                        new { P_P_P_MTSFP_RefID = mtsfpRefId, P_P_P_MTP_RefID = mtpId, Qty = qty }, tx);
                }

                tx.Commit();
                return (true, $"Adjusted {totalQty} pcs from Semi-Finish Stock to Work Order part line (Adj #{mtpId}).");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error saving SF-to-Production adjustment for PWOIP {Id}", pwoipRefId);
                return (false, ex.Message);
            }
        }

        public async Task<List<PartsSfAdjustmentHistoryRow>> GetSfAdjustmentHistoryAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP 300
                    m.EntryID,
                    m.PWOIP_RefID,
                    ISNULL(w.CustCode, '') AS CustCode,
                    ISNULL(w.OrderNo, '') AS OrderNo,
                    ISNULL(p.ItemID_Part, '') AS ItemID_Part,
                    ISNULL(it.ItemName, '') AS PartName,
                    m.Qty,
                    m.UserName,
                    m.DTEntry
                FROM dbo.P_P_P_Move_To_Production m
                LEFT JOIN dbo.Parts_Work_Order_Items_Parts p ON m.PWOIP_RefID = p.EntryID
                LEFT JOIN dbo.Parts_Work_Order_Items wi ON p.PWOI_RefID = wi.EntryID
                LEFT JOIN dbo.Parts_Work_Order w ON wi.PWO_RefID = w.EntryID
                LEFT JOIN dbo.Items it ON p.ItemID_Part = it.ItemID
                ORDER BY m.EntryID DESC";
            return (await db.QueryAsync<PartsSfAdjustmentHistoryRow>(sql, commandTimeout: 60)).ToList();
        }

        public async Task<List<PartsMainItemForAdjustmentRow>> GetMainItemsForAdjustmentAsync(string? search = null)
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP 300
                    m.EntryID,
                    m.PWOI_RefID,
                    ISNULL(w.CustCode, '') AS CustCode,
                    ISNULL(w.OrderNo, '') AS OrderNo,
                    m.ItemID,
                    ISNULL(i.ItemName, '') AS ItemName,
                    ISNULL(m.Qty, 0) AS Qty,
                    ISNULL(adj.ClosedQty, 0) AS AlreadyClosed,
                    ISNULL(adj.StockQty, 0) AS AlreadyStock,
                    m.DT,
                    ISNULL(m.Opening, 0) AS Opening,
                    m.Remarks
                FROM dbo.Parts_Main_Items m
                LEFT JOIN dbo.Items i ON m.ItemID = i.ItemID
                LEFT JOIN dbo.Parts_Work_Order_Items woi ON m.PWOI_RefID = woi.EntryID
                LEFT JOIN dbo.Parts_Work_Order w ON woi.PWO_RefID = w.EntryID
                OUTER APPLY (
                    SELECT SUM(ISNULL(Qty_Closed, 0)) AS ClosedQty, SUM(ISNULL(Qty_Stock, 0)) AS StockQty
                    FROM dbo.Parts_Main_Items_Adjustment a WHERE a.P_M_I_RefID = m.EntryID
                ) adj
                WHERE ISNULL(m.Qty, 0) > (ISNULL(adj.ClosedQty, 0) + ISNULL(adj.StockQty, 0))
                  AND (@Search IS NULL OR m.ItemID LIKE '%' + @Search + '%' OR i.ItemName LIKE '%' + @Search + '%' OR w.OrderNo LIKE '%' + @Search + '%')
                ORDER BY m.EntryID DESC";
            return (await db.QueryAsync<PartsMainItemForAdjustmentRow>(sql, new
            {
                Search = string.IsNullOrWhiteSpace(search) ? null : search.Trim()
            }, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> SaveMainItemAdjustmentAsync(
            int pmiRefId, int qtyClosed, int qtyStock, DateTime adjDate, string userName, string machineName)
        {
            if (qtyClosed < 0 || qtyStock < 0 || (qtyClosed + qtyStock) <= 0)
                return (false, "Enter a positive Qty Closed and/or Qty to Finish Stock.");

            using var db = CreateConnection();
            var avail = await db.QueryFirstOrDefaultAsync<int>(@"
                SELECT ISNULL(m.Qty, 0) - ISNULL((SELECT SUM(ISNULL(Qty_Closed, 0) + ISNULL(Qty_Stock, 0))
                       FROM dbo.Parts_Main_Items_Adjustment WHERE P_M_I_RefID = m.EntryID), 0)
                FROM dbo.Parts_Main_Items m WHERE m.EntryID = @ID", new { ID = pmiRefId });

            if ((qtyClosed + qtyStock) > avail)
                return (false, $"Total adjustment ({qtyClosed + qtyStock}) exceeds remaining balance ({avail}).");

            await db.ExecuteAsync(@"
                INSERT INTO dbo.Parts_Main_Items_Adjustment
                    (P_M_I_RefID, Qty_Closed, Qty_Stock, DT, UserName, MachineName, DTEntry)
                VALUES
                    (@P_M_I_RefID, @Qty_Closed, @Qty_Stock, @DT, @UserName, @MachineName, GETDATE());",
                new
                {
                    P_M_I_RefID = pmiRefId,
                    Qty_Closed = qtyClosed,
                    Qty_Stock = qtyStock,
                    DT = adjDate,
                    UserName = userName,
                    MachineName = machineName
                });
            return (true, $"Saved adjustment (Closed: {qtyClosed}, Stock: {qtyStock}).");
        }

        public async Task<List<PartsMainItemAdjustmentHistoryRow>> GetMainItemAdjustmentHistoryAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP 300
                    a.EntryID,
                    a.P_M_I_RefID,
                    ISNULL(m.ItemID, '') AS ItemID,
                    ISNULL(i.ItemName, '') AS ItemName,
                    ISNULL(a.Qty_Closed, 0) AS Qty_Closed,
                    ISNULL(a.Qty_Stock, 0) AS Qty_Stock,
                    a.DT,
                    a.UserName,
                    a.DTEntry
                FROM dbo.Parts_Main_Items_Adjustment a
                LEFT JOIN dbo.Parts_Main_Items m ON a.P_M_I_RefID = m.EntryID
                LEFT JOIN dbo.Items i ON m.ItemID = i.ItemID
                ORDER BY a.EntryID DESC";
            return (await db.QueryAsync<PartsMainItemAdjustmentHistoryRow>(sql, commandTimeout: 60)).ToList();
        }

        public async Task<(bool Success, string Message)> SaveSemiFinishOpeningStockAsync(
            string partId, int processId, int shelfRefId, int qty, DateTime openDate, string? remarks,
            string userName, string machineName)
        {
            if (string.IsNullOrWhiteSpace(partId)) return (false, "Select a Part item.");
            if (processId <= 0) return (false, "Select the completed process for this opening semi-finish part.");
            if (shelfRefId <= 0) return (false, "Select a store shelf.");
            if (qty <= 0) return (false, "Opening quantity must be greater than zero.");

            using var db = CreateConnection();
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                const string insPpp = @"
                    INSERT INTO dbo.Parts_Production_Processwise
                        (ItemID_Part_SF, ProcessID, DT, Qty, Rejection, ReWork,
                         Accepted, Accepted_Next, Accepted_QC, Forward, Forward_From_Production_Done, Move_To_SF,
                         UserName, MachineName, DTEntry)
                    VALUES
                        (@ItemID_Part_SF, @ProcessID, @DT, @Qty, 0, 0,
                         1, 0, 1, 1, 0, @Qty,
                         @UserName, @MachineName, GETDATE());
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int pppId = await db.ExecuteScalarAsync<int>(insPpp, new
                {
                    ItemID_Part_SF = partId.Trim(),
                    ProcessID = processId,
                    DT = openDate,
                    Qty = qty,
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                const string insMts = @"
                    INSERT INTO dbo.P_P_P_Move_To_Semi_Finish
                        (P_P_P_RefID, Qty, Opening, Remarks, UserName, MachineName, DTEntry)
                    VALUES
                        (@P_P_P_RefID, @Qty, 1, @Remarks, @UserName, @MachineName, GETDATE());
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int mtsId = await db.ExecuteScalarAsync<int>(insMts, new
                {
                    P_P_P_RefID = pppId,
                    Qty = qty,
                    Remarks = string.IsNullOrWhiteSpace(remarks) ? "Opening Stock" : remarks.Trim(),
                    UserName = userName,
                    MachineName = machineName
                }, tx);

                await db.ExecuteAsync(@"
                    INSERT INTO dbo.P_P_P_Move_To_Semi_Finish_Placement
                        (P_P_P_MTS_RefID, Shelf_RefID, Qty, DT, UserName, MachineName, DTEntry)
                    VALUES
                        (@P_P_P_MTS_RefID, @Shelf_RefID, @Qty, @DT, @UserName, @MachineName, GETDATE());",
                    new
                    {
                        P_P_P_MTS_RefID = mtsId,
                        Shelf_RefID = shelfRefId,
                        Qty = qty,
                        DT = openDate,
                        UserName = userName,
                        MachineName = machineName
                    }, tx);

                tx.Commit();
                return (true, $"Saved Semi-Finish Opening Stock ({qty} pcs of {partId}).");
            }
            catch (Exception ex)
            {
                tx.Rollback();
                _logger.LogError(ex, "Error saving Semi-Finish Opening Stock for {Part}", partId);
                return (false, ex.Message);
            }
        }

        public async Task<(bool Success, string Message)> SaveFinishOpeningStockAsync(
            string mainItemId, int qty, DateTime openDate, string? remarks, string userName, string machineName)
        {
            if (string.IsNullOrWhiteSpace(mainItemId)) return (false, "Select a Main Item.");
            if (qty <= 0) return (false, "Opening quantity must be greater than zero.");

            using var db = CreateConnection();
            await db.ExecuteAsync(@"
                INSERT INTO dbo.Parts_Main_Items
                    (ItemID, Qty, Remarks, PWOI_RefID, DT, Opening, UserName, MachineName, DTEntry)
                VALUES
                    (@ItemID, @Qty, @Remarks, 0, @DT, 1, @UserName, @MachineName, GETDATE());",
                new
                {
                    ItemID = mainItemId.Trim(),
                    Qty = qty,
                    Remarks = string.IsNullOrWhiteSpace(remarks) ? "Opening Stock" : remarks.Trim(),
                    DT = openDate,
                    UserName = userName,
                    MachineName = machineName
                });
            return (true, $"Saved Finish Opening Stock ({qty} pcs of {mainItemId}).");
        }
    }
}
