using Dapper;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Production
{
    public class MakerPODataAccess : IMakerPODataAccess
    {
        private readonly IConfiguration _config;

        public MakerPODataAccess(IConfiguration config)
        {
            _config = config;
        }

        private string ConnectionString => _config.GetConnectionString("DefaultConnection")
            ?? throw new InvalidOperationException("DefaultConnection configuration string is missing.");

        public async Task<List<ProcessPOLookupModel>> GetPurchaseProcessesAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT ProcessID, Description, SNO 
                           FROM Processes 
                           WHERE ProcessID IN (SELECT ProcessID FROM Processes_Purchase) 
                           ORDER BY SNO";

            return (await db.QueryAsync<ProcessPOLookupModel>(sql)).ToList();
        }

        public async Task<List<MakerPOLookupModel>> GetMakersForProcessAsync(int processId)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT VendID, VendID1, VenderName, ISNULL(MakerCapacity, 0) AS MakerCapacity, ISNULL(Balance, 0) AS Balance 
                           FROM VMakerBalances 
                           WHERE VendID IN (SELECT VendID FROM MakerProcesses WHERE ProcessID = @ProcessId) AND ISNULL(Active, 1) = 1 
                           ORDER BY VenderName";

            return (await db.QueryAsync<MakerPOLookupModel>(sql, new { ProcessId = processId })).ToList();
        }

        public async Task<List<AssignedItemLookupModel>> GetAssignedItemsForMakerAndProcessAsync(long vendId, int processId)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT I.ItemID, I.ItemName, MAX(ISNULL(VAI.Rate, 0)) AS Rate, ISNULL(MAX(VAI.Unit), 'Pcs') AS Unit 
                           FROM Items I 
                           INNER JOIN VendAssItems VAI ON I.ItemID = VAI.ItemID 
                           WHERE VAI.VendID = @VendId AND VAI.ProcessID = @ProcessId 
                           GROUP BY I.ItemID, I.ItemName
                           ORDER BY I.ItemName";

            return (await db.QueryAsync<AssignedItemLookupModel>(sql, new { VendId = vendId, ProcessId = processId })).ToList();
        }

        public async Task<List<IssuableOrderItemModel>> GetIssuableOrderItemsAsync(int processId, string itemId)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            var parameters = new DynamicParameters();
            parameters.Add("@ProcessID", processId);
            parameters.Add("@ItemID", itemId);

            var orders = (await db.QueryAsync<IssuableOrderItemModel>("IssueItems_SP", parameters, commandType: CommandType.StoredProcedure)).ToList();

            if (orders.Any())
            {
                var orderNos = orders.Select(o => o.OrderNo).Where(o => !string.IsNullOrWhiteSpace(o)).Distinct().ToList();
                if (orderNos.Any())
                {
                    const string hub1Sql = @"
                        IF OBJECT_ID('dbo.PPC_Order_Item_Hub_Schedules', 'U') IS NOT NULL
                        BEGIN
                            SELECT OrderNo, EndDate
                            FROM (
                                SELECT OrderNo, EndDate,
                                       ROW_NUMBER() OVER (PARTITION BY OrderNo ORDER BY EntryID DESC) AS rn
                                FROM dbo.PPC_Order_Item_Hub_Schedules
                                WHERE OrderNo IN @OrderNos
                                  AND ItemID = @ItemID
                                  AND LTRIM(RTRIM(Hub_Name)) IN ('1', 'Hub 1')
                                  AND EndDate IS NOT NULL
                            ) t
                            WHERE rn = 1;
                        END";

                    var hub1Rows = (await db.QueryAsync<(string OrderNo, DateTime EndDate)>(
                        hub1Sql, new { OrderNos = orderNos, ItemID = itemId })).ToList();

                    var hub1Map = hub1Rows.ToDictionary(r => r.OrderNo, r => r.EndDate, StringComparer.OrdinalIgnoreCase);
                    foreach (var order in orders)
                    {
                        if (!string.IsNullOrWhiteSpace(order.OrderNo) && hub1Map.TryGetValue(order.OrderNo, out var endDate))
                        {
                            order.Hub1EndDate = endDate;
                        }
                    }
                }
            }

            return orders;
        }

        public async Task<List<EmployeeLookupModel>> GetEmployeesAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT EmpID, Name, ISNULL(Designation, '') AS Designation 
                           FROM Employees 
                           WHERE ISNULL(Active, 1) = 1 
                           ORDER BY Name";

            return (await db.QueryAsync<EmployeeLookupModel>(sql)).ToList();
        }

        public async Task<List<SteelTypeLookupModel>> GetSteelTypesAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT SteelID, SteelType FROM SteelTypes ORDER BY SteelType";

            return (await db.QueryAsync<SteelTypeLookupModel>(sql)).ToList();
        }

        public async Task<List<MakerBalanceSummaryModel>> GetMakerStockBalancesAsync(long vendId)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT ProcessName, ItemCode, ItemName, SUM(RemQty) AS RemQty 
                           FROM VMakerIssItems 
                           WHERE VendID = @VendId AND ISNULL(RemQty, 0) > 0 
                           GROUP BY ProcessName, ItemCode, ItemName";

            return (await db.QueryAsync<MakerBalanceSummaryModel>(sql, new { VendId = vendId })).ToList();
        }

        public async Task<List<MakerHistorySummaryModel>> GetMakerIssuanceHistoryAsync(long vendId)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT TOP 10 EntryID, ProcessName, ItemCode, ItemName, DT, IssQty, Rate, IssValue, ReturnDT, Priority 
                           FROM VMakerIssItems 
                           WHERE VendID = @VendId 
                           ORDER BY DT DESC, EntryID DESC";

            return (await db.QueryAsync<MakerHistorySummaryModel>(sql, new { VendId = vendId })).ToList();
        }

        public async Task<string> GetNextMasterPONoAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            DateTime today = DateTime.Today;
            string datePattern = today.ToString("MMyy");

            string sql = @"SELECT MAX(CAST(LEFT(MasterPONo, CHARINDEX('/', MasterPONo) - 1) AS INT)) 
                           FROM VendIssued 
                           WHERE RIGHT(MasterPONo, 4) = @DatePattern AND MasterPONo IS NOT NULL AND CHARINDEX('/', MasterPONo) > 0";

            int maxNo = await db.ExecuteScalarAsync<int?>(sql, new { DatePattern = datePattern }) ?? 0;
            return $"{maxNo + 1}/{datePattern}";
        }

        public async Task<string> GetNextBatchNoAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT MAX(CAST(RIGHT(Batch_No, LEN(Batch_No) - 3) AS INT)) 
                           FROM VendIssdDetail 
                           WHERE Batch_No LIKE 'B17%' AND ISNUMERIC(RIGHT(Batch_No, LEN(Batch_No) - 3)) = 1";

            int maxBatch = await db.ExecuteScalarAsync<int?>(sql) ?? 0;
            return $"B17{maxBatch + 1}";
        }

        public async Task<long> SaveMakerPOAsync(CreateMakerPOHeaderModel header, List<CreateMakerPOLineModel> lines, string userName, int userId, string machineName)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            db.Open();
            using var trans = db.BeginTransaction();

            try
            {
                DateTime dt = header.DT;
                string datePattern = dt.ToString("MMyy");
                string dtFormatted = dt.ToString("ddMMyy");
                string dtSearchFormatted = dt.ToString("dd MMM yy");

                // Generate ONE MasterPONo for the entire PO inside the active transaction
                const string masterPoSql = @"
                    SELECT MAX(CAST(LEFT(MasterPONo, CHARINDEX('/', MasterPONo) - 1) AS INT))
                    FROM VendIssued WITH (UPDLOCK, HOLDLOCK)
                    WHERE RIGHT(MasterPONo, 4) = @DatePattern
                      AND MasterPONo IS NOT NULL
                      AND CHARINDEX('/', MasterPONo) > 0";
                int maxMasterNo = await db.ExecuteScalarAsync<int?>(masterPoSql, new { DatePattern = datePattern }, trans) ?? 0;
                string masterPoNo = $"{maxMasterNo + 1}/{datePattern}";
                header.MasterPONo = masterPoNo;

                // 1. Get last Header M-ISU sequence for this date
                const string headerNoSql = @"
                    SELECT MAX(TRY_CAST(SUBSTRING(RecieptID, 13, 50) AS INT))
                    FROM VendIssued WITH (UPDLOCK, HOLDLOCK)
                    WHERE CONVERT(varchar, DT, 6) = @DtSearch AND RecieptID LIKE 'M-ISU-%' AND LEN(RecieptID) > 12";
                int lastHeaderNo = await db.ExecuteScalarAsync<int?>(headerNoSql, new { DtSearch = dtSearchFormatted }, trans) ?? 0;

                // 2. Get last Detail ISU sequence
                const string detailNoSql = @"
                    SELECT MAX(TRY_CAST(SUBSTRING(RecieptID, 11, 50) AS INT))
                    FROM VendIssdDetail WITH (UPDLOCK, HOLDLOCK)
                    WHERE RecieptID LIKE 'ISU-%' AND LEN(RecieptID) > 10";
                int lastDetailNo = await db.ExecuteScalarAsync<int?>(detailNoSql, transaction: trans) ?? 0;

                const string insertHeaderSql = @"INSERT INTO VendIssued (
                                                VendID, DT, RecieptID, UserID, ProcessID, ItemID, UserName, MachineName,
                                                SpecialInstructions, ExcessQtyPercentage, MaximumRcvingsAgainstPO, MasterPONo,
                                                SampleProvided, DrawingProvided, ForgingProvided, SteelProvided, Authorized,
                                                IssEmpID, SteelType_RefID, DTEntry
                                           ) VALUES (
                                                @VendID, @DT, @RecieptID, @UserID, @ProcessID, @ItemID, @UserName, @MachineName,
                                                @SpecialInstructions, @ExcessQtyPercentage, @MaximumRcvingsAgainstPO, @MasterPONo,
                                                @SampleProvided, @DrawingProvided, @ForgingProvided, @SteelProvided, @Authorized,
                                                @IssEmpID, @SteelType_RefID, GETDATE()
                                           );
                                           SELECT SCOPE_IDENTITY();";

                long firstHeaderEntryId = 0;

                // Legacy parity: ONE VendIssued header + unique M-ISU RecieptID per distinct ItemCode,
                // all sharing the same MasterPONo. Multiple order lines for the same ItemCode share that item's header.
                var itemGroups = lines.GroupBy(l => l.ItemCode ?? string.Empty, StringComparer.OrdinalIgnoreCase);

                foreach (var itemGroup in itemGroups)
                {
                    lastHeaderNo++;
                    string headerReceiptId = $"M-ISU-{dtFormatted}{lastHeaderNo}";
                    string groupItemId = !string.IsNullOrWhiteSpace(itemGroup.Key) ? itemGroup.Key : header.ItemID;

                    long headerEntryId = await db.ExecuteScalarAsync<long>(insertHeaderSql, new
                    {
                        header.VendID,
                        header.DT,
                        RecieptID = headerReceiptId,
                        UserID = userId,
                        header.ProcessID,
                        ItemID = groupItemId,
                        UserName = userName,
                        MachineName = machineName,
                        header.SpecialInstructions,
                        header.ExcessQtyPercentage,
                        header.MaximumRcvingsAgainstPO,
                        MasterPONo = masterPoNo,
                        header.SampleProvided,
                        header.DrawingProvided,
                        header.ForgingProvided,
                        header.SteelProvided,
                        Authorized = 1,
                        header.IssEmpID,
                        header.SteelType_RefID
                    }, trans);

                    if (firstHeaderEntryId == 0)
                        firstHeaderEntryId = headerEntryId;

                    // 4. Insert Lines for this ItemCode into VendIssdDetail
                    foreach (var line in itemGroup)
                {
                    lastDetailNo++;
                    string detailReceiptId = $"ISU-{dtFormatted}{lastDetailNo}";

                    long rcvdRefId = line.Rcvd_RefID;

                    // If this is a Stock-OrderIss line, ensure stock order prerequisites & receiving records exist
                    if (string.Equals(line.OrderNo, "Stock-OrderIss", StringComparison.OrdinalIgnoreCase))
                    {
                        // 1. ForeignCustomers check/insert
                        string ensureCustSql = @"IF NOT EXISTS (SELECT 1 FROM ForeignCustomers WHERE CustCode = 'Stock' AND Country = 'PK')
                                                 INSERT INTO ForeignCustomers (Custcode, Country) VALUES ('Stock', 'PK');";
                        await db.ExecuteAsync(ensureCustSql, transaction: trans);

                        // 2. FCustomerOrders check/insert
                        string ensureOrderSql = @"IF NOT EXISTS (SELECT 1 FROM FCustomerOrders WHERE OrderNo = 'Stock-OrderIss')
                                                  INSERT INTO FCustomerOrders (CustCode, Country, OrderNo, DT) VALUES ('Stock', 'PK', 'Stock-OrderIss', @Dt);";
                        await db.ExecuteAsync(ensureOrderSql, new { Dt = header.DT }, trans);

                        // 3. FCustomerCatalog check/insert
                        string ensureCatalogSql = @"IF NOT EXISTS (SELECT 1 FROM FCustomerCatalog WHERE Custcode = 'Stock' AND Country = 'PK' AND CompItemID = @ItemCode)
                                                    INSERT INTO FCustomerCatalog (Custcode, Country, ItemID, CompItemID) VALUES ('Stock', 'PK', @ItemCode, @ItemCode);";
                        await db.ExecuteAsync(ensureCatalogSql, new { ItemCode = line.ItemCode }, trans);

                        // 4. FOrderItems check/insert or update
                        string upsertOrderItemSql = @"IF NOT EXISTS (SELECT 1 FROM FOrderItems WHERE OrderNo = 'Stock-OrderIss' AND CompItemCode = @ItemCode)
                                                          INSERT INTO FOrderItems (OrderNo, ItemCode, CompItemCode, Qty, DeliveryDT, Stamps, Quality, Remarks)
                                                          VALUES ('Stock-OrderIss', @ItemCode, @ItemCode, @Qty, @Dt, '', '', '');
                                                      ELSE
                                                          UPDATE FOrderItems SET Qty = Qty + @Qty WHERE OrderNo = 'Stock-OrderIss' AND CompItemCode = @ItemCode;";
                        await db.ExecuteAsync(upsertOrderItemSql, new { ItemCode = line.ItemCode, Qty = line.IssQty, Dt = header.DT }, trans);

                        // 5. StockOrderOpening check/insert or update
                        string checkSooSql = @"SELECT ISNULL(MAX(EntryID), 0) FROM StockOrderOpening WHERE ItemID = @ItemCode AND ProcessID = @ProcessId;";
                        long sooEntryId = await db.ExecuteScalarAsync<long>(checkSooSql, new { ItemCode = line.ItemCode, ProcessId = header.ProcessID }, trans);

                        if (sooEntryId == 0)
                        {
                            string insertSooSql = @"INSERT INTO StockOrderOpening (ItemID, ProcessID, Qty, Location, UserName, MachineName, Shelf_RefID, Remarks)
                                                    VALUES (@ItemCode, @ProcessId, @Qty, '', @UserName, @MachineName, 0, '');
                                                    SELECT SCOPE_IDENTITY();";
                            sooEntryId = await db.ExecuteScalarAsync<long>(insertSooSql, new
                            {
                                ItemCode = line.ItemCode,
                                ProcessId = header.ProcessID,
                                Qty = line.IssQty,
                                UserName = userName,
                                MachineName = machineName
                            }, trans);
                        }
                        else
                        {
                            string updateSooSql = @"UPDATE StockOrderOpening SET Qty = Qty + @Qty WHERE EntryID = @EntryId;";
                            await db.ExecuteAsync(updateSooSql, new { Qty = line.IssQty, EntryId = sooEntryId }, trans);
                        }

                        // 6. VendReceived header insert
                        string insertVendRcvSql = @"INSERT INTO VendReceived (VendID, DT, RecieptID, UserID, ProcessID, Issuance_RefID)
                                                    VALUES (@VendId, @Dt, '', @UserId, @ProcessId, 0);
                                                    SELECT SCOPE_IDENTITY();";
                        long rcvEntryId = await db.ExecuteScalarAsync<long>(insertVendRcvSql, new
                        {
                            VendId = header.VendID,
                            Dt = header.DT,
                            UserId = userId,
                            ProcessId = header.ProcessID
                        }, trans);

                        // 7. Get Previous Process ID
                        long prevProcessId = 0;
                        try
                        {
                            var pParams = new DynamicParameters();
                            pParams.Add("@ItemCode", line.ItemCode);
                            pParams.Add("@ProcID", header.ProcessID);
                            pParams.Add("@PrevProcID", dbType: DbType.Int32, direction: ParameterDirection.Output);
                            await db.ExecuteAsync("SP_GetPrevProcID", pParams, transaction: trans, commandType: CommandType.StoredProcedure);
                            int? outProcId = pParams.Get<int?>("@PrevProcID");
                            prevProcessId = outProcId ?? 0;
                        }
                        catch
                        {
                            string fallbackSql = @"DECLARE @SNo INT = (SELECT TOP 1 ItemSNo FROM VItemProcesses WHERE IsExist = @ItemCode AND ProcessID = @ProcessId);
                                                   SELECT ISNULL((SELECT TOP 1 ProcessID FROM VItemProcesses WHERE IsExist = @ItemCode AND ItemSNo < @SNo ORDER BY ItemSNo DESC), 0);";
                            prevProcessId = await db.ExecuteScalarAsync<long?>(fallbackSql, new { ItemCode = line.ItemCode, ProcessId = header.ProcessID }, trans) ?? 0;
                        }

                        // 8. VendRcvdDetail insert
                        string insertRcvDetailSql = @"INSERT INTO VendRcvdDetail (
                                                          RefID, ItemCode, RecieptID, RcvdQty, Rate, LotNo, NextProcessID, OrderNo,
                                                          CountedBy, Issue_RefID, ProcessID, RcvdWeight, Opening_RefID
                                                      ) VALUES (
                                                          @RefId, @ItemCode, '', @RcvdQty, 0, '0', @NextProcessId, 'Stock-OrderIss',
                                                          @CountedBy, 0, @PrevProcessId, 0, @OpeningRefId
                                                      );
                                                      SELECT SCOPE_IDENTITY();";
                        long rcvdDetailEntryId = await db.ExecuteScalarAsync<long>(insertRcvDetailSql, new
                        {
                            RefId = rcvEntryId,
                            ItemCode = line.ItemCode,
                            RcvdQty = line.IssQty,
                            NextProcessId = header.ProcessID,
                            CountedBy = line.CountedBy ?? "",
                            PrevProcessId = prevProcessId,
                            OpeningRefId = sooEntryId
                        }, trans);

                        rcvdRefId = rcvdDetailEntryId;
                    }

                    string insertLineSql = @"INSERT INTO VendIssdDetail (
                                                RefID, RecieptID, ItemCode, Rate, IssQty, ReqAuth, OrderNo, RcvProcessID,
                                                ReturnDT, Priority, Rcvd_RefID, LotNo, ReWorkLot, Repair_RefID, Batch_No,
                                                CountedBy, VID_EmpID
                                             ) VALUES (
                                                @RefID, @RecieptID, @ItemCode, @Rate, @IssQty, 0, @OrderNo, @RcvProcessID,
                                                @ReturnDT, @Priority, @Rcvd_RefID, '0', 0, 0, @Batch_No,
                                                @CountedBy, @VID_EmpID
                                             );
                                             SELECT SCOPE_IDENTITY();";

                    long lineEntryId = await db.ExecuteScalarAsync<long>(insertLineSql, new
                    {
                        RefID = headerEntryId,
                        RecieptID = detailReceiptId,
                        ItemCode = line.ItemCode,
                        Rate = line.Rate,
                        IssQty = line.IssQty,
                        OrderNo = line.OrderNo,
                        RcvProcessID = line.ReturnProcessID,
                        ReturnDT = line.ReturnDT,
                        Priority = line.Priority,
                        Rcvd_RefID = rcvdRefId,
                        Batch_No = line.BatchNo,
                        CountedBy = line.CountedBy,
                        VID_EmpID = line.IssEmpID
                    }, trans);

                    // Insert Return Date record
                    string insertReturnDtSql = @"INSERT INTO VendIssdDetail_ReturnDTs (VIS_RefID, IssQty, RcvQty, ReturnDT)
                                                 VALUES (@VIS_RefID, @IssQty, 0, @ReturnDT)";

                    await db.ExecuteAsync(insertReturnDtSql, new
                    {
                        VIS_RefID = lineEntryId,
                        IssQty = line.IssQty,
                        ReturnDT = line.ReturnDT
                    }, trans);

                    // Insert More Details if Checker Employee exists
                    if (!string.IsNullOrWhiteSpace(header.CheckerEmpID))
                    {
                        string insertMoreSql = @"INSERT INTO VendIssdDetail_MoreDetails (VID_RefID, EmpID)
                                                 VALUES (@VID_RefID, @EmpID)";

                        await db.ExecuteAsync(insertMoreSql, new { VID_RefID = lineEntryId, EmpID = header.CheckerEmpID }, trans);
                    }

                    // Insert Auth Detail
                    string insertAuthSql = @"INSERT INTO VendIssAuthDetail (UserID, IssID, DT)
                                             VALUES (@UserID, @IssID, GETDATE())";

                    await db.ExecuteAsync(insertAuthSql, new { UserID = userId, IssID = lineEntryId }, trans);

                    // Auto assign item to maker if not previously assigned
                    string checkAssignedSql = @"SELECT COUNT(1) FROM VendAssItems 
                                                WHERE VendID = @VendID AND ProcessID = @ProcessID AND ItemID = @ItemID";

                    int countAssigned = await db.ExecuteScalarAsync<int>(checkAssignedSql, new
                    {
                        header.VendID,
                        header.ProcessID,
                        ItemID = line.ItemCode
                    }, trans);

                    if (countAssigned == 0)
                    {
                        string autoAssignSql = @"INSERT INTO VendAssItems (VendID, ProcessID, ItemID, Rate, Unit, Remarks)
                                                 VALUES (@VendID, @ProcessID, @ItemID, @Rate, 'Pcs', 'Auto')";

                        await db.ExecuteAsync(autoAssignSql, new
                        {
                            header.VendID,
                            header.ProcessID,
                            ItemID = line.ItemCode,
                            Rate = line.Rate > 0 ? line.Rate : 1m
                        }, trans);
                    }

                    // Execute inventory update stored procedure
                    var spParams = new DynamicParameters();
                    spParams.Add("@ItemCode", line.ItemCode);
                    spParams.Add("@ProcessID", header.ProcessID);
                    spParams.Add("@Qty", line.IssQty);
                    spParams.Add("@OrderNo", line.OrderNo);
                    spParams.Add("@Rcvd_RefID", 0);

                    await db.ExecuteAsync("SP_UpdateForIARNew", spParams, trans, commandType: CommandType.StoredProcedure);

                    // Insert PrintSession record
                    string insertPrintSessionSql = @"INSERT INTO PrintSession (RecieptNo) VALUES (@RecieptNo)";
                    await db.ExecuteAsync(insertPrintSessionSql, new { RecieptNo = detailReceiptId }, trans);
                    }
                }

                trans.Commit();
                return firstHeaderEntryId;
            }
            catch
            {
                trans.Rollback();
                throw;
            }
        }
    }
}
