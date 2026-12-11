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
    public class CreateDispatchListDataAccess : ICreateDispatchListDataAccess
    {
        private readonly IConfiguration _config;

        public CreateDispatchListDataAccess(IConfiguration config)
        {
            _config = config;
        }

        private string ConnectionString => _config.GetConnectionString("DefaultConnection")
            ?? _config.GetConnectionString("ImpulseConnection")
            ?? string.Empty;

        public async Task<List<LookupItemString>> GetCustomersAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = "SELECT DISTINCT CustCode AS Id, CustCode AS Name FROM ForeignCustomers ORDER BY CustCode";
            return (await db.QueryAsync<LookupItemString>(sql)).ToList();
        }

        public async Task<List<string>> GetCountriesByCustomerAsync(string custCode)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = "SELECT DISTINCT Country FROM ForeignCustomers WHERE CustCode = @CustCode ORDER BY Country";
            return (await db.QueryAsync<string>(sql, new { CustCode = custCode })).ToList();
        }

        public async Task<List<LookupItemInt>> GetMakersAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT 0 AS Id, '<All Makers>' AS Name
                UNION ALL
                SELECT VendID AS Id, ISNULL('{ ' + VendID1 + ' } ' + VenderName, VenderName) AS Name
                FROM Makers
                ORDER BY Name";
            return (await db.QueryAsync<LookupItemInt>(sql)).ToList();
        }

        public async Task<List<LookupItemString>> GetArticlesAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT ItemID AS Id,
                       ItemID + ' ' + ItemName + ' { ' + ISNULL(Attributes,'') + ' }' AS Name
                FROM Items
                WHERE InActive = 0
                ORDER BY ItemName";
            return (await db.QueryAsync<LookupItemString>(sql)).ToList();
        }

        public async Task<List<FinalizedLotItem>> GetAvailableFinalizedLotsAsync(DispatchListFilter filter)
        {
            if (string.IsNullOrWhiteSpace(filter.CustCode))
            {
                return new List<FinalizedLotItem>();
            }

            using IDbConnection db = new SqlConnection(ConnectionString);

            string sql = @"
                SELECT VRD_EntryID, VendID1, VenderName, InternalRefNo, DT,
                       Description, ProcessID, ItemCode, ItemName, ItemSize, SizeUnit,
                       RcvdQty, ISNULL(Wastage, 0) AS Wastage, ISNULL(LostQty, 0) AS LostQty,
                       ISNULL(IssQty, 0) AS IssQty, ISNULL(ReWorkQty, 0) AS ReWorkQty,
                       OrderNo, LotNo
                FROM VVendReceivingList
                WHERE CustCode = @CustCode
                  AND (RcvdQty - ISNULL(Wastage,0) - ISNULL(LostQty,0) - ISNULL(ReWorkQty,0)) > IssQty
                  AND ReqAuth = 0
                  AND NextProcessID IS NULL";

            var p = new DynamicParameters();
            p.Add("@CustCode", filter.CustCode);

            // In legacy VB6 parity: If LotNo is specified, bypass the date range filter so removed or past lots can be found
            if (!string.IsNullOrWhiteSpace(filter.LotNo))
            {
                sql += " AND LotNo LIKE @LotNo";
                p.Add("@LotNo", $"%{filter.LotNo.Trim()}%");
            }
            else
            {
                sql += " AND OnlyDT >= @DtFrom AND OnlyDT <= @DtTo";
                p.Add("@DtFrom", filter.DtFrom.Date);
                p.Add("@DtTo", filter.DtTo.Date.AddDays(1).AddTicks(-1));
            }

            if (filter.MakerId > 0)
            {
                sql += " AND VendID = @VendID";
                p.Add("@VendID", filter.MakerId);
            }

            if (!string.IsNullOrWhiteSpace(filter.ArticleId) && filter.ArticleId != "0")
            {
                sql += " AND ItemCode = @ItemCode";
                p.Add("@ItemCode", filter.ArticleId.Trim());
            }

            if (!string.IsNullOrWhiteSpace(filter.OrderNo))
            {
                sql += " AND OrderNo LIKE @OrderNo";
                p.Add("@OrderNo", $"%{filter.OrderNo.Trim()}%");
            }

            sql += " ORDER BY DT";

            var list = (await db.QueryAsync<FinalizedLotItem>(sql, p)).ToList();
            foreach (var item in list)
            {
                item.DispatchQty = item.AvailQty;
            }

            return list;
        }

        public async Task<string?> GetInnerLabelReportNameAsync(string custCode, string country, bool otherLabel = false, bool manualQty = false)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            if (manualQty)
            {
                string col = otherLabel ? "Inner_Label_Manual_II" : "Inner_Label_Manual_I";
                string sql = $"SELECT TOP 1 {col} FROM ForeignCustomers WHERE CustCode = @CustCode AND Country = @Country";
                string? reportName = await db.ExecuteScalarAsync<string>(sql, new { CustCode = custCode, Country = country });
                return string.IsNullOrWhiteSpace(reportName) ? null : reportName.Trim();
            }
            else
            {
                const string sql = "SELECT TOP 1 InnerPackingLabel FROM ForeignCustomers WHERE CustCode = @CustCode AND Country = @Country";
                string? reportName = await db.ExecuteScalarAsync<string>(sql, new { CustCode = custCode, Country = country });
                if (string.IsNullOrWhiteSpace(reportName)) return null;

                reportName = reportName.Trim();
                if (otherLabel)
                {
                    if (reportName.EndsWith(".rpt", StringComparison.OrdinalIgnoreCase))
                    {
                        reportName = reportName.Substring(0, reportName.Length - 4) + "_II.rpt";
                    }
                    else
                    {
                        reportName = reportName + "_II.rpt";
                    }
                }
                return reportName;
            }
        }

        public async Task<LoadedDispatchListForEdit?> GetDispatchListForEditAsync(long entryId)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            const string headerSql = @"
                SELECT EntryID, DispatchListNo, CustCode, Country, ISNULL(Finalyzed, 0) AS Finalyzed
                FROM DispatchList
                WHERE EntryID = @EntryID";

            var header = await db.QueryFirstOrDefaultAsync<LoadedDispatchListForEdit>(headerSql, new { EntryID = entryId });
            if (header == null) return null;

            const string linesSql = @"
                SELECT DispatchListDetail_Inners.EntryID AS InnerEntryID,
                       DispatchListDetail_Inners.Qty,
                       DispatchListDetails_Adv.ItemCode,
                       Items.ItemName,
                       DispatchListDetails_Adv.ProcessID,
                       Processes.Description AS ProcessDescription,
                       ISNULL(DispatchListDetail_Inners.CartonNo, 0) AS CartonNo,
                       ISNULL(DispatchListDetail_Inners.Lots, '') AS LotNo,
                       ISNULL(DispatchListDetail_Inners.InternalNos, '') AS OrderNo
                FROM DispatchListDetails_Adv
                INNER JOIN VDispatchListDetail_Inners DispatchListDetail_Inners ON DispatchListDetails_Adv.EntryID = DispatchListDetail_Inners.RefID
                INNER JOIN Items ON DispatchListDetails_Adv.ItemCode = Items.ItemID
                LEFT JOIN Processes ON DispatchListDetails_Adv.ProcessID = Processes.ProcessID
                WHERE DispatchListDetails_Adv.RefID = @EntryID
                ORDER BY DispatchListDetails_Adv.EntryID, DispatchListDetail_Inners.EntryID";

            header.Items = (await db.QueryAsync<DispatchListStagedItem>(linesSql, new { EntryID = entryId })).ToList();
            return header;
        }

        public async Task<SaveDispatchListResult> SaveDispatchListAsync(SaveDispatchListRequest request)
        {
            if (string.IsNullOrWhiteSpace(request.DispatchListNo))
            {
                return new SaveDispatchListResult { Success = false, Message = "Please provide a Dispatch List Number." };
            }

            if (request.Items == null || !request.Items.Any())
            {
                return new SaveDispatchListResult { Success = false, Message = "No items staged for dispatch." };
            }

            using IDbConnection db = new SqlConnection(ConnectionString);
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                long lEntryID = request.EntryID;

                if (lEntryID == 0)
                {
                    // 1. Insert New DispatchList Header
                    lEntryID = await db.ExecuteScalarAsync<long>(@"
                        INSERT INTO DispatchList (DispatchListNo, UserName, MachineName, DT, EntryDT, CustCode, Country, NewFormat)
                        VALUES (@DispatchListNo, @UserName, @MachineName, @DT, @EntryDT, @CustCode, @Country, 1);
                        SELECT CAST(SCOPE_IDENTITY() AS BIGINT);",
                        new
                        {
                            DispatchListNo = request.DispatchListNo,
                            UserName = request.UserName,
                            MachineName = request.MachineName,
                            DT = DateTime.Today,
                            EntryDT = DateTime.Now,
                            CustCode = request.CustCode,
                            Country = request.Country
                        }, tx);
                }
                else
                {
                    // Update Header
                    await db.ExecuteAsync(@"
                        UPDATE DispatchList
                        SET DispatchListNo = @DispatchListNo,
                            CustCode = @CustCode,
                            Country = @Country
                        WHERE EntryID = @EntryID",
                        new
                        {
                            DispatchListNo = request.DispatchListNo,
                            CustCode = request.CustCode,
                            Country = request.Country,
                            EntryID = lEntryID
                        }, tx);

                    // Handle Deleted Rows: revert IssQty and remove inner records
                    if (request.DeletedInnerIDs != null && request.DeletedInnerIDs.Any())
                    {
                        var delDetails = (await db.QueryAsync<DelDetailRecord>(@"
                            SELECT VRD_RefID, Qty
                            FROM DispatchListDetail_VRD
                            WHERE DLDC_RefID IN @DelIDs",
                            new { DelIDs = request.DeletedInnerIDs }, tx)).ToList();

                        foreach (var d in delDetails)
                        {
                            await db.ExecuteAsync(@"
                                UPDATE VendRcvdDetail
                                SET IssQty = CASE WHEN ISNULL(IssQty, 0) - @Qty < 0 THEN 0 ELSE ISNULL(IssQty, 0) - @Qty END
                                WHERE EntryID = @VRD_RefID",
                                new { Qty = d.Qty, VRD_RefID = d.VRD_RefID }, tx);
                        }

                        await db.ExecuteAsync("DELETE FROM DispatchListDetail_VRD WHERE DLDC_RefID IN @DelIDs", new { DelIDs = request.DeletedInnerIDs }, tx);
                        await db.ExecuteAsync("DELETE FROM DispatchListDetail_Inners WHERE EntryID IN @DelIDs", new { DelIDs = request.DeletedInnerIDs }, tx);
                        await db.ExecuteAsync("DELETE FROM DispatchListDetails_Adv WHERE RefID = @RefID AND EntryID NOT IN (SELECT RefID FROM DispatchListDetail_Inners)", new { RefID = lEntryID }, tx);

                        // Recalculate DispatchListDetails_Adv.Qty from remaining inner rows so stored totals stay in sync
                        await db.ExecuteAsync(@"
                            UPDATE Adv
                            SET Adv.Qty = ISNULL(I.TotalQty, 0)
                            FROM DispatchListDetails_Adv Adv
                            LEFT JOIN (
                                SELECT RefID, SUM(Qty) AS TotalQty
                                FROM DispatchListDetail_Inners
                                GROUP BY RefID
                            ) I ON I.RefID = Adv.EntryID
                            WHERE Adv.RefID = @RefID",
                            new { RefID = lEntryID }, tx);
                    }
                }

                // 2. Separate existing lines from newly added lines
                var existingLines = request.Items.Where(x => x.InnerEntryID > 0).ToList();
                var newLines = request.Items.Where(x => x.InnerEntryID == 0).ToList();

                // Update CartonNo on existing lines
                foreach (var ex in existingLines)
                {
                    await db.ExecuteAsync(@"
                        UPDATE DispatchListDetail_Inners
                        SET CartonNo = @CartonNo
                        WHERE EntryID = @InnerEntryID",
                        new { CartonNo = ex.CartonNo, InnerEntryID = ex.InnerEntryID }, tx);
                }

                // Insert New Lines
                if (newLines.Any())
                {
                    var groups = newLines.GroupBy(x => new { x.ItemCode, x.ProcessID }).ToList();
                    var groupDetailMap = new Dictionary<string, long>();

                    foreach (var grp in groups)
                    {
                        decimal grpQty = grp.Sum(x => x.Qty);

                        long lDLD_EntryID = await db.ExecuteScalarAsync<long>(@"
                            INSERT INTO DispatchListDetails_Adv (RefID, ItemCode, Qty, ProcessID)
                            VALUES (@RefID, @ItemCode, @Qty, @ProcessID);
                            SELECT CAST(SCOPE_IDENTITY() AS BIGINT);",
                            new
                            {
                                RefID = lEntryID,
                                ItemCode = grp.Key.ItemCode,
                                Qty = (int)grpQty,
                                ProcessID = grp.Key.ProcessID
                            }, tx);
                        groupDetailMap[$"{grp.Key.ItemCode}_{grp.Key.ProcessID}"] = lDLD_EntryID;

                        await db.ExecuteAsync(@"
                            UPDATE Items
                            SET InHand = ISNULL(InHand, 0) + @Qty
                            WHERE ItemID = @ItemID",
                            new { Qty = grpQty, ItemID = grp.Key.ItemCode }, tx);
                    }

                    int maxInnerNo = await db.ExecuteScalarAsync<int?>(@"
                        SELECT MAX(InnerNo)
                        FROM DispatchListDetail_Inners
                        WHERE RefID IN (SELECT EntryID FROM DispatchListDetails_Adv WHERE RefID = @RefID)",
                        new { RefID = lEntryID }, tx) ?? 0;

                    int innerIdx = maxInnerNo + 1;
                    foreach (var item in newLines)
                    {
                        string groupKey = $"{item.ItemCode}_{item.ProcessID}";
                        long dldRefId = groupDetailMap.TryGetValue(groupKey, out var val) ? val : lEntryID;

                        long lDLDC_EntryID = await db.ExecuteScalarAsync<long>(@"
                            INSERT INTO DispatchListDetail_Inners (RefID, InnerNo, Qty, CartonNo)
                            VALUES (@RefID, @InnerNo, @Qty, @CartonNo);
                            SELECT CAST(SCOPE_IDENTITY() AS BIGINT);",
                            new
                            {
                                RefID = dldRefId,
                                InnerNo = innerIdx++,
                                Qty = (int)item.Qty,
                                CartonNo = item.CartonNo
                            }, tx);

                        await db.ExecuteAsync(@"
                            INSERT INTO DispatchListDetail_VRD (DLD_RefID, DLDC_RefID, VRD_RefID, Qty, EntryDT, AddedBy)
                            VALUES (@DLD_RefID, @DLDC_RefID, @VRD_RefID, @Qty, GETDATE(), @AddedBy)",
                            new
                            {
                                DLD_RefID = dldRefId,
                                DLDC_RefID = lDLDC_EntryID,
                                VRD_RefID = item.VRD_EntryID,
                                Qty = (int)item.Qty,
                                AddedBy = request.UserName
                            }, tx);

                        if (item.VRD_EntryID > 0)
                        {
                            int vrdUpdated = await db.ExecuteAsync(@"
                                UPDATE VendRcvdDetail
                                SET IssQty = ISNULL(IssQty, 0) + @Qty
                                WHERE EntryID = @VRD_EntryID
                                  AND ISNULL(IssQty, 0) + @Qty <= ISNULL(RcvdQty, 0)",
                                new { Qty = item.Qty, VRD_EntryID = item.VRD_EntryID }, tx);

                            if (vrdUpdated == 0)
                            {
                                var lotInfo = await db.QueryFirstOrDefaultAsync<(string? LotNo, decimal RcvdQty, decimal IssQty)>(@"
                                    SELECT LotNo, ISNULL(RcvdQty, 0) AS RcvdQty, ISNULL(IssQty, 0) AS IssQty
                                    FROM VendRcvdDetail
                                    WHERE EntryID = @VRD_EntryID",
                                    new { VRD_EntryID = item.VRD_EntryID }, tx);

                                decimal avail = Math.Max(0, lotInfo.RcvdQty - lotInfo.IssQty);
                                throw new InvalidOperationException(
                                    $"Cannot dispatch {item.Qty:N0} from Lot '{lotInfo.LotNo ?? item.LotNo}' (VRD #{item.VRD_EntryID}): " +
                                    $"only {avail:N0} available (Received: {lotInfo.RcvdQty:N0}, Already Issued: {lotInfo.IssQty:N0}).");
                            }
                        }
                    }

                    // Collect distinct lots being added to dispatch to auto-close their tasks
                    var lotNumbers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var item in newLines)
                    {
                        if (!string.IsNullOrWhiteSpace(item.LotNo))
                        {
                            var parts = item.LotNo.Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                            foreach (var p in parts)
                            {
                                if (!string.IsNullOrWhiteSpace(p)) lotNumbers.Add(p.Trim());
                            }
                        }
                    }

                    var vrdIds = newLines.Select(x => x.VRD_EntryID).Where(id => id > 0).Distinct().ToList();
                    if (vrdIds.Any())
                    {
                        var dbLots = await db.QueryAsync<string>(
                            "SELECT DISTINCT LotNo FROM VendRcvdDetail WHERE EntryID IN @VrdIds AND ISNULL(LotNo, '') <> ''",
                            new { VrdIds = vrdIds }, tx);
                        foreach (var l in dbLots)
                        {
                            if (!string.IsNullOrWhiteSpace(l)) lotNumbers.Add(l.Trim());
                        }
                    }

                    if (lotNumbers.Any())
                    {
                        const string closeTaskSql = @"
                            UPDATE TaskItems
                            SET Status = 2,
                                CompletedAt = GETUTCDATE(),
                                CompletedBy = @CompletedBy,
                                UpdatedAt = GETUTCDATE()
                            WHERE Status <> 2
                              AND (
                                  (SourceEntityType = 'LotDispatch' AND SourceEntityRefId = @LotNo + ':Dispatch')
                                  OR (SourceEntityType = 'Lot' AND SourceEntityRefId = @LotNo AND Title LIKE '%Dispatch%')
                                  OR (SourceEntityRefId = @LotNo + ':Dispatch')
                              );";

                        const string markNotifSql = @"
                            UPDATE AppNotifications
                            SET IsRead = 1
                            WHERE IsRead = 0
                              AND (ActionUrl LIKE '%' + @LotNo + '%' OR Title LIKE '%' + @LotNo + '%' OR Message LIKE '%' + @LotNo + '%');";

                        foreach (var lotNo in lotNumbers)
                        {
                            await db.ExecuteAsync(closeTaskSql, new
                            {
                                CompletedBy = request.UserName,
                                LotNo = lotNo
                            }, tx);

                            await db.ExecuteAsync(markNotifSql, new
                            {
                                LotNo = lotNo
                            }, tx);
                        }
                    }
                }

                tx.Commit();

                return new SaveDispatchListResult
                {
                    Success = true,
                    DispatchListEntryID = lEntryID,
                    DispatchListNo = request.DispatchListNo,
                    Message = request.EntryID > 0
                        ? $"Dispatch List '{request.DispatchListNo}' updated successfully."
                        : $"Dispatch List '{request.DispatchListNo}' created successfully."
                };
            }
            catch (Exception ex)
            {
                tx.Rollback();
                return new SaveDispatchListResult
                {
                    Success = false,
                    Message = ex.Message
                };
            }
        }
    }

    public class DelDetailRecord
    {
        public long VRD_RefID { get; set; }
        public int Qty { get; set; }
    }
}
