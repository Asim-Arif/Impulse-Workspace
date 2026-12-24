using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.FixedAssets;
using DataAccessLibrary.Models.ViewModels.FixedAssets;
using Microsoft.Extensions.Configuration;

namespace DataAccessLibrary.DAC.FixedAssets
{
    public class FixedAssetMaintenanceDataAccess : IFixedAssetMaintenanceDataAccess
    {
        private readonly string _connectionString;

        public FixedAssetMaintenanceDataAccess(IConfiguration configuration)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        public async Task<List<FixedAssetMaintenanceAssetItem>> GetAssetsLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT AssetID, ISNULL(Description, '') AS Description
                FROM dbo.FixedAssets
                ORDER BY AssetID";
            return (await db.QueryAsync<FixedAssetMaintenanceAssetItem>(sql)).ToList();
        }

        public async Task<List<FixedAssetEmployeeLookupItem>> GetEmployeesLookupAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT EmpID, ISNULL(Name, '') AS Name, FName, Designation, DeptName
                FROM dbo.VEmp
                WHERE EmpID IS NOT NULL
                  AND LTRIM(RTRIM(EmpID)) <> ''
                  AND Active = 1
                ORDER BY EmpID";
            return (await db.QueryAsync<FixedAssetEmployeeLookupItem>(sql)).ToList();
        }

        public async Task<List<FixedAssetFuelSlipListItem>> GetFuelSlipsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null)
        {
            using var db = CreateConnection();
            var parameters = new DynamicParameters();
            parameters.Add("@DtFrom", dtFrom.Date);
            parameters.Add("@DtToExclusive", dtTo.Date.AddDays(1));

            string sql = @"
                SELECT
                    EntryID,
                    ISNULL(AssetID, '') AS AssetID,
                    ISNULL(Description, '') AS Description,
                    DT,
                    ISNULL(MeterReading, 0) AS MeterReading,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Fuel, '') AS Fuel,
                    ISNULL(EmpID, '') AS EmpID,
                    ISNULL(name, '') AS Name,
                    ISNULL(Remarks, '') AS Remarks,
                    ISNULL(UserName, '') AS UserName,
                    ISNULL(MachineName, '') AS MachineName,
                    DTEntry
                FROM dbo.VFixedAssets_FuelSlips
                WHERE DT >= @DtFrom AND DT < @DtToExclusive";

            if (!string.IsNullOrWhiteSpace(assetId) && assetId != "0")
            {
                sql += " AND AssetID = @AssetID";
                parameters.Add("@AssetID", assetId.Trim());
            }

            sql += " ORDER BY DT DESC, EntryID DESC";

            return (await db.QueryAsync<FixedAssetFuelSlipListItem>(sql, parameters)).ToList();
        }

        public async Task<List<FixedAssetFuelSlipListItem>> GetRecentFuelSlipsForAssetAsync(string assetId, int top = 10)
        {
            if (string.IsNullOrWhiteSpace(assetId) || assetId == "0")
                return new List<FixedAssetFuelSlipListItem>();

            using var db = CreateConnection();
            const string sql = @"
                SELECT TOP (@TopCount)
                    EntryID,
                    ISNULL(AssetID, '') AS AssetID,
                    DT,
                    ISNULL(MeterReading, 0) AS MeterReading,
                    ISNULL(Qty, 0) AS Qty,
                    ISNULL(Fuel, '') AS Fuel,
                    ISNULL(EmpID, '') AS EmpID,
                    ISNULL(Remarks, '') AS Remarks
                FROM dbo.FixedAssets_FuelSlips
                WHERE AssetID = @AssetID
                ORDER BY EntryID DESC";

            return (await db.QueryAsync<FixedAssetFuelSlipListItem>(sql, new { TopCount = top, AssetID = assetId.Trim() })).ToList();
        }

        public async Task<int> InsertFuelSlipAsync(FixedAssetFuelSlipDto dto)
        {
            using var db = CreateConnection();
            db.Open();
            using var tx = db.BeginTransaction();
            try
            {
                string assetId = dto.AssetID.Trim();
                string empId = dto.EmpID.Trim();
                string fuel = dto.Fuel.Trim();
                string remarks = dto.Remarks?.Trim() ?? string.Empty;

                // Serialize concurrent double-click submissions for the same asset
                await db.ExecuteAsync(
                    "EXEC sp_getapplock @Resource = @Res, @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 5000;",
                    new { Res = $"FuelSlip_Insert_{assetId}" }, tx);

                // Idempotency guard: if an identical slip was just inserted within 15 seconds, return it instead of duplicating
                const string dupSql = @"
                    SELECT TOP 1 EntryID
                    FROM dbo.FixedAssets_FuelSlips
                    WHERE AssetID = @AssetID
                      AND DT = @DT
                      AND ISNULL(MeterReading, 0) = @MeterReading
                      AND ISNULL(Qty, 0) = @Qty
                      AND EmpID = @EmpID
                      AND ISNULL(Fuel, '') = @Fuel
                      AND ISNULL(UserName, '') = ISNULL(@UserName, '')
                      AND DTEntry >= DATEADD(SECOND, -15, GETDATE())
                    ORDER BY EntryID DESC;";

                var existingId = await db.QueryFirstOrDefaultAsync<int?>(dupSql, new
                {
                    AssetID = assetId,
                    DT = dto.DT.Date,
                    dto.MeterReading,
                    dto.Qty,
                    EmpID = empId,
                    Fuel = fuel,
                    dto.UserName
                }, tx);

                if (existingId.HasValue && existingId.Value > 0)
                {
                    tx.Commit();
                    return existingId.Value;
                }

                const string sql = @"
                    INSERT INTO dbo.FixedAssets_FuelSlips
                        (AssetID, DT, MeterReading, Qty, EmpID, UserName, MachineName, DTEntry, Fuel, Remarks)
                    VALUES
                        (@AssetID, @DT, @MeterReading, @Qty, @EmpID, @UserName, @MachineName, GETDATE(), @Fuel, @Remarks);
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int newId = await db.ExecuteScalarAsync<int>(sql, new
                {
                    AssetID = assetId,
                    DT = dto.DT.Date,
                    dto.MeterReading,
                    dto.Qty,
                    EmpID = empId,
                    dto.UserName,
                    dto.MachineName,
                    Fuel = fuel,
                    Remarks = remarks
                }, tx);

                tx.Commit();
                return newId;
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        public async Task<List<FixedAssetRepairLogListItem>> GetRepairLogsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null)
        {
            using var db = CreateConnection();
            var parameters = new DynamicParameters();
            parameters.Add("@DtFrom", dtFrom.Date);
            parameters.Add("@DtToExclusive", dtTo.Date.AddDays(1));

            string sql = @"
                SELECT
                    v.EntryID,
                    ISNULL(v.AssetID, '') AS AssetID,
                    ISNULL(v.Description, '') AS Description,
                    v.DT,
                    ISNULL(r.Remarks, ISNULL(v.Remarks, '')) AS Remarks,
                    ISNULL(v.MeterReading, 0) AS MeterReading,
                    v.ScheduleDT,
                    ISNULL(r.CostOfRepair, 0) AS CostOfRepair,
                    ISNULL(r.BillReference, '') AS BillReference,
                    ISNULL(v.UserName, '') AS UserName,
                    ISNULL(v.MachineName, '') AS MachineName,
                    v.DTEntry
                FROM dbo.VFixedAssets_RepairLog v
                LEFT JOIN dbo.FixedAssets_RepairLog r ON r.EntryID = v.EntryID
                WHERE v.DT >= @DtFrom AND v.DT < @DtToExclusive";

            if (!string.IsNullOrWhiteSpace(assetId) && assetId != "0")
            {
                sql += " AND v.AssetID = @AssetID";
                parameters.Add("@AssetID", assetId.Trim());
            }

            sql += " ORDER BY v.DT DESC, v.EntryID DESC";

            return (await db.QueryAsync<FixedAssetRepairLogListItem>(sql, parameters)).ToList();
        }

        public async Task<int> InsertRepairLogAsync(FixedAssetRepairLogDto dto)
        {
            using var db = CreateConnection();
            const string sql = @"
                INSERT INTO dbo.FixedAssets_RepairLog
                    (AssetID, DT, Remarks, MeterReading, ScheduleDT, CostOfRepair, BillReference, UserName, MachineName, DTEntry)
                VALUES
                    (@AssetID, @DT, @Remarks, @MeterReading, @ScheduleDT, @CostOfRepair, @BillReference, @UserName, @MachineName, GETDATE());
                SELECT CAST(SCOPE_IDENTITY() AS INT);";

            return await db.ExecuteScalarAsync<int>(sql, new
            {
                AssetID = dto.AssetID.Trim(),
                DT = dto.DT.Date,
                Remarks = dto.Remarks?.Trim() ?? string.Empty,
                dto.MeterReading,
                ScheduleDT = dto.ScheduleDT.Date,
                dto.CostOfRepair,
                BillReference = dto.BillReference?.Trim() ?? string.Empty,
                dto.UserName,
                dto.MachineName
            });
        }
    }
}
