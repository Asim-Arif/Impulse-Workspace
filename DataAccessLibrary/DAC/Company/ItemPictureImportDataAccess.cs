using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;

namespace DataAccessLibrary.DAC.Company
{
    public class ItemPictureImportDataAccess : IItemPictureImportDataAccess
    {
        private readonly string _connectionString;

        public ItemPictureImportDataAccess(IConfiguration configuration)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                ?? configuration.GetConnectionString("ImpulseConnection")
                ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
        }

        public async Task<Dictionary<string, bool>> GetExistingItemPictureStatusAsync(IEnumerable<string> itemIds)
        {
            var result = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            if (itemIds == null) return result;

            var distinctIds = itemIds
                .Where(id => !string.IsNullOrWhiteSpace(id))
                .Select(id => id.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (distinctIds.Count == 0) return result;

            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                SELECT ItemID,
                       CASE WHEN DATALENGTH(ItemPic) > 0 THEN CAST(1 AS BIT) ELSE CAST(0 AS BIT) END AS HasExistingPicture
                FROM dbo.Items
                WHERE ItemID IN @Ids";

            const int chunkSize = 500;
            for (int i = 0; i < distinctIds.Count; i += chunkSize)
            {
                var chunk = distinctIds.Skip(i).Take(chunkSize).ToList();
                var rows = await db.QueryAsync<ItemPictureExistingStatus>(sql, new { Ids = chunk });
                foreach (var row in rows)
                {
                    if (!string.IsNullOrWhiteSpace(row.ItemID))
                    {
                        result[row.ItemID.Trim()] = row.HasExistingPicture;
                    }
                }
            }

            return result;
        }

        public async Task<bool> UpdateItemPictureAsync(string itemId, byte[] imageBytes)
        {
            if (string.IsNullOrWhiteSpace(itemId) || imageBytes == null || imageBytes.Length == 0)
            {
                return false;
            }

            using IDbConnection db = new SqlConnection(_connectionString);
            var parameters = new DynamicParameters();
            parameters.Add("@ItemID", itemId.Trim(), DbType.String, size: 50);
            parameters.Add("@ItemPic", imageBytes, DbType.Binary, size: -1);

            const string sql = @"
                UPDATE dbo.Items
                SET ItemPic = @ItemPic
                WHERE ItemID = @ItemID";

            int rowsAffected = await db.ExecuteAsync(sql, parameters);
            return rowsAffected > 0;
        }

        public async Task LogImportStatusAsync(string fileName, byte status, string sourcePath)
        {
            string safeItemId = (fileName ?? string.Empty).Trim();
            if (safeItemId.Length > 255) safeItemId = safeItemId.Substring(0, 255);

            string safePath = (sourcePath ?? string.Empty).Trim();
            if (safePath.Length > 1000) safePath = safePath.Substring(0, 1000);

            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                IF OBJECT_ID('dbo.PicturesImportStatus', 'U') IS NOT NULL
                BEGIN
                    INSERT INTO dbo.PicturesImportStatus (ItemID, Status, DTEntry, Path)
                    VALUES (@ItemID, @Status, GETDATE(), @Path);
                END";

            await db.ExecuteAsync(sql, new
            {
                ItemID = safeItemId,
                Status = status,
                Path = safePath
            });
        }

        public async Task<List<PictureImportHistoryRow>> GetRecentImportHistoryAsync(int top = 100)
        {
            int safeTop = top <= 0 ? 100 : Math.Min(top, 500);
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                IF OBJECT_ID('dbo.PicturesImportStatus', 'U') IS NOT NULL
                BEGIN
                    SELECT TOP (@Top)
                           EntryID,
                           ISNULL(ItemID, '') AS ItemID,
                           ISNULL(Status, 0) AS Status,
                           DTEntry,
                           ISNULL(Path, '') AS Path
                    FROM dbo.PicturesImportStatus
                    ORDER BY EntryID DESC;
                END
                ELSE
                BEGIN
                    SELECT CAST(0 AS INT) AS EntryID,
                           CAST('' AS VARCHAR(255)) AS ItemID,
                           CAST(0 AS TINYINT) AS Status,
                           CAST(NULL AS DATETIME) AS DTEntry,
                           CAST('' AS VARCHAR(1000)) AS Path
                    WHERE 1 = 0;
                END";

            return (await db.QueryAsync<PictureImportHistoryRow>(sql, new { Top = safeTop })).ToList();
        }
    }
}
