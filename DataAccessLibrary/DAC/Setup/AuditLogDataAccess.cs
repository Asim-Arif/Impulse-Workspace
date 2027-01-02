using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.Setup;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace DataAccessLibrary.DAC.Setup
{
    public class AuditLogDataAccess : IAuditLogDataAccess
    {
        private readonly string _connectionString;
        private readonly ILogger<AuditLogDataAccess> _logger;

        public AuditLogDataAccess(IConfiguration configuration, ILogger<AuditLogDataAccess> logger)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
            _logger = logger;
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        private static volatile bool _screenNameColumnExists;

        private static async Task<bool> HasScreenNameColumnAsync(IDbConnection db)
        {
            if (_screenNameColumnExists) return true;
            try
            {
                int exists = await db.ExecuteScalarAsync<int>(
                    "SELECT CASE WHEN COL_LENGTH('dbo.AppAuditLog', 'ScreenName') IS NOT NULL THEN 1 ELSE 0 END");
                if (exists == 1)
                {
                    _screenNameColumnExists = true;
                    return true;
                }
            }
            catch { }
            return false;
        }

        public async Task InsertAsync(AppAuditLogModel entry)
        {
            try
            {
                using var db = CreateConnection();
                bool hasScreenName = await HasScreenNameColumnAsync(db);

                string sql = hasScreenName
                    ? @"INSERT INTO dbo.AppAuditLog
                            (ChangedAt, UserName, MachineName, Module, ScreenName, TableName, RecordKey, Action, Summary, OldValuesJson, NewValuesJson)
                        VALUES
                            (@ChangedAt, @UserName, @MachineName, @Module, @ScreenName, @TableName, @RecordKey, @Action, @Summary, @OldValuesJson, @NewValuesJson);"
                    : @"INSERT INTO dbo.AppAuditLog
                            (ChangedAt, UserName, MachineName, Module, TableName, RecordKey, Action, Summary, OldValuesJson, NewValuesJson)
                        VALUES
                            (@ChangedAt, @UserName, @MachineName, @Module, @TableName, @RecordKey, @Action, @Summary, @OldValuesJson, @NewValuesJson);";

                await db.ExecuteAsync(sql, new
                {
                    ChangedAt = entry.ChangedAt == default ? DateTime.Now : entry.ChangedAt,
                    UserName = Truncate(entry.UserName, 100),
                    MachineName = Truncate(entry.MachineName, 100),
                    Module = Truncate(entry.Module, 50),
                    ScreenName = string.IsNullOrWhiteSpace(entry.ScreenName) ? null : Truncate(entry.ScreenName, 150),
                    TableName = Truncate(entry.TableName, 128),
                    RecordKey = Truncate(entry.RecordKey, 150),
                    Action = Truncate(entry.Action, 20),
                    Summary = Truncate(entry.Summary, 500),
                    entry.OldValuesJson,
                    entry.NewValuesJson
                });
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "AuditLogDataAccess.InsertAsync failed for {Table}/{Key}", entry.TableName, entry.RecordKey);
            }
        }

        public async Task<AuditLogPageResult> SearchAsync(AuditLogFilterModel filter)
        {
            var result = new AuditLogPageResult();
            try
            {
                using var db = CreateConnection();
                bool hasScreenName = await HasScreenNameColumnAsync(db);
                var where = new StringBuilder("WHERE 1=1");
                var p = new DynamicParameters();

                if (filter.DateFrom.HasValue)
                {
                    where.Append(" AND ChangedAt >= @DateFrom");
                    p.Add("@DateFrom", filter.DateFrom.Value.Date);
                }

                if (filter.DateTo.HasValue)
                {
                    where.Append(" AND ChangedAt < @DateTo");
                    p.Add("@DateTo", filter.DateTo.Value.Date.AddDays(1));
                }

                if (!string.IsNullOrWhiteSpace(filter.UserName))
                {
                    where.Append(" AND UserName = @UserName");
                    p.Add("@UserName", filter.UserName.Trim());
                }

                if (!string.IsNullOrWhiteSpace(filter.Module))
                {
                    where.Append(" AND Module = @Module");
                    p.Add("@Module", filter.Module.Trim());
                }

                if (hasScreenName && !string.IsNullOrWhiteSpace(filter.ScreenName))
                {
                    where.Append(" AND ScreenName = @ScreenName");
                    p.Add("@ScreenName", filter.ScreenName.Trim());
                }

                if (!string.IsNullOrWhiteSpace(filter.Action))
                {
                    where.Append(" AND Action = @Action");
                    p.Add("@Action", filter.Action.Trim());
                }

                if (!string.IsNullOrWhiteSpace(filter.TableName))
                {
                    where.Append(" AND TableName = @TableName");
                    p.Add("@TableName", filter.TableName.Trim());
                }

                if (!string.IsNullOrWhiteSpace(filter.SearchText))
                {
                    where.Append(hasScreenName
                        ? " AND (RecordKey LIKE @Search OR ScreenName LIKE @Search OR Summary LIKE @Search OR TableName LIKE @Search OR UserName LIKE @Search OR OldValuesJson LIKE @Search OR NewValuesJson LIKE @Search)"
                        : " AND (RecordKey LIKE @Search OR Summary LIKE @Search OR TableName LIKE @Search OR UserName LIKE @Search OR OldValuesJson LIKE @Search OR NewValuesJson LIKE @Search)");
                    p.Add("@Search", $"%{filter.SearchText.Trim()}%");
                }

                int pageSize = filter.PageSize <= 0 ? 50 : Math.Min(filter.PageSize, 500);
                int pageNum = filter.PageNumber <= 0 ? 1 : filter.PageNumber;
                int offset = (pageNum - 1) * pageSize;

                p.Add("@Offset", offset);
                p.Add("@PageSize", pageSize);

                string screenCol = hasScreenName ? "ScreenName" : "CAST(NULL AS NVARCHAR(150)) AS ScreenName";
                string sql = $@"
                    SELECT COUNT(*) FROM dbo.AppAuditLog {where};

                    SELECT Id, ChangedAt, UserName, MachineName, Module, {screenCol}, TableName, RecordKey, Action, Summary, OldValuesJson, NewValuesJson
                    FROM dbo.AppAuditLog
                    {where}
                    ORDER BY ChangedAt DESC, Id DESC
                    OFFSET @Offset ROWS FETCH NEXT @PageSize ROWS ONLY;";

                using var multi = await db.QueryMultipleAsync(sql, p);
                result.TotalCount = await multi.ReadFirstAsync<int>();
                result.Items = (await multi.ReadAsync<AppAuditLogModel>()).ToList();
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "AuditLogDataAccess.SearchAsync failed");
                throw;
            }

            return result;
        }

        public async Task<List<string>> GetDistinctUsersAsync()
        {
            using var db = CreateConnection();
            var rows = await db.QueryAsync<string>("SELECT DISTINCT UserName FROM dbo.AppAuditLog WHERE ISNULL(UserName,'') <> '' ORDER BY UserName");
            return rows.ToList();
        }

        public async Task<List<string>> GetDistinctModulesAsync()
        {
            using var db = CreateConnection();
            var rows = await db.QueryAsync<string>("SELECT DISTINCT Module FROM dbo.AppAuditLog WHERE ISNULL(Module,'') <> '' ORDER BY Module");
            return rows.ToList();
        }

        public async Task<List<string>> GetDistinctScreensAsync()
        {
            using var db = CreateConnection();
            if (!await HasScreenNameColumnAsync(db)) return new List<string>();
            var rows = await db.QueryAsync<string>("SELECT DISTINCT ScreenName FROM dbo.AppAuditLog WHERE ISNULL(ScreenName,'') <> '' ORDER BY ScreenName");
            return rows.ToList();
        }

        public async Task<List<string>> GetDistinctTablesAsync()
        {
            using var db = CreateConnection();
            var rows = await db.QueryAsync<string>("SELECT DISTINCT TableName FROM dbo.AppAuditLog WHERE ISNULL(TableName,'') <> '' ORDER BY TableName");
            return rows.ToList();
        }

        private static string Truncate(string? value, int maxLen)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            var trimmed = value.Trim();
            return trimmed.Length <= maxLen ? trimmed : trimmed.Substring(0, maxLen);
        }
    }
}
