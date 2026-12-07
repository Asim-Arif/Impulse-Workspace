using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Security
{
    public class UserLoginHistoryRecord
    {
        public long EntryID { get; set; }
        public string SessionToken { get; set; } = string.Empty;
        public int? UserID { get; set; }
        public string UserName { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
        public string? FailureReason { get; set; }
        public string? IpAddress { get; set; }
        public string? Browser { get; set; }
        public string? UserAgent { get; set; }
        public DateTime LoginTime { get; set; }
        public DateTime? LogoutTime { get; set; }
        public string? LogoutReason { get; set; }
    }

    public interface IUserLoginHistoryService
    {
        Task<string> LogLoginAttemptAsync(
            int? userId,
            string userName,
            string status,
            string? failureReason,
            string? ipAddress,
            string? userAgent);

        Task LogLogoutAsync(string? sessionToken, string? userName, string logoutReason = "Manual");

        Task<List<UserLoginHistoryRecord>> GetRecentHistoryAsync(
            DateTime? fromDate = null,
            DateTime? toDate = null,
            string? search = null,
            string? statusFilter = null,
            int maxRows = 250);
    }

    public class UserLoginHistoryService : IUserLoginHistoryService
    {
        private readonly string _connectionString;
        private readonly ILogger<UserLoginHistoryService> _logger;
        private static volatile bool _schemaEnsured = false;

        public UserLoginHistoryService(IConfiguration configuration, ILogger<UserLoginHistoryService> logger)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection") ?? string.Empty;
            _logger = logger;
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        private async Task EnsureSchemaAsync(IDbConnection db)
        {
            if (_schemaEnsured) return;
            try
            {
                const string sql = @"
                    IF OBJECT_ID('dbo.UserLoginHistory', 'U') IS NULL
                    BEGIN
                        CREATE TABLE dbo.UserLoginHistory (
                            EntryID       BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_UserLoginHistory PRIMARY KEY,
                            SessionToken  VARCHAR(64)          NOT NULL,
                            UserID        INT                  NULL,
                            UserName      NVARCHAR(100)        NOT NULL,
                            Status        VARCHAR(30)          NOT NULL,
                            FailureReason NVARCHAR(300)        NULL,
                            IpAddress     VARCHAR(64)          NULL,
                            Browser       NVARCHAR(120)        NULL,
                            UserAgent     NVARCHAR(500)        NULL,
                            LoginTime     DATETIME             NOT NULL CONSTRAINT DF_UserLoginHistory_LoginTime DEFAULT (GETDATE()),
                            LogoutTime    DATETIME             NULL,
                            LogoutReason  VARCHAR(50)          NULL
                        );
                        CREATE NONCLUSTERED INDEX IX_UserLoginHistory_LoginTime ON dbo.UserLoginHistory (LoginTime DESC);
                        CREATE NONCLUSTERED INDEX IX_UserLoginHistory_UserName_LoginTime ON dbo.UserLoginHistory (UserName, LoginTime DESC);
                        CREATE NONCLUSTERED INDEX IX_UserLoginHistory_SessionToken ON dbo.UserLoginHistory (SessionToken);
                    END";
                await db.ExecuteAsync(sql);
                _schemaEnsured = true;
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Could not auto-ensure dbo.UserLoginHistory table.");
            }
        }

        public async Task<string> LogLoginAttemptAsync(
            int? userId,
            string userName,
            string status,
            string? failureReason,
            string? ipAddress,
            string? userAgent)
        {
            var token = Guid.NewGuid().ToString("N");
            if (string.IsNullOrWhiteSpace(_connectionString)) return token;

            try
            {
                using var db = CreateConnection();
                await EnsureSchemaAsync(db);

                var safeUser = string.IsNullOrWhiteSpace(userName) ? "(empty)" : userName.Trim();
                if (safeUser.Length > 100) safeUser = safeUser.Substring(0, 100);

                var safeReason = string.IsNullOrWhiteSpace(failureReason) ? null : failureReason.Trim();
                if (safeReason != null && safeReason.Length > 300) safeReason = safeReason.Substring(0, 300);

                var safeUa = string.IsNullOrWhiteSpace(userAgent) ? null : userAgent.Trim();
                if (safeUa != null && safeUa.Length > 500) safeUa = safeUa.Substring(0, 500);

                var browser = ParseBrowser(userAgent);

                const string sql = @"
                    INSERT INTO dbo.UserLoginHistory (
                        SessionToken, UserID, UserName, Status, FailureReason,
                        IpAddress, Browser, UserAgent, LoginTime
                    )
                    VALUES (
                        @SessionToken, @UserID, @UserName, @Status, @FailureReason,
                        @IpAddress, @Browser, @UserAgent, GETDATE()
                    );";

                await db.ExecuteAsync(sql, new
                {
                    SessionToken = token,
                    UserID = userId,
                    UserName = safeUser,
                    Status = status,
                    FailureReason = safeReason,
                    IpAddress = NormalizeIp(ipAddress),
                    Browser = browser,
                    UserAgent = safeUa
                });
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Failed to record login attempt for user {UserName}", userName);
            }

            return token;
        }

        public async Task LogLogoutAsync(string? sessionToken, string? userName, string logoutReason = "Manual")
        {
            if (string.IsNullOrWhiteSpace(_connectionString)) return;
            if (string.IsNullOrWhiteSpace(sessionToken) && string.IsNullOrWhiteSpace(userName)) return;

            try
            {
                using var db = CreateConnection();
                await EnsureSchemaAsync(db);

                int updated = 0;
                if (!string.IsNullOrWhiteSpace(sessionToken))
                {
                    const string byTokenSql = @"
                        UPDATE dbo.UserLoginHistory
                        SET LogoutTime = GETDATE(),
                            LogoutReason = @LogoutReason
                        WHERE SessionToken = @SessionToken
                          AND Status = 'Success'
                          AND LogoutTime IS NULL;";

                    updated = await db.ExecuteAsync(byTokenSql, new
                    {
                        SessionToken = sessionToken.Trim(),
                        LogoutReason = logoutReason
                    });
                }

                if (updated == 0 && !string.IsNullOrWhiteSpace(userName))
                {
                    const string byUserSql = @"
                        ;WITH LatestOpen AS (
                            SELECT TOP 1 EntryID
                            FROM dbo.UserLoginHistory
                            WHERE UserName = @UserName
                              AND Status = 'Success'
                              AND LogoutTime IS NULL
                            ORDER BY LoginTime DESC, EntryID DESC
                        )
                        UPDATE h
                        SET h.LogoutTime = GETDATE(),
                            h.LogoutReason = @LogoutReason
                        FROM dbo.UserLoginHistory h
                        INNER JOIN LatestOpen l ON l.EntryID = h.EntryID;";

                    await db.ExecuteAsync(byUserSql, new
                    {
                        UserName = userName.Trim(),
                        LogoutReason = logoutReason
                    });
                }
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Failed to record logout for user {UserName}", userName);
            }
        }

        public async Task<List<UserLoginHistoryRecord>> GetRecentHistoryAsync(
            DateTime? fromDate = null,
            DateTime? toDate = null,
            string? search = null,
            string? statusFilter = null,
            int maxRows = 250)
        {
            if (string.IsNullOrWhiteSpace(_connectionString)) return new List<UserLoginHistoryRecord>();

            try
            {
                using var db = CreateConnection();
                await EnsureSchemaAsync(db);

                var p = new DynamicParameters();
                p.Add("@MaxRows", Math.Clamp(maxRows, 20, 1000));

                var where = new List<string> { "1 = 1" };

                if (fromDate.HasValue)
                {
                    where.Add("LoginTime >= @FromDate");
                    p.Add("@FromDate", fromDate.Value.Date);
                }
                if (toDate.HasValue)
                {
                    where.Add("LoginTime < @ToDateExclusive");
                    p.Add("@ToDateExclusive", toDate.Value.Date.AddDays(1));
                }
                if (!string.IsNullOrWhiteSpace(statusFilter) && !statusFilter.Equals("All", StringComparison.OrdinalIgnoreCase))
                {
                    if (statusFilter.Equals("Blocked", StringComparison.OrdinalIgnoreCase))
                    {
                        where.Add("Status LIKE 'Blocked%'");
                    }
                    else
                    {
                        where.Add("Status = @StatusFilter");
                        p.Add("@StatusFilter", statusFilter.Trim());
                    }
                }
                if (!string.IsNullOrWhiteSpace(search))
                {
                    where.Add("(UserName LIKE @Search OR IpAddress LIKE @Search OR Browser LIKE @Search OR FailureReason LIKE @Search)");
                    p.Add("@Search", $"%{search.Trim()}%");
                }

                string sql = $@"
                    SELECT TOP (@MaxRows)
                        EntryID, SessionToken, UserID, UserName, Status, FailureReason,
                        IpAddress, Browser, UserAgent, LoginTime, LogoutTime, LogoutReason
                    FROM dbo.UserLoginHistory
                    WHERE {string.Join(" AND ", where)}
                    ORDER BY LoginTime DESC, EntryID DESC;";

                var rows = await db.QueryAsync<UserLoginHistoryRecord>(sql, p);
                return rows.ToList();
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Failed to load UserLoginHistory.");
                return new List<UserLoginHistoryRecord>();
            }
        }

        private static string? NormalizeIp(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            var ip = raw.Trim();
            if (ip.StartsWith("::ffff:", StringComparison.OrdinalIgnoreCase)) ip = ip.Substring(7);
            if (ip == "::1") ip = "127.0.0.1";
            return ip.Length > 64 ? ip.Substring(0, 64) : ip;
        }

        private static string ParseBrowser(string? ua)
        {
            if (string.IsNullOrWhiteSpace(ua)) return "Unknown";

            string os = ua.Contains("Windows", StringComparison.OrdinalIgnoreCase) ? "Windows"
                      : ua.Contains("Android", StringComparison.OrdinalIgnoreCase) ? "Android"
                      : ua.Contains("iPhone", StringComparison.OrdinalIgnoreCase) || ua.Contains("iPad", StringComparison.OrdinalIgnoreCase) ? "iOS"
                      : ua.Contains("Mac OS", StringComparison.OrdinalIgnoreCase) ? "macOS"
                      : ua.Contains("Linux", StringComparison.OrdinalIgnoreCase) ? "Linux"
                      : "Other";

            string browser = ua.Contains("Edg/", StringComparison.OrdinalIgnoreCase) ? "Edge"
                           : ua.Contains("OPR/", StringComparison.OrdinalIgnoreCase) || ua.Contains("Opera", StringComparison.OrdinalIgnoreCase) ? "Opera"
                           : ua.Contains("Chrome/", StringComparison.OrdinalIgnoreCase) ? "Chrome"
                           : ua.Contains("Firefox/", StringComparison.OrdinalIgnoreCase) ? "Firefox"
                           : ua.Contains("Safari/", StringComparison.OrdinalIgnoreCase) ? "Safari"
                           : "Browser";

            return $"{browser} ({os})";
        }
    }
}
