using System;
using System.Threading.Tasks;
using Dapper;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Security
{
    public interface ISystemLockdownService
    {
        bool IsLocked { get; }
        DateTime? LockedAt { get; }
        event Action? OnLockdownChanged;
        bool IsExemptUser(string? userName);
        Task<bool> SetLockedAsync(bool locked, string? actorUserName);
    }

    public class SystemLockdownService : ISystemLockdownService
    {
        public const string ExemptUserName = "Administrator";
        private const string GeneralDataKey = "SystemKillSwitch";

        private readonly string _connectionString;
        private readonly ILogger<SystemLockdownService> _logger;
        private readonly object _sync = new();

        private bool _isLocked;
        private DateTime? _lockedAt;

        public bool IsLocked
        {
            get { lock (_sync) { return _isLocked; } }
        }

        public DateTime? LockedAt
        {
            get { lock (_sync) { return _lockedAt; } }
        }

        public event Action? OnLockdownChanged;

        public SystemLockdownService(IConfiguration configuration, ILogger<SystemLockdownService> logger)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection") ?? string.Empty;
            _logger = logger;
            LoadInitialState();
        }

        public bool IsExemptUser(string? userName)
            => !string.IsNullOrWhiteSpace(userName)
               && string.Equals(userName.Trim(), ExemptUserName, StringComparison.OrdinalIgnoreCase);

        private void LoadInitialState()
        {
            if (string.IsNullOrWhiteSpace(_connectionString)) return;

            try
            {
                using var db = new SqlConnection(_connectionString);
                var val = db.QueryFirstOrDefault<string>(
                    "SELECT TOP 1 DataValue FROM dbo.GeneralData WHERE DataName = @Key",
                    new { Key = GeneralDataKey });

                bool locked = string.Equals(val?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                           || string.Equals(val?.Trim(), "1", StringComparison.Ordinal);

                lock (_sync)
                {
                    _isLocked = locked;
                    _lockedAt = locked ? DateTime.Now : null;
                }
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Could not load initial SystemKillSwitch state from GeneralData.");
            }
        }

        public async Task<bool> SetLockedAsync(bool locked, string? actorUserName)
        {
            if (!IsExemptUser(actorUserName))
            {
                _logger.LogWarning("Unauthorized attempt to toggle SystemKillSwitch by user '{UserName}'.", actorUserName);
                return false;
            }

            try
            {
                if (!string.IsNullOrWhiteSpace(_connectionString))
                {
                    using var db = new SqlConnection(_connectionString);
                    const string sql = @"
                        IF EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = @Key)
                            UPDATE dbo.GeneralData SET DataValue = @Val WHERE DataName = @Key;
                        ELSE
                            INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES (@Key, @Val);";

                    await db.ExecuteAsync(sql, new
                    {
                        Key = GeneralDataKey,
                        Val = locked ? "True" : "False"
                    });
                }

                lock (_sync)
                {
                    _isLocked = locked;
                    _lockedAt = locked ? DateTime.Now : null;
                }

                _logger.LogWarning("SystemKillSwitch set to {State} by {User}.", locked ? "LOCKED" : "UNLOCKED", actorUserName);
                OnLockdownChanged?.Invoke();
                return true;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failed to update SystemKillSwitch state.");
                return false;
            }
        }
    }
}
