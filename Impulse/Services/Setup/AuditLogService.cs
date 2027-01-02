using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.Setup;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Setup
{
    public class AuditLogService : IAuditLogService
    {
        private readonly IAuditLogDataAccess _auditDataAccess;
        private readonly AuthenticationStateProvider _authStateProvider;
        private readonly IHttpContextAccessor _httpContextAccessor;
        private readonly IServiceProvider _serviceProvider;
        private readonly ILogger<AuditLogService> _logger;

        public AuditLogService(
            IAuditLogDataAccess auditDataAccess,
            AuthenticationStateProvider authStateProvider,
            IHttpContextAccessor httpContextAccessor,
            IServiceProvider serviceProvider,
            ILogger<AuditLogService> logger)
        {
            _auditDataAccess = auditDataAccess;
            _authStateProvider = authStateProvider;
            _httpContextAccessor = httpContextAccessor;
            _serviceProvider = serviceProvider;
            _logger = logger;
        }

        private string? ResolveCurrentScreenName(string? explicitScreenName)
        {
            if (!string.IsNullOrWhiteSpace(explicitScreenName))
                return explicitScreenName.Trim();

            string? rawPath = null;
            try
            {
                var nav = _serviceProvider.GetService<NavigationManager>();
                if (nav != null)
                {
                    rawPath = nav.ToBaseRelativePath(nav.Uri);
                }
            }
            catch { }

            if (string.IsNullOrWhiteSpace(rawPath))
            {
                try
                {
                    rawPath = _httpContextAccessor.HttpContext?.Request.Path.Value;
                }
                catch { }
            }

            return AuditScreenRegistry.Resolve(rawPath, explicitScreenName);
        }

        private async Task<(string UserName, string MachineName)> GetActorContextAsync()
        {
            string userName = "System";
            try
            {
                var authState = await _authStateProvider.GetAuthenticationStateAsync();
                if (authState.User?.Identity?.IsAuthenticated == true && !string.IsNullOrWhiteSpace(authState.User.Identity.Name))
                {
                    userName = authState.User.Identity.Name.Trim();
                }
            }
            catch
            {
                // Fallback to HttpContext user if outside Blazor circuit
                var httpUser = _httpContextAccessor.HttpContext?.User?.Identity?.Name;
                if (!string.IsNullOrWhiteSpace(httpUser)) userName = httpUser.Trim();
            }

            string machineName = Environment.MachineName;
            try
            {
                var http = _httpContextAccessor.HttpContext;
                if (http != null)
                {
                    var forwarded = http.Request.Headers["X-Forwarded-For"].ToString();
                    if (!string.IsNullOrWhiteSpace(forwarded))
                    {
                        machineName = forwarded.Split(',')[0].Trim();
                    }
                    else if (http.Connection.RemoteIpAddress != null)
                    {
                        var ip = http.Connection.RemoteIpAddress;
                        machineName = ip.IsIPv4MappedToIPv6 ? ip.MapToIPv4().ToString() : ip.ToString();
                    }
                }
            }
            catch { }

            return (userName, machineName);
        }

        private static string Trunc(string? value, int maxLen, string fallback = "")
        {
            if (string.IsNullOrWhiteSpace(value)) return fallback;
            var trimmed = value.Trim();
            return trimmed.Length <= maxLen ? trimmed : trimmed.Substring(0, maxLen);
        }

        private Task InsertSafeAsync(string userName, string machineName, string module, string? screenName, string tableName, string recordKey, string action, string? summary, string? oldJson, string? newJson)
        {
            return _auditDataAccess.InsertAsync(new AppAuditLogModel
            {
                ChangedAt = DateTime.Now,
                UserName = Trunc(userName, 100, "System"),
                MachineName = Trunc(machineName, 100),
                Module = Trunc(module, 50, "General"),
                ScreenName = string.IsNullOrWhiteSpace(screenName) ? null : Trunc(screenName, 150),
                TableName = Trunc(tableName, 128, "Unknown"),
                RecordKey = Trunc(recordKey, 150, "-"),
                Action = Trunc(action, 20, "Update"),
                Summary = string.IsNullOrWhiteSpace(summary) ? null : Trunc(summary, 500),
                OldValuesJson = oldJson,
                NewValuesJson = newJson
            });
        }

        public async Task LogCreateAsync(string module, string tableName, string recordKey, object? newValues, string? summary = null, string? screenName = null)
        {
            try
            {
                var (userName, machineName) = await GetActorContextAsync();
                string? resolvedScreen = ResolveCurrentScreenName(screenName);
                await InsertSafeAsync(
                    userName, machineName, module, resolvedScreen, tableName, recordKey, "Create",
                    summary ?? $"Created {tableName} [{recordKey}]",
                    null,
                    AuditDiffHelper.SerializeSnapshot(newValues));
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Audit LogCreateAsync failed for {Table}/{Key}", tableName, recordKey);
            }
        }

        public async Task LogUpdateAsync(string module, string tableName, string recordKey, object? oldValues, object? newValues, string? summary = null, string? screenName = null)
        {
            try
            {
                var (oldJson, newJson, changedCount) = AuditDiffHelper.ComputeDiff(oldValues, newValues);
                if (changedCount == 0 && oldValues != null && newValues != null)
                {
                    // Still log if explicit summary was provided (e.g., child grid lines changed)
                    if (string.IsNullOrWhiteSpace(summary)) return;
                }

                var (userName, machineName) = await GetActorContextAsync();
                string? resolvedScreen = ResolveCurrentScreenName(screenName);
                await InsertSafeAsync(
                    userName, machineName, module, resolvedScreen, tableName, recordKey, "Update",
                    summary ?? (changedCount > 0 ? $"Updated {tableName} [{recordKey}] ({changedCount} field(s) changed)" : $"Updated {tableName} [{recordKey}]"),
                    oldJson,
                    newJson);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Audit LogUpdateAsync failed for {Table}/{Key}", tableName, recordKey);
            }
        }

        public async Task LogDeleteAsync(string module, string tableName, string recordKey, object? oldValues, string? summary = null, string? screenName = null)
        {
            try
            {
                var (userName, machineName) = await GetActorContextAsync();
                string? resolvedScreen = ResolveCurrentScreenName(screenName);
                await InsertSafeAsync(
                    userName, machineName, module, resolvedScreen, tableName, recordKey, "Delete",
                    summary ?? $"Deleted {tableName} [{recordKey}]",
                    AuditDiffHelper.SerializeSnapshot(oldValues),
                    null);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Audit LogDeleteAsync failed for {Table}/{Key}", tableName, recordKey);
            }
        }

        public async Task LogActionAsync(string module, string tableName, string recordKey, string action, string? summary = null, object? oldValues = null, object? newValues = null, string? screenName = null)
        {
            try
            {
                var (userName, machineName) = await GetActorContextAsync();
                string? resolvedScreen = ResolveCurrentScreenName(screenName);
                string? oldJson = null;
                string? newJson = null;

                if (oldValues != null && newValues != null)
                {
                    var diff = AuditDiffHelper.ComputeDiff(oldValues, newValues);
                    oldJson = diff.OldJson;
                    newJson = diff.NewJson;
                }
                else if (oldValues != null)
                {
                    oldJson = AuditDiffHelper.SerializeSnapshot(oldValues);
                }
                else if (newValues != null)
                {
                    newJson = AuditDiffHelper.SerializeSnapshot(newValues);
                }

                await InsertSafeAsync(
                    userName, machineName, module, resolvedScreen, tableName, recordKey, action,
                    summary ?? $"{action} {tableName} [{recordKey}]",
                    oldJson,
                    newJson);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Audit LogActionAsync failed for {Table}/{Key}", tableName, recordKey);
            }
        }

        public Task<AuditLogPageResult> SearchAsync(AuditLogFilterModel filter) => _auditDataAccess.SearchAsync(filter);
        public Task<List<string>> GetDistinctUsersAsync() => _auditDataAccess.GetDistinctUsersAsync();
        public Task<List<string>> GetDistinctModulesAsync() => _auditDataAccess.GetDistinctModulesAsync();
        public Task<List<string>> GetDistinctScreensAsync() => _auditDataAccess.GetDistinctScreensAsync();
        public Task<List<string>> GetDistinctTablesAsync() => _auditDataAccess.GetDistinctTablesAsync();
    }
}
