using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.Setup;

namespace Impulse.Services.Setup
{
    public interface IAuditLogService
    {
        Task LogCreateAsync(string module, string tableName, string recordKey, object? newValues, string? summary = null);
        Task LogUpdateAsync(string module, string tableName, string recordKey, object? oldValues, object? newValues, string? summary = null);
        Task LogDeleteAsync(string module, string tableName, string recordKey, object? oldValues, string? summary = null);
        Task LogActionAsync(string module, string tableName, string recordKey, string action, string? summary = null, object? oldValues = null, object? newValues = null);

        Task<AuditLogPageResult> SearchAsync(AuditLogFilterModel filter);
        Task<List<string>> GetDistinctUsersAsync();
        Task<List<string>> GetDistinctModulesAsync();
        Task<List<string>> GetDistinctTablesAsync();
    }
}
