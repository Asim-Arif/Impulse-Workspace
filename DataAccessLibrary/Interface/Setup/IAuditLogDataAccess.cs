using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.Setup;

namespace DataAccessLibrary.Interface.Setup
{
    public interface IAuditLogDataAccess
    {
        Task InsertAsync(AppAuditLogModel entry);
        Task<AuditLogPageResult> SearchAsync(AuditLogFilterModel filter);
        Task<List<string>> GetDistinctUsersAsync();
        Task<List<string>> GetDistinctModulesAsync();
        Task<List<string>> GetDistinctScreensAsync();
        Task<List<string>> GetDistinctTablesAsync();
    }
}
