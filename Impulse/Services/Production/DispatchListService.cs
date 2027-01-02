using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class DispatchListService : IDispatchListService
    {
        private readonly IDispatchListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public DispatchListService(IDispatchListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<LookupItemString>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();
        public Task<List<DispatchListSummaryItem>> GetDispatchListsAsync(DispatchListSearchFilter filter) => _dataAccess.GetDispatchListsAsync(filter);

        public async Task<FinalizeDispatchResult> FinalizeDispatchListAsync(long entryId, string userName, string machineName)
        {
            var res = await _dataAccess.FinalizeDispatchListAsync(entryId, userName, machineName);
            if (res.Success)
                await _auditLog.LogActionAsync("Production", "DispatchList", entryId.ToString(), "Finalize", $"Finalized dispatch list #{entryId}: {res.Message}");
            return res;
        }

        public async Task<DeleteDispatchResult> DeleteDispatchListAsync(long entryId, string dispatchListNo, string userName, string machineName)
        {
            var res = await _dataAccess.DeleteDispatchListAsync(entryId, dispatchListNo, userName, machineName);
            if (res.Success)
                await _auditLog.LogDeleteAsync("Production", "DispatchList", string.IsNullOrWhiteSpace(dispatchListNo) ? entryId.ToString() : dispatchListNo, new { EntryId = entryId, DispatchListNo = dispatchListNo }, $"Deleted dispatch list {dispatchListNo} (#{entryId})");
            return res;
        }
    }
}
