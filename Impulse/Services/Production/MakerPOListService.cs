using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;

namespace Impulse.Services.Production
{
    public class MakerPOListService : IMakerPOListService
    {
        private readonly IMakerPOListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public MakerPOListService(IMakerPOListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<(List<MakerPOListItem> Items, string ReportSql)> GetListAsync(MakerPOListFilter filter) => _dataAccess.GetListAsync(filter);
        public Task<List<LookupItemInt>> GetMakersAsync() => _dataAccess.GetMakersAsync();
        public Task<List<LookupItemString>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();
        public Task<List<LookupItemString>> GetItemCategoriesAsync() => _dataAccess.GetItemCategoriesAsync();
        public Task<List<LookupItemInt>> GetItemGroupsAsync() => _dataAccess.GetItemGroupsAsync();
        public Task<List<LookupItemString>> GetItemsAsync() => _dataAccess.GetItemsAsync();
        public Task<List<LookupItemInt>> GetProcessesAsync() => _dataAccess.GetProcessesAsync();
        public Task<List<LookupItemString>> GetEmployeesAsync() => _dataAccess.GetEmployeesAsync();
        public async Task<bool> AuthorizeIssuancesAsync(IEnumerable<long> entryIds, string userName, string machineName)
        {
            var ids = entryIds.ToList();
            var ok = await _dataAccess.AuthorizeIssuancesAsync(ids, userName, machineName);
            if (ok)
                await _auditLog.LogActionAsync("Production", "VendIssued", string.Join(",", ids.Take(10)), "Approve", $"Authorized {ids.Count} maker issuance(s)", null, new { EntryIds = ids });
            return ok;
        }

        public async Task<bool> CloseMakerPOAsync(long entryId, string? masterPoNo = null)
        {
            var ok = await _dataAccess.CloseMakerPOAsync(entryId, masterPoNo);
            if (ok)
                await _auditLog.LogActionAsync("Production", "VendIssued", entryId.ToString(), "Close", $"Closed Maker PO #{entryId}" + (string.IsNullOrWhiteSpace(masterPoNo) ? "" : $" (Master PO: {masterPoNo})"));
            return ok;
        }

        public Task<(bool ShortLoan, bool LongLoan)> CheckLoanExistsAsync(string masterPoNo) => _dataAccess.CheckLoanExistsAsync(masterPoNo);
        public Task<int> CheckReceivingExistsAsync(long entryId) => _dataAccess.CheckReceivingExistsAsync(entryId);

        public async Task<bool> DeleteIssuanceAsync(long entryId)
        {
            var ok = await _dataAccess.DeleteIssuanceAsync(entryId);
            if (ok)
                await _auditLog.LogDeleteAsync("Production", "VendIssued", entryId.ToString(), new { EntryId = entryId }, $"Deleted maker PO issuance #{entryId}");
            return ok;
        }

        public Task<bool> GetUserRightAsync(string rightName, string userName) => _dataAccess.GetUserRightAsync(rightName, userName);
        public Task<List<MakerPOReturnDateItemDto>> GetMakerPOReturnDatesAsync(long entryId) => _dataAccess.GetMakerPOReturnDatesAsync(entryId);

        public async Task<bool> UpdateMakerPOReturnDatesAsync(long entryId, List<MakerPOReturnDateItemDto> returnDates, string userName, string machineName)
        {
            var ok = await _dataAccess.UpdateMakerPOReturnDatesAsync(entryId, returnDates, userName, machineName);
            if (ok)
                await _auditLog.LogUpdateAsync("Production", "VendIssdDetail_ReturnDTs", entryId.ToString(), null, new { EntryId = entryId, Count = returnDates?.Count ?? 0 }, $"Updated return dates for Maker PO #{entryId}");
            return ok;
        }
    }
}
