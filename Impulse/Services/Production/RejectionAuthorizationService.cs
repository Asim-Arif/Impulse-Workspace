using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;

namespace Impulse.Services.Production
{
    public class RejectionAuthorizationService : IRejectionAuthorizationService
    {
        private readonly IRejectionAuthorizationDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public RejectionAuthorizationService(IRejectionAuthorizationDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<int> GetFactoryMakerIdAsync() => _dataAccess.GetFactoryMakerIdAsync();

        public Task<List<RejectionAuthMakerLookup>> GetMakersAsync(int factoryMakerId) => _dataAccess.GetMakersAsync(factoryMakerId);

        public Task<List<RejectionAuthEmployeeLookup>> GetEmployeesAsync() => _dataAccess.GetEmployeesAsync();

        public Task<List<RejectionAuthCategoryLookup>> GetCategoriesAsync() => _dataAccess.GetCategoriesAsync();

        public Task<List<RejectionAuthItemModel>> GetPendingRejectionsAsync(RejectionAuthFilterModel filter) => _dataAccess.GetPendingRejectionsAsync(filter);

        public Task<List<RejectionAuthItemModel>> GetHistoryAsync(RejectionAuthFilterModel filter) => _dataAccess.GetHistoryAsync(filter);

        public async Task<int> UpdateDeductFromBillingAsync(List<int> entryIds, bool deduct)
        {
            int count = await _dataAccess.UpdateDeductFromBillingAsync(entryIds, deduct);
            if (count > 0)
            {
                await _auditLog.LogActionAsync("Production", "RejectionAuthorization",
                    string.Join(",", entryIds),
                    deduct ? "Approve" : "Reject",
                    $"{(deduct ? "Approved deduction from billing" : "Cleared deduction from billing")} for {count} rejection entry(s)");
            }
            return count;
        }

        public async Task<bool> UpdateRateAsync(int entryId, int rate)
        {
            bool ok = await _dataAccess.UpdateRateAsync(entryId, rate);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Production", "RejectionAuthorization", entryId.ToString(), null,
                    new { EntryID = entryId, Rate = rate },
                    $"Updated Rejection Authorization rate for Entry #{entryId} to {rate}");
            }
            return ok;
        }
    }
}
