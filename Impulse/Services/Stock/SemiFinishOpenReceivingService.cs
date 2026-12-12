using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Company;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class SemiFinishOpenReceivingService : ISemiFinishOpenReceivingService
    {
        private readonly ISemiFinishOpenReceivingDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public SemiFinishOpenReceivingService(ISemiFinishOpenReceivingDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<ItemViewModel>> GetArticlesAsync() => _dataAccess.GetArticlesAsync();

        public Task<List<ItemProcessViewModel>> GetProcessesByArticleAsync(string itemId) => _dataAccess.GetProcessesByArticleAsync(itemId);

        public Task<List<StoreLookupModel>> GetUserStoresAsync(string userName) => _dataAccess.GetUserStoresAsync(userName);

        public Task<List<StoreShelfLookupModel>> GetStoreShelvesAsync(int storeRefId) => _dataAccess.GetStoreShelvesAsync(storeRefId);

        public Task<List<SemiFinishOpeningModel>> GetOpeningsByArticleAsync(string itemId) => _dataAccess.GetOpeningsByArticleAsync(itemId);

        public Task<string> GetNextLotNoAsync() => _dataAccess.GetNextLotNoAsync();

        public Task<bool> CheckBatchNoExistsAsync(string batchNo) => _dataAccess.CheckBatchNoExistsAsync(batchNo);

        public async Task<int> AddOpeningAsync(CreateSemiFinishOpeningRequest request)
        {
            int id = await _dataAccess.AddOpeningAsync(request);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("Stock", "SemiFinishOpening", id.ToString(), request,
                    $"Added Semi-Finish Opening #{id} for Item '{request.ItemID}' (Qty: {request.Qty})");
            }
            return id;
        }

        public async Task UpdateRemarksAsync(int entryId, string remarks)
        {
            await _dataAccess.UpdateRemarksAsync(entryId, remarks);
            await _auditLog.LogUpdateAsync("Stock", "SemiFinishOpening", entryId.ToString(), null,
                new { EntryID = entryId, Remarks = remarks },
                $"Updated Semi-Finish Opening #{entryId} remarks");
        }

        public async Task<bool> DeleteOpeningAsync(int entryId)
        {
            bool ok = await _dataAccess.DeleteOpeningAsync(entryId);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Stock", "SemiFinishOpening", entryId.ToString(), new { EntryID = entryId },
                    $"Deleted Semi-Finish Opening #{entryId}");
            }
            return ok;
        }
    }
}
