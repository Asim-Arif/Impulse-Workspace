using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Company;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class FinishStockReceivingService : IFinishStockReceivingService
    {
        private readonly IFinishStockReceivingDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public FinishStockReceivingService(IFinishStockReceivingDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<string> GetNextReceivingNoAsync(DateTime date) => _dataAccess.GetNextReceivingNoAsync(date);

        public Task<string> GetNextLotNoAsync() => _dataAccess.GetNextLotNoAsync();

        public Task<List<CustomerLookupModel>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();

        public Task<List<ItemViewModel>> GetArticlesAsync(string custCode) => _dataAccess.GetArticlesAsync(custCode);

        public Task<List<SFTargetStoreModel>> GetStoresAsync(string userName) => _dataAccess.GetStoresAsync(userName);

        public Task<List<SFTargetShelfModel>> GetShelvesAsync(int storeRefId) => _dataAccess.GetShelvesAsync(storeRefId);

        public Task<bool> IsLotNoExistsAsync(string lotNo) => _dataAccess.IsLotNoExistsAsync(lotNo);

        public Task<bool> IsBatchNoExistsAsync(string batchNo) => _dataAccess.IsBatchNoExistsAsync(batchNo);

        public async Task<bool> SaveReceivingAsync(FinishStockReceivingMasterModel master, List<FinishStockReceivingItemModel> items)
        {
            bool ok = await _dataAccess.SaveReceivingAsync(master, items);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Stock", "FinishStockReceiving", master.RcvNo ?? "Receiving", master,
                    $"Saved Finish Stock Receiving '{master.RcvNo}' ({items?.Count ?? 0} item(s))");
            }
            return ok;
        }
    }
}
