using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Company;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class FinishStockIssuanceService : IFinishStockIssuanceService
    {
        private readonly IFinishStockIssuanceDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public FinishStockIssuanceService(IFinishStockIssuanceDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<string> GetNextIssuanceNoAsync(DateTime date) => _dataAccess.GetNextIssuanceNoAsync(date);

        public Task<List<CustomerLookupModel>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();

        public Task<List<ItemViewModel>> GetArticlesAsync(string custCode) => _dataAccess.GetArticlesAsync(custCode);

        public Task<List<SFTargetStoreModel>> GetAvailableStoresAsync(string itemId) => _dataAccess.GetAvailableStoresAsync(itemId);

        public Task<List<LocationLotStockModel>> GetAvailableLocationsAsync(string itemId, int storeRefId, string custCode) => _dataAccess.GetAvailableLocationsAsync(itemId, storeRefId, custCode);

        public async Task<bool> SaveIssuanceAsync(FinishStockIssuanceMasterModel master, List<FinishStockIssuanceItemModel> items)
        {
            bool ok = await _dataAccess.SaveIssuanceAsync(master, items);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Stock", "FinishStockIssuance", master.IssNo ?? "Issuance", master,
                    $"Posted Finish Stock Issuance '{master.IssNo}' ({items?.Count ?? 0} item(s))");
            }
            return ok;
        }
    }
}
