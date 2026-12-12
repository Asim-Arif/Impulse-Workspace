using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Company
{
    public class StoresService : IStoresService
    {
        private readonly IStoresDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public StoresService(IStoresDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<StoreNodeModel>> GetFullTreeAsync()
        {
            return _dataAccess.GetFullTreeAsync();
        }

        public async Task<bool> InsertStoreAsync(string storeName)
        {
            bool ok = await _dataAccess.InsertStoreAsync(storeName);
            if (ok) await _auditLog.LogCreateAsync("Company", "Store", storeName, new { StoreName = storeName }, $"Created Store '{storeName}'");
            return ok;
        }

        public async Task<bool> UpdateStoreAsync(int storeId, string storeName)
        {
            bool ok = await _dataAccess.UpdateStoreAsync(storeId, storeName);
            if (ok) await _auditLog.LogUpdateAsync("Company", "Store", storeId.ToString(), null, new { StoreID = storeId, StoreName = storeName }, $"Updated Store #{storeId} to '{storeName}'");
            return ok;
        }

        public async Task<bool> DeleteStoreAsync(int storeId)
        {
            bool ok = await _dataAccess.DeleteStoreAsync(storeId);
            if (ok) await _auditLog.LogDeleteAsync("Company", "Store", storeId.ToString(), new { StoreID = storeId }, $"Deleted Store #{storeId}");
            return ok;
        }

        public async Task<bool> InsertRackAsync(int storeId, string rackNo)
        {
            bool ok = await _dataAccess.InsertRackAsync(storeId, rackNo);
            if (ok) await _auditLog.LogCreateAsync("Company", "StoreRack", $"{storeId}:{rackNo}", new { StoreID = storeId, RackNo = rackNo }, $"Created Rack '{rackNo}' in Store #{storeId}");
            return ok;
        }

        public async Task<bool> UpdateRackAsync(int rackId, string rackNo)
        {
            bool ok = await _dataAccess.UpdateRackAsync(rackId, rackNo);
            if (ok) await _auditLog.LogUpdateAsync("Company", "StoreRack", rackId.ToString(), null, new { RackID = rackId, RackNo = rackNo }, $"Updated Rack #{rackId} to '{rackNo}'");
            return ok;
        }

        public async Task<bool> DeleteRackAsync(int rackId)
        {
            bool ok = await _dataAccess.DeleteRackAsync(rackId);
            if (ok) await _auditLog.LogDeleteAsync("Company", "StoreRack", rackId.ToString(), new { RackID = rackId }, $"Deleted Rack #{rackId}");
            return ok;
        }

        public async Task<bool> InsertBinAsync(int rackId, string shelfNo)
        {
            bool ok = await _dataAccess.InsertBinAsync(rackId, shelfNo);
            if (ok) await _auditLog.LogCreateAsync("Company", "StoreBin", $"{rackId}:{shelfNo}", new { RackID = rackId, ShelfNo = shelfNo }, $"Created Bin '{shelfNo}' in Rack #{rackId}");
            return ok;
        }

        public async Task<bool> UpdateBinAsync(int binId, string shelfNo)
        {
            bool ok = await _dataAccess.UpdateBinAsync(binId, shelfNo);
            if (ok) await _auditLog.LogUpdateAsync("Company", "StoreBin", binId.ToString(), null, new { BinID = binId, ShelfNo = shelfNo }, $"Updated Bin #{binId} to '{shelfNo}'");
            return ok;
        }

        public async Task<bool> DeleteBinAsync(int binId)
        {
            bool ok = await _dataAccess.DeleteBinAsync(binId);
            if (ok) await _auditLog.LogDeleteAsync("Company", "StoreBin", binId.ToString(), new { BinID = binId }, $"Deleted Bin #{binId}");
            return ok;
        }
    }
}
