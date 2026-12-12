using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class MaterialPlacementService : IMaterialPlacementService
    {
        private readonly IMaterialPlacementDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public MaterialPlacementService(IMaterialPlacementDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<MaterialPlacementListViewModel>> GetPendingPlacementsAsync(string vendorId, string materialId, int catalogType = 0)
        {
            return _dataAccess.GetPendingPlacementsAsync(vendorId, materialId, catalogType);
        }

        public Task<List<StoreViewModel>> GetStoresForUserAsync(int userId)
        {
            return _dataAccess.GetStoresForUserAsync(userId);
        }

        public Task<List<RackViewModel>> GetRacksAsync(int storeId)
        {
            return _dataAccess.GetRacksAsync(storeId);
        }

        public Task<List<ShelfViewModel>> GetShelvesAsync(int rackId)
        {
            return _dataAccess.GetShelvesAsync(rackId);
        }

        public async Task SavePlacementAsync(PlacementSaveRequest request, string userName, string machineName)
        {
            await _dataAccess.SavePlacementAsync(request, userName, machineName);
            await _auditLog.LogCreateAsync("Stock", "MaterialPlacement", $"Shelf-{request.Shelf_RefID}", request,
                $"Placed material (Qty: {request.QtyPlaced:N2}, Batch: {request.BatchNo}) on Shelf #{request.Shelf_RefID}");
        }
    }
}
