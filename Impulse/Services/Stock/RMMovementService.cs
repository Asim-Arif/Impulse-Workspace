using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class RMMovementService : IRMMovementService
    {
        private readonly IRMMovementDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public RMMovementService(IRMMovementDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<LocationwiseStatusViewModel>> GetLocationsForMaterialAsync(string materialId)
        {
            return _dataAccess.GetLocationsForMaterialAsync(materialId);
        }

        public Task<double> GetShelfQuantityAsync(int shelfId, string materialId)
        {
            return _dataAccess.GetShelfQuantityAsync(shelfId, materialId);
        }

        public async Task SaveMovementAsync(RMMovementSaveRequest request, string userName, string machineName)
        {
            await _dataAccess.SaveMovementAsync(request, userName, machineName);
            await _auditLog.LogActionAsync("Stock", "MaterialMovements", request.From_MLS_RefID.ToString(), "Transfer", $"Moved RM from MLS #{request.From_MLS_RefID} to Shelf #{request.To_Shelf_RefID} (Qty: {request.QtyMoved})", null, request);
        }
    }
}
