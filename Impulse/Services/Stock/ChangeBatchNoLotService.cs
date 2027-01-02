using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Company;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class ChangeBatchNoLotService : IChangeBatchNoLotService
    {
        private readonly IChangeBatchNoLotDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public ChangeBatchNoLotService(IChangeBatchNoLotDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<ItemViewModel>> GetItemsAsync()
        {
            return _dataAccess.GetItemsAsync();
        }

        public Task<List<LotListViewModel>> GetLotsByMaterialAsync(string materialId)
        {
            return _dataAccess.GetLotsByMaterialAsync(materialId);
        }

        public async Task UpdateLotsAsync(List<LotListViewModel> lots, string userName, string machineName)
        {
            await _dataAccess.UpdateLotsAsync(lots, userName, machineName);
            int count = lots?.Count ?? 0;
            if (count > 0)
                await _auditLog.LogUpdateAsync("Stock", "Lots_List", $"{count} lots", null, new { Count = count }, $"Updated lot batch numbers ({count} lot(s))");
        }
    }
}
