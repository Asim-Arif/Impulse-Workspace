using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Stock;
using DataAccessLibrary.Interface.Stock;
using Impulse.Services.Setup;

namespace Impulse.Services.Stock
{
    public class ChangeBatchNoService : IChangeBatchNoService
    {
        private readonly IChangeBatchNoDataAccess _changeBatchNoDataAccess;
        private readonly IAuditLogService _auditLog;

        public ChangeBatchNoService(IChangeBatchNoDataAccess changeBatchNoDataAccess, IAuditLogService auditLog)
        {
            _changeBatchNoDataAccess = changeBatchNoDataAccess;
            _auditLog = auditLog;
        }

        public async Task<IEnumerable<object>> GetMaterialsAsync()
        {
            return await _changeBatchNoDataAccess.GetMaterialsAsync();
        }

        public async Task<IEnumerable<ChangeBatchNoViewModel>> GetMaterialBatchesAsync(string materialId)
        {
            return await _changeBatchNoDataAccess.GetMaterialBatchesAsync(materialId);
        }

        public async Task SaveBatchModificationsAsync(IEnumerable<ChangeBatchNoViewModel> modifiedItems)
        {
            var list = modifiedItems?.ToList() ?? new List<ChangeBatchNoViewModel>();
            await _changeBatchNoDataAccess.SaveBatchModificationsAsync(list);
            if (list.Count > 0)
                await _auditLog.LogUpdateAsync("Stock", "MaterialLocationwiseStatus", list.Count == 1 ? "1 item" : $"{list.Count} items", null, new { Count = list.Count }, $"Updated RM batch numbers ({list.Count} row(s))");
        }
    }
}
