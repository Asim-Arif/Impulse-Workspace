using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class VendGateRcvdInspectionService : IVendGateRcvdInspectionService
    {
        private readonly IVendGateRcvdInspectionDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public VendGateRcvdInspectionService(IVendGateRcvdInspectionDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<VendGateRcvdInspectionMaterialItem>> GetMaterialsByRcvIDAsync(string rcvId)
        {
            return _dataAccess.GetMaterialsByRcvIDAsync(rcvId);
        }

        public Task<VendGateRcvdInspectionViewModel> GetInspectionByMaterialAsync(int entryId, int groupId)
        {
            return _dataAccess.GetInspectionByMaterialAsync(entryId, groupId);
        }

        public async Task SaveInspectionAsync(VendGateRcvdInspectionViewModel model, string userName, string machineName)
        {
            await _dataAccess.SaveInspectionAsync(model, userName, machineName);
            await _auditLog.LogUpdateAsync("Stock", "VendRcvdDetailPO_Inspection", model.VRDPO_RefID.ToString(), null,
                new { model.EntryID, model.VRDPO_RefID, model.DT, model.IsPassed, model.Disposation, model.Comments },
                $"Saved vendor gate inspection for VRDPO #{model.VRDPO_RefID} ({(model.IsPassed ? "Pass" : "Fail")})");
        }
    }
}
