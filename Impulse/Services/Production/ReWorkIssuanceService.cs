using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class ReWorkIssuanceService : IReWorkIssuanceService
    {
        private readonly IReWorkIssuanceDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public ReWorkIssuanceService(IReWorkIssuanceDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<LookupItemString>> GetArticlesAsync() => _dataAccess.GetArticlesAsync();
        public Task<List<LookupItemInt>> GetRepairTypesAsync() => _dataAccess.GetRepairTypesAsync();
        public Task<List<ReWorkAvailableItem>> GetAvailableReWorkLotsAsync(ReWorkIssuanceFilter filter) => _dataAccess.GetAvailableReWorkLotsAsync(filter);
        public Task<List<LookupItemInt>> GetMakersForRepairProcessAsync(int repairRefId) => _dataAccess.GetMakersForRepairProcessAsync(repairRefId);
        public async Task<ReWorkIssuanceResult> SaveReWorkIssuanceAsync(SaveReWorkIssuanceRequest request)
        {
            var res = await _dataAccess.SaveReWorkIssuanceAsync(request);
            if (res.Success)
            {
                decimal totalQty = request.StagedItems?.Sum(x => x.Qty) ?? 0;
                await _auditLog.LogCreateAsync("Production", "VendIssued", res.NewLotNo ?? request.ItemID,
                    new Dictionary<string, object?>
                    {
                        ["NewLotNo"] = res.NewLotNo,
                        ["MakerIssNo"] = res.MakerIssNo,
                        ["ItemID"] = request.ItemID,
                        ["MakerID"] = request.MakerID,
                        ["TotalQty"] = totalQty,
                        ["StagedCount"] = request.StagedItems?.Count ?? 0
                    },
                    $"Issued Re-Work Lot #{res.NewLotNo} for Item '{request.ItemID}' (Qty: {totalQty:N0}, Maker #{request.MakerID})");
            }
            return res;
        }
    }
}
