using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Dashboard;
using DataAccessLibrary.Models.ViewModels.Dashboard;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;

namespace Impulse.Services.Dashboard
{
    public class ProductionPlanningDashboardService : IProductionPlanningDashboardService
    {
        private readonly IProductionPlanningDashboardDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public ProductionPlanningDashboardService(
            IProductionPlanningDashboardDataAccess dac,
            IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public Task<List<LookupItemString>> GetCustomersAsync() => _dac.GetCustomersAsync();

        public Task<List<string>> GetCountriesByCustomerAsync(string custCode) => _dac.GetCountriesByCustomerAsync(custCode);

        public Task<List<LookupItemString>> GetArticlesAsync(string custCode, string country) => _dac.GetArticlesAsync(custCode, country);

        public Task<ProductionPlanningDashboardData> GetDashboardDataAsync(string itemCode, string? filterOrderNo = null) =>
            _dac.GetDashboardDataAsync(itemCode, filterOrderNo);

        public Task<List<ForgingCrossDemandItem>> GetForgingCrossDemandAsync(long rmid, string currentItemCode) =>
            _dac.GetForgingCrossDemandAsync(rmid, currentItemCode);

        public async Task<bool> ToggleForgingFunctionalStatusAsync(string itemCode, long rmid, bool isInactive)
        {
            bool ok = await _dac.ToggleForgingFunctionalStatusAsync(itemCode, rmid, isInactive);
            if (ok)
            {
                await _auditLog.LogUpdateAsync(
                    "Production",
                    "ItemsRMComp",
                    $"{itemCode}|{rmid}",
                    new { Functional_Status = isInactive ? 0 : 1 },
                    new { Functional_Status = isInactive ? 1 : 0 },
                    $"Set forging RMID {rmid} on {itemCode} to {(isInactive ? "Inactive" : "Active")}");
            }
            return ok;
        }

        public async Task<bool> CloseLotAsync(string lotNo, string userName, string machineName)
        {
            bool ok = await _dac.CloseLotAsync(lotNo, userName, machineName);
            if (ok)
            {
                await _auditLog.LogActionAsync(
                    "Production",
                    "Lots_Closed",
                    lotNo,
                    "CLOSE_LOT",
                    $"Closed lot {lotNo} from Production Planning Dashboard",
                    null,
                    new { LotNo = lotNo, UserName = userName, MachineName = machineName });
            }
            return ok;
        }

        public async Task<bool> ClosePOAsync(long entryID)
        {
            bool ok = await _dac.ClosePOAsync(entryID);
            if (ok)
            {
                await _auditLog.LogUpdateAsync(
                    "Production",
                    "VendIssued",
                    entryID.ToString(),
                    new { Closed = 0 },
                    new { Closed = 1 },
                    $"Closed Maker PO EntryID {entryID} from Production Planning Dashboard");
            }
            return ok;
        }
    }
}
