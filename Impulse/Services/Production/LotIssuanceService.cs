using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class LotIssuanceService : ILotIssuanceService
    {
        private readonly ILotIssuanceDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public LotIssuanceService(ILotIssuanceDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<ProcessPOLookupModel>> GetProcessesAsync()
        {
            return _dataAccess.GetProcessesAsync();
        }

        public Task<List<MakerPOLookupModel>> GetMakersForProcessAsync(int processId)
        {
            return _dataAccess.GetMakersForProcessAsync(processId);
        }

        public Task<LotIssuanceLookupResultModel> LookupLotForIssuanceAsync(string lotNo)
        {
            return _dataAccess.LookupLotForIssuanceAsync(lotNo);
        }

        public Task<List<AvailableLotIssuanceItemModel>> GetAvailableIssuanceItemsAsync(int processId, long vendId)
        {
            return _dataAccess.GetAvailableIssuanceItemsAsync(processId, vendId);
        }

        public async Task<long> SaveLotIssuanceAsync(CreateLotIssuanceHeaderModel header, List<CreateLotIssuanceLineModel> lines, string userName, int userId, string machineName)
        {
            long id = await _dataAccess.SaveLotIssuanceAsync(header, lines, userName, userId, machineName);
            if (id > 0)
            {
                var lots = lines?.Select(l => l.LotNo).Where(l => !string.IsNullOrWhiteSpace(l)).Distinct().Take(5).ToList() ?? new List<string>();
                string lotsStr = string.Join(", ", lots);
                await _auditLog.LogCreateAsync("Production", "VendIssued", $"LotIss-#{id}", header,
                    $"Issued {lines?.Count ?? 0} lot line(s) to Maker #{header.VendID} (Process #{header.ProcessID})" + (!string.IsNullOrEmpty(lotsStr) ? $" [Lots: {lotsStr}]" : ""));
            }
            return id;
        }

        public Task<List<ProcessPOLookupModel>> GetSubsequentProcessesForSkipAsync(string itemCode, int currentProcessId, bool isReworkLot, int repairType)
        {
            return _dataAccess.GetSubsequentProcessesForSkipAsync(itemCode, currentProcessId, isReworkLot, repairType);
        }

        public async Task<bool> SkipProcessAsync(string itemCode, int currentProcessId, int newProcessId, string lotNo)
        {
            bool ok = await _dataAccess.SkipProcessAsync(itemCode, currentProcessId, newProcessId, lotNo);
            if (ok)
            {
                await _auditLog.LogActionAsync("Production", "VendRcvdDetail", lotNo, "Update",
                    $"Skipped process on Lot '{lotNo}' ({itemCode}): Process #{currentProcessId} -> #{newProcessId}",
                    new Dictionary<string, object?> { ["ProcessID"] = currentProcessId },
                    new Dictionary<string, object?> { ["ProcessID"] = newProcessId, ["ItemCode"] = itemCode, ["LotNo"] = lotNo });
            }
            return ok;
        }

        public Task<List<EmployeeLookupModel>> GetEmployeesWithCapacityAsync(int processId)
        {
            return _dataAccess.GetEmployeesWithCapacityAsync(processId);
        }

        public Task<long> GetFactoryMakerVendIdAsync()
        {
            return _dataAccess.GetFactoryMakerVendIdAsync();
        }

        public Task<decimal> GetItemRateAsync(long vendId, int processId, string itemId, string? custCode = null)
        {
            return _dataAccess.GetItemRateAsync(vendId, processId, itemId, custCode);
        }
    }
}
