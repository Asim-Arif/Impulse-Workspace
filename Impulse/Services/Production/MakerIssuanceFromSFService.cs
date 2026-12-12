using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class MakerIssuanceFromSFService : IMakerIssuanceFromSFService
    {
        private readonly IMakerIssuanceFromSFDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public MakerIssuanceFromSFService(IMakerIssuanceFromSFDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<ProcessPOLookupModel>> GetAllProcessesAsync()
        {
            return _dataAccess.GetAllProcessesAsync();
        }

        public Task<List<ProcessPOLookupModel>> GetReturnProcessesForItemAsync(string itemId)
        {
            return _dataAccess.GetReturnProcessesForItemAsync(itemId);
        }

        public Task<SFLotLookupResultModel?> LookupLotNoAsync(string lotNo)
        {
            return _dataAccess.LookupLotNoAsync(lotNo);
        }

        public Task<List<SFStockItemLookupModel>> GetAvailableSFItemsAsync(int processId = 0, long vendId = 0, int returnProcessId = 0)
        {
            return _dataAccess.GetAvailableSFItemsAsync(processId, vendId, returnProcessId);
        }

        public Task<List<SFStockOpeningLocationModel>> GetStockOpeningLocationsForItemAsync(string itemId, int processId)
        {
            return _dataAccess.GetStockOpeningLocationsForItemAsync(itemId, processId);
        }

        public Task<List<UnshippedOrderLookupModel>> GetUnshippedOrdersForItemAsync(string itemId)
        {
            return _dataAccess.GetUnshippedOrdersForItemAsync(itemId);
        }

        public Task<decimal> GetItemRateAsync(long vendId, int processId, int returnProcessId, string itemId)
        {
            return _dataAccess.GetItemRateAsync(vendId, processId, returnProcessId, itemId);
        }

        public Task<List<PlannedSFLotAllocationModel>> GetPlannedSFAllocationsForOrderAsync(string orderNo)
        {
            return _dataAccess.GetPlannedSFAllocationsForOrderAsync(orderNo);
        }

        public async Task<long> SaveSFIssuanceAsync(CreateSFIssuanceHeaderModel header, List<CreateSFIssuanceLineModel> lines, string userName, int userId, string machineName)
        {
            long id = await _dataAccess.SaveSFIssuanceAsync(header, lines, userName, userId, machineName);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("Production", "VendIssued", $"SF-#{id}", header,
                    $"Issued Semi-Finished Stock to Maker #{header.VendID} ({lines?.Count ?? 0} line(s))");
            }
            return id;
        }
    }
}
