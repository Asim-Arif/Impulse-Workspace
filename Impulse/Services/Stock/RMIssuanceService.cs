using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class RMIssuanceService : IRMIssuanceService
    {
        private readonly IRMIssuanceDataAccess _dataAccess;
        private readonly IStockNotificationService _stockNotificationService;
        private readonly IAuditLogService _auditLog;

        public RMIssuanceService(
            IRMIssuanceDataAccess dataAccess,
            IStockNotificationService stockNotificationService,
            IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _stockNotificationService = stockNotificationService;
            _auditLog = auditLog;
        }

        public async Task<IEnumerable<MakerLookupModel>> GetMakersAsync()
        {
            return await _dataAccess.GetMakersAsync();
        }

        public async Task<IEnumerable<EmployeeLookupModel>> GetEmployeesAsync()
        {
            return await _dataAccess.GetEmployeesAsync();
        }

        public async Task<IEnumerable<RMLookupModel>> GetMaterialsAsync(int catalogType = 0)
        {
            return await _dataAccess.GetMaterialsAsync(catalogType);
        }

        public async Task<IEnumerable<RMLocationModel>> GetMaterialLocationsAsync(int rmid)
        {
            var locations = await _dataAccess.GetMaterialLocationsAsync(rmid);
            foreach (var loc in locations)
            {
                loc.Display = string.IsNullOrWhiteSpace(loc.BatchNo) 
                    ? $"{loc.Store} ({loc.ShelfQty})" 
                    : $"Batch:{loc.BatchNo} Lot:{loc.LotNo} {loc.Store} ({loc.ShelfQty})";
            }
            return locations;
        }

        public async Task<RMDetailsModel> GetRMDetailsAsync(int rmid)
        {
            return await _dataAccess.GetRMDetailsAsync(rmid);
        }

        public async Task<IEnumerable<RMHistoryRowModel>> GetIssuanceHistoryAsync(bool isMaker, string recipientId, DateTime fromDate, DateTime toDate)
        {
            return await _dataAccess.GetIssuanceHistoryAsync(isMaker, recipientId, fromDate, toDate);
        }

        public async Task<IEnumerable<IssuanceReceiptLookupModel>> GetProductionIssuancesAsync(int vendorId)
        {
            return await _dataAccess.GetProductionIssuancesAsync(vendorId);
        }

        public async Task<IEnumerable<DataAccessLibrary.Models.ViewModels.Stock.RMLookupModel>> GetMaterialsByIssuanceAsync(int entryId)
        {
            return await _dataAccess.GetMaterialsByIssuanceAsync(entryId);
        }

        public async Task<string> SaveIssuanceTransactionAsync(RMIssuanceSaveRequest request)
        {
            var issNo = await _dataAccess.SaveIssuanceTransactionAsync(request);

            if (!string.IsNullOrWhiteSpace(issNo))
            {
                await _auditLog.LogCreateAsync("Stock", "RMIssuance", issNo, request,
                    $"Issued Raw Material '{issNo}' ({request?.Rows?.Count ?? 0} row(s))");
            }

            if (!string.IsNullOrWhiteSpace(issNo) && request?.Rows != null)
            {
                var processedCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var row in request.Rows)
                {
                    if (!string.IsNullOrWhiteSpace(row.RMID1) && processedCodes.Add(row.RMID1.Trim()))
                    {
                        _ = _stockNotificationService.CheckAndNotifyStockMovementAsync(
                            row.RMID1.Trim(), 
                            "RM Issuance", 
                            issNo);
                    }
                }
            }

            return issNo;
        }
    }
}
