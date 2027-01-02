using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class VendorBillingListService : IVendorBillingListService
    {
        private readonly IVendorBillingListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public VendorBillingListService(IVendorBillingListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<IEnumerable<VendorBillingListViewModel>> GetVendorBillingListAsync(DateTime fromDate, DateTime toDate, string vendorId, bool isSample, int catalogType = 0)
        {
            return _dataAccess.GetVendorBillingListAsync(fromDate, toDate, vendorId, isSample, catalogType);
        }

        public Task<IEnumerable<object>> GetVendorsAsync()
        {
            return _dataAccess.GetVendorsAsync();
        }

        public async Task DeleteVendorBillAsync(int entryId)
        {
            await _dataAccess.DeleteVendorBillAsync(entryId);
            await _auditLog.LogDeleteAsync("Stock", "VendorBills", entryId.ToString(), new { EntryId = entryId }, $"Deleted vendor bill #{entryId}");
        }
    }
}
