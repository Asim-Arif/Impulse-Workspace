using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;

namespace Impulse.Services.Stock
{
    public class VendGateRcvdListService : IVendGateRcvdListService
    {
        private readonly IVendGateRcvdListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public VendGateRcvdListService(IVendGateRcvdListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public async Task<List<object>> GetVendorsAsync()
        {
            return await _dataAccess.GetVendorsAsync();
        }

        public async Task<List<object>> GetRMGroupsAsync()
        {
            return await _dataAccess.GetRMGroupsAsync();
        }

        public async Task<List<VendGateRcvdListViewModel>> GetReceivingListAsync(DateTime fromDate, DateTime toDate, string vendorId, string poNo, string groupId, bool sampleOrder, int catalogType = 0)
        {
            return await _dataAccess.GetReceivingListAsync(fromDate, toDate, vendorId, poNo, groupId, sampleOrder, catalogType);
        }

        public async Task DeleteReceivingAsync(string rcvId)
        {
            await _dataAccess.DeleteReceivingAsync(rcvId);
            await _auditLog.LogDeleteAsync("Stock", "VendRcvd", rcvId, new { RcvID = rcvId }, $"Deleted vendor gate receiving #{rcvId}");
        }
    }
}
