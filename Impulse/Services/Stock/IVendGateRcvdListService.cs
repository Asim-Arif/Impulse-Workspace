using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Stock;

namespace Impulse.Services.Stock
{
    public interface IVendGateRcvdListService
    {
        Task<List<object>> GetVendorsAsync();
        Task<List<object>> GetRMGroupsAsync();
        Task<List<VendGateRcvdListViewModel>> GetReceivingListAsync(DateTime fromDate, DateTime toDate, string vendorId, string poNo, string groupId, bool sampleOrder, int catalogType = 0);
        Task DeleteReceivingAsync(string rcvId);
    }
}
