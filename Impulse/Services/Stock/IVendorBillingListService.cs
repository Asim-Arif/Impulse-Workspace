using DataAccessLibrary.Models.ViewModels.Stock;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public interface IVendorBillingListService
    {
        Task<IEnumerable<VendorBillingListViewModel>> GetVendorBillingListAsync(DateTime fromDate, DateTime toDate, string vendorId, bool isSample, int catalogType = 0);
        Task<IEnumerable<object>> GetVendorsAsync();
        Task DeleteVendorBillAsync(int entryId);
    }
}
