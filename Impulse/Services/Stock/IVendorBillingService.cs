using DataAccessLibrary.Models.ViewModels.Stock;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public interface IVendorBillingService
    {
        Task<IEnumerable<VendorLookupModel>> GetVendorsAsync();
        Task<IEnumerable<AccountLookupModel>> GetActiveAccountsAsync();
        Task<IEnumerable<VendorBillingRowViewModel>> GetUnpostedReceivingsAsync(string vendorAccNo, DateTime dateFrom, DateTime dateTo, int catalogType = 0);
        Task<IEnumerable<MaterialDeductionRowViewModel>> GetMaterialIssuancesAsync(string vendorAccNo, int catalogType = 0);
        Task<decimal> GetShortTermDeductionAsync(string vendorAccNo);
        Task<decimal> GetLongTermDeductionAsync(string vendorAccNo);
        Task<int> GetNextBillNoAsync(string vendorAccNo);
        Task UpdateReceivingRateAsync(int entryId, float newRate);
        Task HideFromBillingAsync(int entryId, string userName, string machineName);
        Task<List<int>> GetPendingBillingEntryIdsAsync(DateTime dateFrom, DateTime dateTo, int catalogType = 0);
        Task<(int BillNo, string VchrNo)> SavePostedBillAsync(VendorBillingPostModel model);
    }
}
