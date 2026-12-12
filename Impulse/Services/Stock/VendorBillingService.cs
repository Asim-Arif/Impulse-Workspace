using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class VendorBillingService : IVendorBillingService
    {
        private readonly IVendorBillingDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public VendorBillingService(IVendorBillingDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<IEnumerable<VendorLookupModel>> GetVendorsAsync() =>
            _dataAccess.GetVendorsAsync();

        public Task<IEnumerable<AccountLookupModel>> GetActiveAccountsAsync() =>
            _dataAccess.GetActiveAccountsAsync();

        public Task<IEnumerable<VendorBillingRowViewModel>> GetUnpostedReceivingsAsync(
            string vendorAccNo, DateTime dateFrom, DateTime dateTo, int catalogType = 0) =>
            _dataAccess.GetUnpostedReceivingsAsync(vendorAccNo, dateFrom, dateTo, catalogType);

        public Task<IEnumerable<MaterialDeductionRowViewModel>> GetMaterialIssuancesAsync(
            string vendorAccNo, int catalogType = 0) =>
            _dataAccess.GetMaterialIssuancesAsync(vendorAccNo, catalogType);

        public Task<decimal> GetShortTermDeductionAsync(string vendorAccNo) =>
            _dataAccess.GetShortTermDeductionAsync(vendorAccNo);

        public Task<decimal> GetLongTermDeductionAsync(string vendorAccNo) =>
            _dataAccess.GetLongTermDeductionAsync(vendorAccNo);

        public Task<int> GetNextBillNoAsync(string vendorAccNo) =>
            _dataAccess.GetNextBillNoAsync(vendorAccNo);

        public async Task UpdateReceivingRateAsync(int entryId, float newRate)
        {
            await _dataAccess.UpdateReceivingRateAsync(entryId, newRate);
            await _auditLog.LogActionAsync("Stock", "VendGateRcvdDetail", $"#{entryId}", "Update",
                $"Updated Vendor Billing receiving rate on #{entryId} to {newRate:N2}",
                null, new Dictionary<string, object?> { ["EntryID"] = entryId, ["Rate"] = newRate });
        }

        public Task HideFromBillingAsync(int entryId, string userName, string machineName) =>
            _dataAccess.HideFromBillingAsync(entryId, userName, machineName);

        public Task<List<int>> GetPendingBillingEntryIdsAsync(DateTime dateFrom, DateTime dateTo, int catalogType = 0) =>
            _dataAccess.GetPendingBillingEntryIdsAsync(dateFrom, dateTo, catalogType);

        public async Task<(int BillNo, string VchrNo)> SavePostedBillAsync(VendorBillingPostModel model)
        {
            var res = await _dataAccess.SavePostedBillAsync(model);
            await _auditLog.LogCreateAsync("Stock", "VendorPostedBills",
                !string.IsNullOrWhiteSpace(res.VchrNo) ? res.VchrNo : $"Bill-{res.BillNo}",
                model,
                $"Posted Vendor Bill #{res.BillNo} (Voucher: {res.VchrNo})");
            return res;
        }
    }
}
