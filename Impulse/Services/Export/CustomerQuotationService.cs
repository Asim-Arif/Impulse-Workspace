using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Export;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Services.Setup;

namespace Impulse.Services.Export
{
    public class CustomerQuotationService : ICustomerQuotationService
    {
        private readonly ICustomerQuotationDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public CustomerQuotationService(ICustomerQuotationDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public async Task<List<CustomerQuotationListItemModel>> GetQuotationListAsync(DateTime dtFrom, DateTime dtTo, string custCode, string country)
        {
            return await _dataAccess.GetQuotationListAsync(dtFrom, dtTo, custCode, country);
        }

        public async Task<CustomerQuotationViewModel?> GetQuotationAsync(int quotationNo)
        {
            return await _dataAccess.GetQuotationAsync(quotationNo);
        }

        public async Task<bool> SaveQuotationAsync(CustomerQuotationViewModel quotation, List<int> deletedItemIds, List<int> deletedChargeIds)
        {
            var before = quotation.QuotationNo > 0 ? await _dataAccess.GetQuotationAsync(quotation.QuotationNo) : null;
            bool ok = await _dataAccess.SaveQuotationAsync(quotation, deletedItemIds, deletedChargeIds);
            if (ok)
            {
                string key = $"#{quotation.QuotationNo}";
                if (before == null)
                    await _auditLog.LogCreateAsync("Export", "FQuotations", key, quotation, $"Created Quotation {key} for {quotation.CustCode}");
                else
                    await _auditLog.LogUpdateAsync("Export", "FQuotations", key, before, quotation, $"Updated Quotation {key} for {quotation.CustCode}");
            }
            return ok;
        }

        public async Task<int> GetNextQuotationNoAsync()
        {
            return await _dataAccess.GetNextQuotationNoAsync();
        }

        public async Task<bool> DeleteQuotationAsync(int quotationNo)
        {
            var before = await _dataAccess.GetQuotationAsync(quotationNo);
            bool ok = await _dataAccess.DeleteQuotationAsync(quotationNo);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Export", "FQuotations", $"#{quotationNo}", before, $"Deleted Quotation #{quotationNo}");
            }
            return ok;
        }
    }
}
