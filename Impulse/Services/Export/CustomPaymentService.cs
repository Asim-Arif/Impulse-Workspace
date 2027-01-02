using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Export;
using DataAccessLibrary.Models.ViewModels.Export;
using DataAccessLibrary.Models.ViewModels;
using Impulse.Services.Setup;

namespace Impulse.Services.Export
{
    public class CustomPaymentService : ICustomPaymentService
    {
        private readonly ICustomPaymentDataAccess _dataAccess;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public CustomPaymentService(ICustomPaymentDataAccess dataAccess, IAuditService auditService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public async Task<List<CustomPaymentStatusModel>> GetCustomPaymentStatusesAsync(string? custCode, int statusIndex)
        {
            return await _dataAccess.GetCustomPaymentStatusesAsync(custCode, statusIndex);
        }

        public async Task<List<AllCustomersBalanceModel>> GetAllCustomersBalanceAsync()
        {
            return await _dataAccess.GetAllCustomersBalanceAsync();
        }

        public async Task<decimal> GetCurrencyExchangeRateAsync(string currency)
        {
            return await _dataAccess.GetCurrencyExchangeRateAsync(currency);
        }

        public async Task<List<GenericDropDownModel>> GetBanksAsync()
        {
            return await _dataAccess.GetBanksAsync();
        }

        public async Task<List<GenericDropDownModel>> GetPrcBanksAsync()
        {
            return await _dataAccess.GetPrcBanksAsync();
        }

        public async Task<List<string>> GetCustomInvoicesForPaymentAsync(string custCode)
        {
            return await _dataAccess.GetCustomInvoicesForPaymentAsync(custCode);
        }

        public async Task<decimal> GetCustomInvoiceBalanceAsync(string customInvoice)
        {
            return await _dataAccess.GetCustomInvoiceBalanceAsync(customInvoice);
        }

        public async Task<string> GetCustomInvoiceGatePassNoAsync(string customInvoice)
        {
            return await _dataAccess.GetCustomInvoiceGatePassNoAsync(customInvoice);
        }

        public async Task<bool> SaveReceivePaymentAsync(ReceivePaymentModel payment)
        {
            bool ok = await _dataAccess.SaveReceivePaymentAsync(payment);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Export", "CustomerPayments",
                    !string.IsNullOrWhiteSpace(payment.CustomInvoice) ? payment.CustomInvoice : payment.CustCode,
                    payment,
                    $"Received payment of {payment.Amount:N2} {payment.Currency} from {payment.CustCode} (Invoice: {payment.CustomInvoice})");
            }
            return ok;
        }

        public async Task<PostPrcModel> GetPrcDetailsAsync(int entryId)
        {
            return await _dataAccess.GetPrcDetailsAsync(entryId);
        }

        /// <summary>
        /// Posts the PRC to the financial ledger. Populates UserName/MachineName from 
        /// IAuditService before delegating to the data access layer.
        /// </summary>
        public async Task<string> PostPrcAsync(PostPrcModel model)
        {
            model.UserName = _auditService.GetCurrentUserName();
            model.MachineName = _auditService.GetClientIpAddress();
            string vchrNo = await _dataAccess.PostPrcAsync(model);
            if (!string.IsNullOrWhiteSpace(vchrNo))
            {
                await _auditLog.LogCreateAsync("Export", "PRC_Post",
                    !string.IsNullOrWhiteSpace(model.CustomInvoice) ? model.CustomInvoice : $"#{model.EntryID}",
                    model,
                    $"Posted PRC for Invoice '{model.CustomInvoice}' ({model.CustCode}) [Voucher: {vchrNo}]");
            }
            return vchrNo;
        }
    }
}
