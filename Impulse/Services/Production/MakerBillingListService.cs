using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;

namespace Impulse.Services.Production
{
    public class MakerBillingListService : IMakerBillingListService
    {
        private readonly IMakerBillingListDataAccess _dataAccess;
        private readonly IVoucherService _voucherService;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public MakerBillingListService(
            IMakerBillingListDataAccess dataAccess,
            IVoucherService voucherService,
            IAuditService auditService,
            IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _voucherService = voucherService;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<List<LookupItemInt>> GetMakersAsync() => _dataAccess.GetMakersAsync();

        public Task<List<MakerBillingListItem>> GetPostedBillsListAsync(MakerBillingListFilter filter) => _dataAccess.GetPostedBillsListAsync(filter);

        public Task<List<LookupItemString>> GetPaymentCreditAccountsAsync() => _dataAccess.GetPaymentCreditAccountsAsync();

        public Task<string?> GetMakerAccountNoAsync(int vendId) => _dataAccess.GetMakerAccountNoAsync(vendId);

        public async Task<string> PostPaymentVoucherAsync(MakerBillingPaymentVoucherRequest request)
        {
            if (request.Amount <= 0)
                throw new InvalidOperationException("Payment amount must be greater than zero.");

            string makerAccNo = await _dataAccess.GetMakerAccountNoAsync(request.VendID)
                ?? request.DebitAccountNo;

            if (string.IsNullOrWhiteSpace(makerAccNo))
                throw new InvalidOperationException("Maker does not have an Account Number configured.");

            if (string.IsNullOrWhiteSpace(request.CreditAccountNo))
                throw new InvalidOperationException("Please select a valid Cash / Bank Credit Account.");

            string vchrType = request.PaymentMode == "Bank" ? "BPV" : "CPV";
            string userName = _auditService.GetCurrentUserName();
            string machineName = _auditService.GetClientIpAddress();

            string vchrNo = await _voucherService.GetNextVchrNo(request.PaymentDate, vchrType);

            string description = !string.IsNullOrWhiteSpace(request.Remarks)
                ? request.Remarks.Trim()
                : $"Payment against Maker Bill #{request.BillNo} (Vchr #{request.BillVoucherNo}) to {request.MakerName}";

            var voucher = new VoucherViewModel
            {
                VchrNo = vchrNo,
                DT = request.PaymentDate,
                UserName = userName,
                MachineName = machineName,
                Notes = description,
                LineItems = new List<VoucherLineItemViewModel>
                {
                    // Debit Maker
                    new VoucherLineItemViewModel
                    {
                        AccNo = makerAccNo,
                        Debit = request.Amount,
                        Credit = 0,
                        Description = description
                    },
                    // Credit Cash / Bank
                    new VoucherLineItemViewModel
                    {
                        AccNo = request.CreditAccountNo,
                        Debit = 0,
                        Credit = request.Amount,
                        Description = description
                    }
                }
            };

            await _voucherService.SaveVoucherAsync(voucher);
            await _dataAccess.RecordPaymentVoucherAsync(request.MPB_RefID, vchrNo, request.Amount);
            await _auditLog.LogCreateAsync("Production", "MakerPostedBills_Payment", vchrNo,
                new { request.MPB_RefID, request.BillNo, request.VendID, request.MakerName, request.Amount, request.PaymentMode, VoucherNo = vchrNo },
                $"Posted payment voucher {vchrNo} ({request.Amount:N2}) against Maker Bill #{request.BillNo}");
            return vchrNo;
        }

        public async Task<bool> DeletePostedBillAsync(long entryId, string userName)
        {
            var ok = await _dataAccess.DeletePostedBillAsync(entryId, userName);
            if (ok)
                await _auditLog.LogDeleteAsync("Production", "MakerPostedBills", entryId.ToString(), new { EntryId = entryId, UserName = userName }, $"Deleted posted maker bill #{entryId}");
            return ok;
        }
    }
}
