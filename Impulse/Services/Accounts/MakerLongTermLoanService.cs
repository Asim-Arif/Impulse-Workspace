using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models.ViewModels.Accounts;
using Impulse.Services;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Accounts
{
    public class MakerLongTermLoanService : IMakerLongTermLoanService
    {
        private readonly IMakerLongTermLoanDataAccess _dataAccess;
        private readonly IVoucherService _voucherService;
        private readonly IDBHelperService _dbHelperService;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public MakerLongTermLoanService(
            IMakerLongTermLoanDataAccess dataAccess,
            IVoucherService voucherService,
            IDBHelperService dbHelperService,
            IAuditService auditService,
            IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _voucherService = voucherService;
            _dbHelperService = dbHelperService;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<List<MakerAccountModel>> GetMakerAccountsAsync()
        {
            return _dataAccess.GetMakerAccountsAsync();
        }

        public Task<decimal> GetMakerBalanceAsync(string accNo)
        {
            return _dataAccess.GetMakerLongTermBalanceAsync(accNo);
        }

        public Task<List<MakerMasterPoModel>> GetMakerMasterPOsAsync(long vendId, string accNo)
        {
            return _dataAccess.GetMakerMasterPOsAsync(vendId, accNo);
        }

        public Task<MakerMasterPoModel> GetMasterPoDetailsAsync(string masterPoNo, bool isVendor, long vendId = 0, string? accNo = null)
        {
            return _dataAccess.GetMasterPoDetailsAsync(masterPoNo, isVendor, vendId, accNo);
        }

        public async Task<string> SaveLoanAsync(MakerLongTermLoanDto dto)
        {
            if (string.IsNullOrWhiteSpace(dto.AccNo))
                throw new InvalidOperationException("Please select a valid Maker account.");

            if (dto.Amount <= 0)
                throw new InvalidOperationException("Loan amount must be greater than zero.");

            VoucherViewModel? voucher = null;

            if (!dto.DontPostVoucher)
            {
                if (string.IsNullOrWhiteSpace(dto.PaymentAccNo))
                    throw new InvalidOperationException("Please select a valid payment account.");

                string vchrType = dto.PaymentMode == MakerLoanPaymentMode.Cash ? "CPV"
                                : dto.PaymentMode == MakerLoanPaymentMode.Bank ? "BPV" : "JV";

                string makerDisplayName = !string.IsNullOrWhiteSpace(dto.MakerNo)
                    ? $"{dto.MakerNo} {dto.MakerName}"
                    : dto.MakerName;

                string description = $"Long Term Advance Paid To {makerDisplayName} Amount Paid :{dto.Amount} Ded. Amt : {dto.DAmount}";
                if (!string.IsNullOrWhiteSpace(dto.MasterPONo))
                {
                    description += $" Against PO #{dto.MasterPONo}, PO Value :{dto.POValue} , Already L.T Taken :{dto.LTTaken} , Already S.T Taken : {dto.STTaken}";
                }
                if (!string.IsNullOrWhiteSpace(dto.Description))
                {
                    description += $" — {dto.Description}";
                }

                voucher = new VoucherViewModel
                {
                    VchrNo = $"{vchrType}-000", // InsertVoucherHead_SP extracts prefix and generates sequential VchrNo under UPDLOCK
                    DT = dto.IssueDate,
                    UserName = _auditService.GetCurrentUserName(),
                    MachineName = _auditService.GetClientIpAddress(),
                    Notes = description,
                    LineItems = new List<VoucherLineItemViewModel>
                    {
                        new VoucherLineItemViewModel
                        {
                            AccNo = dto.AccNo,
                            Description = description,
                            Debit = dto.Amount,
                            Credit = 0
                        },
                        new VoucherLineItemViewModel
                        {
                            AccNo = dto.PaymentAccNo,
                            Description = description,
                            Debit = 0,
                            Credit = dto.Amount
                        }
                    }
                };

                if (dto.PaymentMode == MakerLoanPaymentMode.Bank)
                {
                    int.TryParse(dto.BankId, out int bankIdVal);
                    voucher.ChequeDetails = new ChequeViewModel
                    {
                        CDate = dto.IssueDate,
                        AccNo = dto.AccNo,
                        BankAccNo = dto.PaymentAccNo,
                        BankID = bankIdVal,
                        ChequeNo = dto.ChequeNo,
                        ChqBookNo = dto.ChqBookNo,
                        chequeType = dto.ChequeType ?? "Open",
                        ChequeDate = dto.ChequeDate,
                        Amount = dto.Amount,
                        Description = description,
                        Payment = true,
                        Posted = false,
                        Bounced = false
                    };
                }
            }

            // Atomic SQL transaction: saves voucher (if any) + MakerAdvances using the locked VchrNo
            string resultVchr = await _dataAccess.SaveMakerLongTermLoanAsync(dto, voucher);
            await _auditLog.LogCreateAsync("Accounts", "MakerAdvances",
                !string.IsNullOrWhiteSpace(resultVchr) ? resultVchr : dto.AccNo,
                dto,
                $"Issued Long-Term Loan of {dto.Amount:N2} (Ded: {dto.DAmount:N2}) to {dto.MakerName} ({dto.AccNo})" + (!string.IsNullOrWhiteSpace(resultVchr) ? $" [Voucher: {resultVchr}]" : ""));
            return resultVchr;
        }
    }
}
