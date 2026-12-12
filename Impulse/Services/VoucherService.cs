using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models.ViewModels;
using DataAccessLibrary.Models.ViewModels.Accounts;
using Impulse.Services.Setup;
using System.Data;
using System.Linq;

namespace Impulse.Services
{
    public class VoucherService : IVoucherService
    {
        private readonly IVouchersDataAccess _dataAccess;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;
        public VoucherService(IVouchersDataAccess dataAccess, IAuditService auditService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }
        public async Task<string> GetNextVchrNo(DateTime OnDate, string VoucherType)
        { 
            string nextVoucherNo = await _dataAccess.GetNextVchrNo(OnDate, VoucherType);
            return nextVoucherNo;
        }
        public async Task<string> GetNextVchrNo_Approval(DateTime OnDate, string VoucherType)
        {
            string nextVoucherNo = await _dataAccess.GetNextVchrNo_Approval(OnDate, VoucherType);
            return nextVoucherNo;
        }
        public async Task<List<GenericDropDownModel>> GetValuesForDropDown(string strTableName, string strFieldName_ID, string strFieldName_Description, string strCondition = "")
        {            
            return await _dataAccess.GetValuesForDropDown(strTableName, strFieldName_ID, strFieldName_Description, strCondition);
        }
        public async Task<List<GenericDropDownModel>> GetBPVPaymentTypes()
        {
            return await _dataAccess.GetBPVPaymentTypes();
        }
        public async Task<List<GenericDropDownModel>> GetOnlineVoucherPaymentModes()
        {
            return await _dataAccess.GetOnlineVoucherPaymentModes();
        }
        public async Task<List<ChartOfAccountsModel>> GetTransactionalAccounts(string? strCondition = null)
        {
            return await _dataAccess.GetTransactionalAccounts(strCondition);
        }
        public async Task<List<BankAccountInfo>> GetBankAccounts()
        { 
            return await _dataAccess.GetBankAccounts();
        }
        public async Task<ChequeInfo> GetNewChequeNumbersByBankAccount(string strAccNo)
        { 
            return await _dataAccess.GetNewChequeNumbersByBankAccount(strAccNo);
        }
        public async Task<ChequeValidationResult> ValidateChequeAsync(string bankAccNo, string chequeNo)
        {
            if (string.IsNullOrWhiteSpace(bankAccNo))
            {
                return ChequeValidationResult.Error("Please select a Bank Account first.");
            }
            if (string.IsNullOrWhiteSpace(chequeNo))
            {
                return ChequeValidationResult.Error("Please enter a Cheque Number.");
            }

            var cleanAccNo = bankAccNo.Trim();
            var cleanChqNo = chequeNo.Trim();

            var cheque = await _dataAccess.GetChequeDetailsByNoAsync(cleanAccNo, cleanChqNo);
            if (cheque == null)
            {
                return ChequeValidationResult.Error($"Cheque No. '{cleanChqNo}' does not belong to the selected Bank Account.");
            }
            if (cheque.Issued)
            {
                return ChequeValidationResult.Error($"Cheque No. '{cleanChqNo}' has already been issued.", alreadyIssued: true);
            }

            return ChequeValidationResult.Valid(cheque.ChqBookNo, cheque.ChqNo);
        }
        public async Task<decimal> GetBalance(string strAccNo, DateTime OnDate)
        { 
            return await _dataAccess.GetBalance(strAccNo, OnDate); 
        }
        public async Task<long> GetNextSNo(DateTime OnDate, string strTableName)
        { 
            return await _dataAccess.GetNextSNo(OnDate, strTableName);
        }
        public async Task<List<VAD_Voucher_DetailViewModel>> GetPendingJVsByAccount(string accNo) 
        {
            return await _dataAccess.GetPendingJVsByAccount(accNo);
        }
        public async Task<string> SaveVoucherAsync(VoucherViewModel voucher)
        {
            voucher.UserName = _auditService.GetCurrentUserName();
            voucher.MachineName=_auditService.GetClientIpAddress();

            long SNo = await _dataAccess.GetNextSNo(voucher.DT, "Vouchers");
            long ChequeSNo = 0;//await _dataAccess.GetNextSNo(voucher.DT, "Cheque");
            if (voucher.ChequeDetails != null)
            {
                ChequeSNo = await _dataAccess.GetNextSNo(voucher.DT, "Cheque");
                voucher.ChequeDetails.SNo = ChequeSNo;                
            }
            decimal dLargestDebit = 0;
            decimal Balance = 0;
            foreach (var line in voucher.LineItems)
            {
                Balance = 0;//Balance will be updated in [dbo].[InsertVoucherLineItems_SP] //await GetBalance(line.AccNo, voucher.DT);
                //Balance = Balance + line.Debit - line.Credit;
                line.SNo = SNo;
                SNo += 1;
                line.Balance = Balance; //passing 0 as balance will be updated in SP
                line.CSNo = 0;
                line.VDate = voucher.DT;
                if (voucher.ChequeDetails != null)  //this is to make sure that if it's Bank Payment voucher then update CSNo
                {
                    if (line.AccNo == voucher.ChequeDetails.BankAccNo)
                        line.CSNo = (long)ChequeSNo;

                    if (line.Debit > dLargestDebit) //this is to get the Cheque Account No.
                    {
                        dLargestDebit = line.Debit;
                        voucher.ChequeDetails.AccNo = line.AccNo;
                    }
                }
            }
            string strVchrNo=await _dataAccess.ExecuteVoucherSave(voucher);
            if (!string.IsNullOrWhiteSpace(strVchrNo))
            {
                decimal totalDebit = voucher.LineItems?.Sum(l => l.Debit) ?? 0;
                int lineCount = voucher.LineItems?.Count ?? 0;
                await _auditLog.LogCreateAsync("Accounts", "Vouchers", strVchrNo,
                    new Dictionary<string, object?>
                    {
                        ["VchrNo"] = strVchrNo,
                        ["DT"] = voucher.DT,
                        ["TotalAmount"] = totalDebit,
                        ["LineCount"] = lineCount,
                        ["Notes"] = voucher.Notes,
                        ["ChequeNo"] = voucher.ChequeDetails?.ChequeNo
                    },
                    $"Posted Voucher '{strVchrNo}' ({lineCount} line(s), Total: {totalDebit:N2})");
            }
            return strVchrNo;
        }
        public async Task<Voucher_MainSaveResult> SaveVoucherMainAsync(Vouchers_MainViewModel voucher)
        {
            voucher.UserName = _auditService.GetCurrentUserName();
            voucher.MachineName = _auditService.GetClientIpAddress();

            decimal Balance = 0;
            foreach (var line in voucher.LineItems)
            {
                Balance = await GetBalance(line.AccNo, voucher.DT);                
                line.Balance = Balance; //passing 0 as balance will be updated in SP
                line.CSNo = 0;                                
            }
            Voucher_MainSaveResult voucher_MainSaveResult = await _dataAccess.ExecuteVoucher_MainSave(voucher);
            if (voucher_MainSaveResult != null && !string.IsNullOrWhiteSpace(voucher_MainSaveResult.VchrNo))
            {
                decimal totalDebit = voucher.LineItems?.Sum(l => l.Debit) ?? 0;
                int lineCount = voucher.LineItems?.Count ?? 0;
                await _auditLog.LogCreateAsync("Accounts", "Vouchers_Main", voucher_MainSaveResult.VchrNo,
                    new Dictionary<string, object?>
                    {
                        ["VchrNo"] = voucher_MainSaveResult.VchrNo,
                        ["DT"] = voucher.DT,
                        ["TotalAmount"] = totalDebit,
                        ["LineCount"] = lineCount
                    },
                    $"Saved Main/Approval Voucher '{voucher_MainSaveResult.VchrNo}' ({lineCount} line(s), Total: {totalDebit:N2})");
            }
            return voucher_MainSaveResult;
        }
        public async Task<List<SIALDirectorViewModel>> GetDirectorsByBODMeetingDate(DateTime meetingDate)
        {
            return await _dataAccess.GetDirectorsByBODMeetingDate(meetingDate);
        }
        
        public async Task<int> SaveOnlinePaymentVoucher(Online_PVModelView header, List<Online_PV_DetailsModelView> details) 
        {
            int id = await _dataAccess.ExecuteOnlinePaymentVoucherSave(header, details);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("Accounts", "Online_PV", $"#{id}", header,
                    $"Saved Online Payment Voucher #{id} ({details?.Count ?? 0} line(s))");
            }
            return id;
        }
        public async Task<string> SaveBODMeetingPaymentVoucher(VoucherViewModel voucher, BOD_Meeting_Payment_List_ViewModel BODPLVM, double chqBookNo,double SNo_DebitLine ) 
        {
            string strVchrNo = await _dataAccess.ExecuteBODMeetingPaymentVoucherSave(voucher, BODPLVM, chqBookNo, SNo_DebitLine);
            if (!string.IsNullOrWhiteSpace(strVchrNo))
            {
                decimal totalDebit = voucher.LineItems?.Sum(l => l.Debit) ?? 0;
                await _auditLog.LogCreateAsync("Accounts", "Vouchers", strVchrNo,
                    new Dictionary<string, object?> { ["VchrNo"] = strVchrNo, ["DT"] = voucher.DT, ["TotalAmount"] = totalDebit, ["Notes"] = voucher.Notes },
                    $"Posted BOD Meeting Payment Voucher '{strVchrNo}' (Total: {totalDebit:N2})");
            }
            return strVchrNo;
        }
    }
}
