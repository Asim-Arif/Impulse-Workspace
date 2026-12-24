using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class ShortTermSheetService : IShortTermSheetService
    {
        private readonly IShortTermSheetDataAccess _dataAccess;
        private readonly IVoucherService _voucherService;
        private readonly IDBHelperService _dbHelperService;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public ShortTermSheetService(
            IShortTermSheetDataAccess dataAccess,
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

        public Task<List<ShortTermSheetItemViewModel>> GetShortTermSheetDataAsync(DateTime date, string deptId)
        {
            return _dataAccess.GetShortTermSheetDataAsync(date, deptId);
        }

        public Task SaveShortTermSheetEntriesAsync(DateTime date, IEnumerable<ShortTermSheetSaveDto> items)
        {
            return _dataAccess.SaveShortTermSheetEntriesAsync(date, items);
        }

        public Task<ShortTermPostingStatusModel> GetPostingStatusAsync(DateTime date, string deptId)
        {
            return _dataAccess.GetPostingStatusAsync(date, deptId);
        }

        public async Task<string> PostVouchersAndAdvancesAsync(ShortTermPostingDto dto)
        {
            if (!string.Equals(dto.DeptID, "0", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Please select '< All Departments >' to post vouchers and advances.");
            }

            var approvedItems = dto.Items.Where(x => x.Approved > 0).ToList();
            if (!approvedItems.Any())
            {
                throw new InvalidOperationException("No approved advance entries available to post.");
            }

            decimal totalAmount = approvedItems.Sum(x => x.Approved);
            var postingDate = dto.PostingDate == default ? DateTime.Today : dto.PostingDate.Date;

            string empSTAccNo = await _dbHelperService.getSingleStringValue(
                "DataValue", "GeneralData", "WHERE DataName = 'EmpShortTermAccNo'");

            if (string.IsNullOrWhiteSpace(empSTAccNo))
            {
                throw new InvalidOperationException(
                    "Employee Short-Term Loan Account (EmpShortTermAccNo) is not configured in General Data. " +
                    "Please contact your system administrator.");
            }

            string userName = _auditService.GetCurrentUserName();
            string machineName = _auditService.GetClientIpAddress();
            string deptLabel = string.IsNullOrWhiteSpace(dto.DeptID) || dto.DeptID == "0"
                ? "All Depts"
                : $"Dept: {dto.DeptID}";
            string description = $"Advance Salary Short Term — {deptLabel} Month: {dto.Date:MMM yyyy}";

            VoucherViewModel? voucher = null;

            if (!dto.DontPostVoucher)
            {
                if (string.IsNullOrWhiteSpace(dto.PaymentAccNo))
                {
                    throw new InvalidOperationException("Please select a valid payment account.");
                }

                string vchrType = dto.PaymentMode == ShortTermPostingMode.Cash ? "CPV"
                                : dto.PaymentMode == ShortTermPostingMode.Bank ? "BPV" : "JV";

                string previewVchrNo = await _voucherService.GetNextVchrNo(postingDate, vchrType);

                voucher = new VoucherViewModel
                {
                    VchrNo = previewVchrNo,
                    DT = postingDate,
                    UserName = userName,
                    MachineName = machineName,
                    Notes = description,
                    LineItems = new List<VoucherLineItemViewModel>
                    {
                        new VoucherLineItemViewModel
                        {
                            AccNo = empSTAccNo,
                            Description = description,
                            Debit = totalAmount,
                            Credit = 0
                        },
                        new VoucherLineItemViewModel
                        {
                            AccNo = dto.PaymentAccNo,
                            Description = description,
                            Debit = 0,
                            Credit = totalAmount
                        }
                    }
                };

                if (dto.PaymentMode == ShortTermPostingMode.Bank)
                {
                    int.TryParse(dto.BankId, out int bankIdVal);
                    voucher.ChequeDetails = new ChequeViewModel
                    {
                        CDate = dto.ChequeDate,
                        AccNo = dto.PaymentAccNo,
                        BankAccNo = dto.PaymentAccNo,
                        BankID = bankIdVal,
                        ChequeNo = dto.ChequeNo,
                        chequeType = dto.ChequeType ?? "Open",
                        ChequeDate = dto.ChequeDate,
                        Amount = totalAmount,
                        Description = description,
                        Payment = true,
                        Posted = false,
                        Bounced = false
                    };
                }
            }

            string postedVchrNo = await _dataAccess.SavePostingRecordAtomicAsync(
                dto.Date,
                postingDate,
                dto.DeptID,
                voucher,
                dto.ChequeNo,
                dto.ChequeDate,
                (int)dto.PaymentMode,
                userName,
                machineName,
                approvedItems);

            if (!string.IsNullOrWhiteSpace(postedVchrNo) && voucher != null)
            {
                await _auditLog.LogCreateAsync("Accounts", "Vouchers", postedVchrNo,
                    new Dictionary<string, object?>
                    {
                        ["VchrNo"] = postedVchrNo,
                        ["DT"] = postingDate,
                        ["TotalAmount"] = totalAmount,
                        ["LineCount"] = voucher.LineItems.Count,
                        ["Notes"] = description,
                        ["ChequeNo"] = voucher.ChequeDetails?.ChequeNo
                    },
                    $"Posted Voucher '{postedVchrNo}' ({voucher.LineItems.Count} line(s), Total: {totalAmount:N2})");
            }

            await _auditLog.LogCreateAsync("Payroll", "Employees_ST_Sheet_Posting",
                $"{dto.Date:yyyy-MM}|{dto.DeptID}",
                new Dictionary<string, object?>
                {
                    ["SheetMonth"] = $"{dto.Date:yyyy-MM}",
                    ["PostingDate"] = postingDate,
                    ["DeptID"] = dto.DeptID,
                    ["PaymentMode"] = dto.PaymentMode.ToString(),
                    ["VoucherNo"] = postedVchrNo,
                    ["EmployeeCount"] = approvedItems.Count,
                    ["TotalAmount"] = totalAmount
                },
                $"Posted Short Term Sheet ({deptLabel}, {dto.Date:MMM yyyy}): {approvedItems.Count} employee(s), Total: {totalAmount:N2}" +
                (string.IsNullOrWhiteSpace(postedVchrNo) ? " (No Voucher)" : $", Voucher: {postedVchrNo}"));

            return postedVchrNo;
        }
    }
}

