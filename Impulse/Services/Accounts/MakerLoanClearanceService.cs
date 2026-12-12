using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models.ViewModels.Accounts;
using Impulse.Services;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Accounts
{
    public class MakerLoanClearanceService : IMakerLoanClearanceService
    {
        private readonly IMakerLoanClearanceDataAccess _dataAccess;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public MakerLoanClearanceService(
            IMakerLoanClearanceDataAccess dataAccess,
            IAuditService auditService,
            IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<List<MakerAccountModel>> GetMakerAccountsAsync()
        {
            return _dataAccess.GetMakerAccountsAsync();
        }

        public Task<MakerLoanBalanceModel> GetMakerBalancesAsync(string accNo)
        {
            return _dataAccess.GetMakerBalancesAsync(accNo);
        }

        public async Task SaveClearanceAsync(MakerLoanClearanceDto dto)
        {
            if (string.IsNullOrWhiteSpace(dto.AccNo))
                throw new InvalidOperationException("Please select a valid Maker account.");

            if (dto.LTToClear <= 0 && dto.STToClear <= 0)
                throw new InvalidOperationException("Please enter a valid Long Term or Short Term clearance amount.");

            string userName = _auditService.GetCurrentUserName();
            string machineName = _auditService.GetClientIpAddress();

            await _dataAccess.SaveClearanceAsync(dto, userName, machineName);
            await _auditLog.LogCreateAsync("Accounts", "MakerLoanClearance", dto.AccNo, dto,
                $"Maker Loan Clearance for {dto.AccNo} (LT: {dto.LTToClear:N2}, ST: {dto.STToClear:N2})");
        }

        public async Task UpdateLTDeductionAmountAsync(string accNo, decimal newDAmount)
        {
            if (string.IsNullOrWhiteSpace(accNo))
                throw new InvalidOperationException("Please select a valid Maker account.");

            if (newDAmount < 0)
                throw new InvalidOperationException("Deduction amount cannot be negative.");

            await _dataAccess.UpdateLTDeductionAmountAsync(accNo, newDAmount);
            await _auditLog.LogActionAsync("Accounts", "MakerAdvances", accNo, "Update",
                $"Updated LT Deduction Amount for {accNo} to {newDAmount:N2}",
                null,
                new Dictionary<string, object?> { ["AccNo"] = accNo, ["DAmount"] = newDAmount });
        }
    }
}
