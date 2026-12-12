using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.DAC.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class HoldSalaryService : IHoldSalaryService
    {
        private readonly IHoldSalaryDataAccess _dataAccess;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public HoldSalaryService(IHoldSalaryDataAccess dataAccess, IAuditService auditService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public async Task<HoldSalarySummaryModel> GetEmployeeHoldSalaryInfoAsync(string empId, int year, int month)
        {
            if (string.IsNullOrWhiteSpace(empId))
            {
                return new HoldSalarySummaryModel();
            }

            return await _dataAccess.GetEmployeeHoldSalaryInfoAsync(empId, year, month);
        }

        public async Task<List<HoldSalaryListItemModel>> GetHoldSalariesAsync(string? deptId, int year, int month)
        {
            return await _dataAccess.GetHoldSalariesAsync(deptId, year, month);
        }

        public async Task<bool> SaveHoldSalaryAsync(HoldSalaryDto dto)
        {
            if (string.IsNullOrWhiteSpace(dto.EmpID))
            {
                throw new InvalidOperationException("Please select a valid employee.");
            }

            if (dto.HoldAmt <= 0)
            {
                throw new InvalidOperationException("Invalid hold amount. Amount must be greater than zero.");
            }

            var summary = await _dataAccess.GetEmployeeHoldSalaryInfoAsync(dto.EmpID, dto.Year, dto.Month);

            if (dto.HoldAmt > summary.AvailableBalance)
            {
                throw new InvalidOperationException($"Hold amount ({dto.HoldAmt:N0}) cannot be more than the available salary balance ({summary.AvailableBalance:N0}).");
            }

            string userName = _auditService.GetCurrentUserName();
            string machineName = _auditService.GetClientIpAddress();

            bool ok = await _dataAccess.SaveHoldSalaryAsync(dto, userName, machineName);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Payroll", "HoldSalary", $"{dto.EmpID}:{dto.Year}-{dto.Month:D2}", dto,
                    $"Held Salary for '{dto.EmpID}' ({dto.Year}-{dto.Month:D2}, Amount: {dto.HoldAmt:N2})");
            }
            return ok;
        }

        public async Task<bool> DeleteHoldSalaryAsync(int entryId)
        {
            bool ok = await _dataAccess.DeleteHoldSalaryAsync(entryId);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Payroll", "HoldSalary", entryId.ToString(), new { EntryID = entryId },
                    $"Deleted Hold Salary Entry #{entryId}");
            }
            return ok;
        }
    }
}
