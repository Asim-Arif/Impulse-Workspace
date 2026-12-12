using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class EmployeeLeaveService : IEmployeeLeaveService
    {
        private readonly IEmployeeLeaveDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public EmployeeLeaveService(IEmployeeLeaveDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public Task<LeaveBalanceMatrixDto> GetLeaveBalancesAsync(string empId, DateTime date)
            => _dac.GetLeaveBalancesAsync(empId, date);

        public Task<List<UserLookupModel>> GetUsersAsync()
            => _dac.GetUsersAsync();

        public Task<bool> IsProbationAsync(string empId, DateTime date)
            => _dac.IsProbationAsync(empId, date);

        public Task<bool> HasExistingAttendanceAsync(string empId, DateTime fromDate, DateTime toDate)
            => _dac.HasExistingAttendanceAsync(empId, fromDate, toDate);

        public async Task<bool> SaveEmployeeLeaveAsync(EmployeeLeaveInputDto input)
        {
            bool ok = await _dac.SaveEmployeeLeaveAsync(input);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Payroll", "EmployeeLeave", $"{input.EmpID}:{input.FromDate:yyyy-MM-dd}", input,
                    $"Recorded {(input.IsAbsent ? "Absent" : input.LeaveTypeName)} for '{input.EmpID}' ({input.FromDate:dd-MMM-yyyy} to {input.ToDate:dd-MMM-yyyy})");
            }
            return ok;
        }

        public Task ExecutePrintEmpLeaveBalancesAsync(DateTime date)
            => _dac.ExecutePrintEmpLeaveBalancesAsync(date);
    }
}
