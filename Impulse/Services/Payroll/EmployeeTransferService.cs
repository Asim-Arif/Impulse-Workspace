using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class EmployeeTransferService : IEmployeeTransferService
    {
        private readonly IEmployeeTransferDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public EmployeeTransferService(IEmployeeTransferDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<DepartmentListItemModel>> GetSourceDepartmentsAsync() => _dataAccess.GetSourceDepartmentsAsync();

        public Task<List<DepartmentListItemModel>> GetTargetDepartmentsAsync(string sourceDeptId) => _dataAccess.GetTargetDepartmentsAsync(sourceDeptId);

        public Task<List<EmployeeListItemModel>> GetEmployeesByDepartmentAsync(string deptId) => _dataAccess.GetEmployeesByDepartmentAsync(deptId);

        public async Task<bool> SaveTransferAsync(EmployeeTransferDto dto)
        {
            bool ok = await _dataAccess.SaveTransferAsync(dto);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Payroll", "EmployeeTransfer", dto.EmpID,
                    new { DeptID = dto.TransferFromDeptID },
                    new { DeptID = dto.TransferToDeptID, TransferDT = dto.TransferDT, Description = dto.EntryDescription },
                    $"Transferred Employee '{dto.EmpID}' from Dept '{dto.TransferFromDeptID}' to '{dto.TransferToDeptID}'");
            }
            return ok;
        }

        public Task<List<EmployeeTransferHistoryRow>> GetRecentTransfersAsync() => _dataAccess.GetRecentTransfersAsync();
    }
}
