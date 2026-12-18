using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class DepartmentService : IDepartmentService
    {
        private readonly IDepartmentDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public DepartmentService(IDepartmentDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public async Task<List<DepartmentModel>> GetDepartmentsListAsync(bool showInactive)
        {
            return await _dataAccess.GetDepartmentsListAsync(showInactive);
        }

        public async Task<DepartmentModel?> GetDepartmentByIdAsync(string deptId)
        {
            return await _dataAccess.GetDepartmentByIdAsync(deptId);
        }

        public async Task SaveDepartmentAsync(DepartmentModel department, bool isAdd)
        {
            DepartmentModel? before = !isAdd && !string.IsNullOrWhiteSpace(department.DeptID)
                ? await _dataAccess.GetDepartmentByIdAsync(department.DeptID)
                : null;
            await _dataAccess.SaveDepartmentAsync(department, isAdd);
            if (isAdd)
            {
                await _auditLog.LogCreateAsync("Payroll", "Department", department.DeptID, department,
                    $"Created Department '{department.DeptID}' ({department.Name})");
            }
            else
            {
                await _auditLog.LogUpdateAsync("Payroll", "Department", department.DeptID, before, department,
                    $"Updated Department '{department.DeptID}' ({department.Name})");
            }
        }

        public async Task<string> GetNextDeptIdAsync()
        {
            return await _dataAccess.GetNextDeptIdAsync();
        }

        public async Task SetDepartmentActiveStateAsync(string deptId, bool active)
        {
            await _dataAccess.SetDepartmentActiveStateAsync(deptId, active);
            await _auditLog.LogUpdateAsync("Payroll", "Department", deptId,
                new { Active = !active },
                new { Active = active },
                $"{(active ? "Activated" : "Deactivated")} Department '{deptId}'");
        }

        public async Task UpdateDepartmentSortIndexAsync(string deptId, int? sortIndex)
        {
            DepartmentModel? before = await _dataAccess.GetDepartmentByIdAsync(deptId);
            await _dataAccess.UpdateDepartmentSortIndexAsync(deptId, sortIndex);
            await _auditLog.LogUpdateAsync("Payroll", "Department", deptId,
                new { Department_Sort_Index = before?.Department_Sort_Index },
                new { Department_Sort_Index = sortIndex },
                $"Updated Sort Index for Department '{deptId}' to {(sortIndex.HasValue ? sortIndex.Value.ToString() : "None")}");
        }
    }
}
