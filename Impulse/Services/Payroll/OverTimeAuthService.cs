using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class OverTimeAuthService : IOverTimeAuthService
    {
        private readonly IOverTimeAuthDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public OverTimeAuthService(IOverTimeAuthDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<DepartmentListItemModel>> GetDepartmentsAsync() => _dataAccess.GetDepartmentsAsync();

        public Task<List<OverTimeAuthRowDto>> GetOverTimeAuthListAsync(string deptId, System.DateTime date) => _dataAccess.GetOverTimeAuthListAsync(deptId, date);

        public async Task<bool> SaveOverTimeAuthAsync(string deptId, System.DateTime date, List<OverTimeAuthRowDto> rows)
        {
            bool ok = await _dataAccess.SaveOverTimeAuthAsync(deptId, date, rows);
            if (ok)
            {
                await _auditLog.LogActionAsync("Payroll", "OverTimeAuth", $"{deptId}:{date:yyyy-MM-dd}", "Approve",
                    $"Saved Overtime Authorization for Dept '{deptId}' on {date:dd-MMM-yyyy} ({rows?.Count ?? 0} employee(s))");
            }
            return ok;
        }
    }
}
