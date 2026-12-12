using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class SalaryHistoryService : ISalaryHistoryService
    {
        private readonly ISalaryHistoryDataAccess _dataAccess;
        private readonly IDBHelperService _dbHelperService;
        private readonly IAuditLogService _auditLog;

        public SalaryHistoryService(ISalaryHistoryDataAccess dataAccess, IDBHelperService dbHelperService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _dbHelperService = dbHelperService;
            _auditLog = auditLog;
        }

        public Task<List<DepartmentListItemModel>> GetDepartmentsAsync() => _dataAccess.GetDepartmentsAsync();

        public Task<List<EmployeeListItemModel>> GetEmployeesAsync(string deptId) => _dataAccess.GetEmployeesAsync(deptId);

        public Task<List<SalaryHistoryRowModel>> GetSalaryHistoryAsync(SalaryHistoryFilterModel filter) => _dataAccess.GetSalaryHistoryAsync(filter);

        public async Task<bool> SaveSalaryChangeAsync(ChangeSalaryRequestModel request)
        {
            bool ok = await _dataAccess.SaveSalaryChangeAsync(request);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Payroll", "SalaryHistory", $"{request.EmpID}:{request.EffectiveDate:yyyy-MM-dd}", request,
                    $"Updated Salary for '{request.EmpID}' to {request.NewSalary:N0} (Effective {request.EffectiveDate:dd-MMM-yyyy})");
            }
            return ok;
        }

        public Task PrepareAbsentListReportProcAsync(System.DateTime fromDate, System.DateTime toDate) => _dataAccess.PrepareAbsentListReportProcAsync(fromDate, toDate);

        public Task<string> GetCompanyNameAsync() => _dbHelperService.getGeneralDataValueAsync("Company");
    }
}
