using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.DAC.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class PayrollSettingsService : IPayrollSettingsService
    {
        private readonly IPayrollSettingsDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public PayrollSettingsService(IPayrollSettingsDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public async Task<GeneralSettingsModel> GetSettingsByDeptAsync(string deptId)
        {
            return await _dac.GetSettingsByDeptAsync(deptId);
        }

        public async Task<bool> SaveSettingsAsync(GeneralSettingsModel model)
        {
            var before = !string.IsNullOrWhiteSpace(model.DeptID)
                ? await _dac.GetSettingsByDeptAsync(model.DeptID)
                : null;
            bool ok = await _dac.SaveSettingsAsync(model);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Payroll", "PayrollSettings", model.DeptID, before, model,
                    $"Updated Payroll Settings for Dept '{model.DeptID}'");
            }
            return ok;
        }

        public async Task<bool> UpdateAllDepartmentTimingsAsync(string enterTime, string exitTime, string lunchInTime, string lunchOutTime, string fridayBreakStart, string fridayBreakEnd, string fridayCheckOut)
        {
            bool ok = await _dac.UpdateAllDepartmentTimingsAsync(enterTime, exitTime, lunchInTime, lunchOutTime, fridayBreakStart, fridayBreakEnd, fridayCheckOut);
            if (ok)
            {
                await _auditLog.LogActionAsync("Payroll", "PayrollSettings", "ALL", "Update",
                    $"Updated All Department Timings (In: {enterTime}, Out: {exitTime})");
            }
            return ok;
        }

        public async Task<List<EmpAttCategoryModel>> GetAttendanceCategoriesAsync()
        {
            return await _dac.GetAttendanceCategoriesAsync();
        }

        public async Task<List<CategoryRuleItem>> GetCategoryRulesByIdAsync(int categoryId)
        {
            return await _dac.GetCategoryRulesByIdAsync(categoryId);
        }
    }
}
