using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.DAC.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class PayrollPoliciesService : IPayrollPoliciesService
    {
        private readonly IPayrollPoliciesDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public PayrollPoliciesService(IPayrollPoliciesDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public async Task<List<EmpAttCategoryModel>> GetCategoriesAsync()
        {
            return await _dac.GetCategoriesAsync();
        }

        public async Task<EmpAttCategoryModel?> GetCategoryByIdAsync(int id)
        {
            return await _dac.GetCategoryByIdAsync(id);
        }

        public async Task<bool> SaveCategoryAsync(EmpAttCategoryModel model)
        {
            bool isUpdate = model.EntryID > 0;
            EmpAttCategoryModel? before = isUpdate ? await _dac.GetCategoryByIdAsync(model.EntryID) : null;
            bool ok = await _dac.SaveCategoryAsync(model);
            if (ok)
            {
                string key = model.EntryID.ToString();
                if (isUpdate)
                {
                    await _auditLog.LogUpdateAsync("Payroll", "AttendancePolicy", key, before, model,
                        $"Updated Attendance Policy #{model.EntryID}");
                }
                else
                {
                    await _auditLog.LogCreateAsync("Payroll", "AttendancePolicy", key, model,
                        $"Created Attendance Policy #{model.EntryID}");
                }
            }
            return ok;
        }

        public async Task<bool> DeleteCategoryAsync(int id)
        {
            var before = await _dac.GetCategoryByIdAsync(id);
            bool ok = await _dac.DeleteCategoryAsync(id);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Payroll", "AttendancePolicy", id.ToString(), before ?? (object)new { EntryID = id },
                    $"Deleted Attendance Policy #{id}");
            }
            return ok;
        }
    }
}
