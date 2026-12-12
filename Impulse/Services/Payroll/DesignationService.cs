using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.DAC.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class DesignationService : IDesignationService
    {
        private readonly IDesignationDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public DesignationService(IDesignationDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public async Task<List<DesignationModel>> GetDesignationsAsync()
        {
            return await _dac.GetDesignationsAsync();
        }

        public async Task<DesignationModel?> GetDesignationByIdAsync(int entryId)
        {
            return await _dac.GetDesignationByIdAsync(entryId);
        }

        public async Task<bool> SaveDesignationAsync(DesignationModel model)
        {
            bool isUpdate = model.EntryID > 0;
            DesignationModel? before = isUpdate ? await _dac.GetDesignationByIdAsync(model.EntryID) : null;
            bool ok = await _dac.SaveDesignationAsync(model);
            if (ok)
            {
                string key = model.EntryID > 0 ? model.EntryID.ToString() : model.Designation;
                if (isUpdate)
                {
                    await _auditLog.LogUpdateAsync("Payroll", "Designation", key, before, model,
                        $"Updated Designation '{model.Designation}'");
                }
                else
                {
                    await _auditLog.LogCreateAsync("Payroll", "Designation", key, model,
                        $"Created Designation '{model.Designation}'");
                }
            }
            return ok;
        }

        public async Task<bool> DeleteDesignationAsync(int entryId)
        {
            var before = await _dac.GetDesignationByIdAsync(entryId);
            bool ok = await _dac.DeleteDesignationAsync(entryId);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Payroll", "Designation", entryId.ToString(), before ?? (object)new { EntryID = entryId },
                    $"Deleted Designation '{before?.Designation ?? entryId.ToString()}'");
            }
            return ok;
        }
    }
}
