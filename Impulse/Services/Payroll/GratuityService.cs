using System.Threading.Tasks;
using DataAccessLibrary.DAC.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class GratuityService : IGratuityService
    {
        private readonly IGratuityDataAccess _dac;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public GratuityService(IGratuityDataAccess dac, IAuditService auditService, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public async Task<GratuitySheetModel> GetGratuitySheetAsync(int year, string? deptId)
        {
            return await _dac.GetGratuitySheetAsync(year, deptId);
        }

        public async Task<bool> SaveGratuitySheetAsync(SaveGratuityDto dto)
        {
            if (string.IsNullOrWhiteSpace(dto.UserName))
            {
                dto.UserName = _auditService.GetCurrentUserName();
            }
            if (string.IsNullOrWhiteSpace(dto.MachineName))
            {
                dto.MachineName = System.Environment.MachineName;
            }

            bool ok = await _dac.SaveGratuitySheetAsync(dto);
            if (ok)
            {
                await _auditLog.LogActionAsync("Payroll", "GratuitySheet", dto.Year.ToString(), "Update",
                    $"Saved Gratuity Sheet for year {dto.Year} ({dto.Rows?.Count ?? 0} employee(s))");
            }
            return ok;
        }
    }
}
