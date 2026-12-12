using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class GatePassService : IGatePassService
    {
        private readonly IGatePassDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public GatePassService(IGatePassDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public Task<List<GatePassRowModel>> GetGatePassListAsync(string deptId, DateTime date)
            => _dac.GetGatePassListAsync(deptId, date);

        public async Task<bool> SaveGatePassesAsync(GatePassSaveDto input)
        {
            bool ok = await _dac.SaveGatePassesAsync(input);
            if (ok)
            {
                await _auditLog.LogActionAsync("Payroll", "GatePass", input.Date.ToString("yyyy-MM-dd"), "Update",
                    $"Saved Gate Passes for {input.Date:dd-MMM-yyyy} ({input.Rows?.Count ?? 0} employee(s))");
            }
            return ok;
        }
    }
}
