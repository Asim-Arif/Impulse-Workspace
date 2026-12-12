using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.DAC.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;

namespace Impulse.Services.Payroll
{
    public class HolidayService : IHolidayService
    {
        private readonly IHolidayDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public HolidayService(IHolidayDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public async Task<List<HolidayModel>> GetHolidaysByYearAsync(int year)
        {
            return await _dac.GetHolidaysByYearAsync(year);
        }

        public async Task<bool> AddHolidayAsync(HolidayModel model)
        {
            bool ok = await _dac.AddHolidayAsync(model);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Payroll", "Holiday", model.DT.ToString("yyyy-MM-dd"), model,
                    $"Added Holiday on {model.DT:dd-MMM-yyyy} ({model.Description})");
            }
            return ok;
        }

        public async Task<bool> UpdateHolidayAsync(DateTime dt, string description)
        {
            bool ok = await _dac.UpdateHolidayAsync(dt, description);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Payroll", "Holiday", dt.ToString("yyyy-MM-dd"), null,
                    new { DT = dt.ToString("yyyy-MM-dd"), Description = description },
                    $"Updated Holiday on {dt:dd-MMM-yyyy} ({description})");
            }
            return ok;
        }

        public async Task<bool> DeleteHolidayAsync(DateTime dt)
        {
            bool ok = await _dac.DeleteHolidayAsync(dt);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Payroll", "Holiday", dt.ToString("yyyy-MM-dd"),
                    new { DT = dt.ToString("yyyy-MM-dd") },
                    $"Deleted Holiday on {dt:dd-MMM-yyyy}");
            }
            return ok;
        }
    }
}
