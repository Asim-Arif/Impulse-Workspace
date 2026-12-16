using DataAccessLibrary.Models.ViewModels.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Setup
{
    public interface IScheduledWhatsAppAlertService
    {
        Task<List<ScheduledWhatsAppAlertConfig>> GetAllConfigsAsync();
        Task SaveConfigAsync(ScheduledWhatsAppAlertConfig config);
        Task<List<ScheduledWhatsAppAlertLogEntry>> GetRecentLogsAsync(int top = 50);
        Task<AlertDispatchResult> DispatchAlertAsync(string alertKey, DateTime? reportDate = null, string triggeredBy = "Manual", bool ignoreSkipIfEmpty = false);
        Task CheckAndDispatchDueAlertsAsync();
    }
}
