using DataAccessLibrary.Models.ViewModels.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace DataAccessLibrary.Interface.Setup
{
    public interface IScheduledWhatsAppAlertDataAccess
    {
        Task<List<ScheduledWhatsAppAlertConfig>> GetAllConfigsAsync();
        Task<ScheduledWhatsAppAlertConfig?> GetConfigByKeyAsync(string alertKey);
        Task UpdateConfigAsync(ScheduledWhatsAppAlertConfig config);
        Task MarkRunStatusAsync(string alertKey, DateTime? lastSentDate, string statusMessage);
        Task LogRunAsync(ScheduledWhatsAppAlertLogEntry entry);
        Task<List<ScheduledWhatsAppAlertLogEntry>> GetRecentLogsAsync(int top = 50);

        Task<string> GetCompanyNameAsync();
        Task<AlertSmtpConfig?> GetActiveSmtpConfigAsync();
        Task<int> GetReportRecordCountAsync(string alertKey, DateTime reportDate);
        Task ExecuteAbsentListSpAsync(DateTime reportDate);
        Task<List<int>> GetFinalizedDispatchIdsAsync(DateTime reportDate);
        Task<AlertTablePayload> BuildSqlReportTableAsync(string alertKey, DateTime reportDate);
    }
}
