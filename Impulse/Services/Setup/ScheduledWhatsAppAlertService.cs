using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.ViewModels.Setup;
using Impulse.Configurations;
using Impulse.Constants;
using Impulse.Services.IntraOffice;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Mail;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace Impulse.Services.Setup
{
    public class ScheduledWhatsAppAlertService : IScheduledWhatsAppAlertService
    {
        private readonly IScheduledWhatsAppAlertDataAccess _dataAccess;
        private readonly AppSettings _appSettings;
        private readonly IConfiguration _configuration;
        private readonly IAuditLogService _auditLog;
        private readonly IEmailEncryptionService _emailEncryption;
        private readonly ILogger<ScheduledWhatsAppAlertService> _logger;

        public ScheduledWhatsAppAlertService(
            IScheduledWhatsAppAlertDataAccess dataAccess,
            AppSettings appSettings,
            IConfiguration configuration,
            IAuditLogService auditLog,
            IEmailEncryptionService emailEncryption,
            ILogger<ScheduledWhatsAppAlertService> logger)
        {
            _dataAccess = dataAccess;
            _appSettings = appSettings;
            _configuration = configuration;
            _auditLog = auditLog;
            _emailEncryption = emailEncryption;
            _logger = logger;
        }

        public Task<List<ScheduledWhatsAppAlertConfig>> GetAllConfigsAsync()
            => _dataAccess.GetAllConfigsAsync();

        public async Task SaveConfigAsync(ScheduledWhatsAppAlertConfig config)
        {
            var before = await _dataAccess.GetConfigByKeyAsync(config.AlertKey);
            await _dataAccess.UpdateConfigAsync(config);
            await _auditLog.LogUpdateAsync(
                "Setup",
                "ScheduledReportAlert",
                config.AlertKey,
                before,
                config,
                $"Updated scheduled alert '{config.AlertName}' (Enabled={config.Enabled}, Channel={config.DeliveryChannel}, Time={config.ScheduleTime})");
        }

        public Task<List<ScheduledWhatsAppAlertLogEntry>> GetRecentLogsAsync(int top = 50)
            => _dataAccess.GetRecentLogsAsync(top);

        public async Task CheckAndDispatchDueAlertsAsync()
        {
            var configs = await _dataAccess.GetAllConfigsAsync();
            var now = DateTime.Now;

            foreach (var cfg in configs)
            {
                if (!cfg.Enabled) continue;
                if (cfg.SkipSunday && now.DayOfWeek == DayOfWeek.Sunday) continue;
                if (cfg.LastSentDate.HasValue && cfg.LastSentDate.Value.Date >= now.Date) continue;

                var channel = NormalizeChannel(cfg.DeliveryChannel);
                bool sendWhatsApp = channel == "WhatsApp" || channel == "Both";
                bool sendEmail = channel == "Email" || channel == "Both";

                var waRecipients = sendWhatsApp ? ParseRecipients(cfg.Recipients) : new List<string>();
                var emailRecipients = sendEmail ? ParseRecipients(cfg.EmailRecipients) : new List<string>();
                if (!waRecipients.Any() && !emailRecipients.Any()) continue;

                if (!TimeSpan.TryParseExact(cfg.ScheduleTime?.Trim(), @"hh\:mm", CultureInfo.InvariantCulture, out var targetTime) &&
                    !TimeSpan.TryParse(cfg.ScheduleTime?.Trim(), out targetTime))
                {
                    targetTime = new TimeSpan(18, 0, 0);
                }

                if (now.TimeOfDay < targetTime) continue;

                try
                {
                    _logger.LogInformation("Dispatching scheduled alert {Key} ({Name}) via {Channel}...", cfg.AlertKey, cfg.AlertName, channel);
                    await DispatchAlertAsync(cfg.AlertKey, now.Date, "Scheduler", ignoreSkipIfEmpty: false);
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error dispatching scheduled alert {Key}.", cfg.AlertKey);
                }
            }
        }

        public async Task<AlertDispatchResult> DispatchAlertAsync(
            string alertKey,
            DateTime? reportDate = null,
            string triggeredBy = "Manual",
            bool ignoreSkipIfEmpty = false)
        {
            var dt = (reportDate ?? DateTime.Today).Date;
            var cfg = await _dataAccess.GetConfigByKeyAsync(alertKey);
            if (cfg == null)
            {
                return new AlertDispatchResult
                {
                    AlertKey = alertKey,
                    Status = "Failed",
                    Message = $"Alert '{alertKey}' not found."
                };
            }

            var channel = NormalizeChannel(cfg.DeliveryChannel);
            bool sendWhatsApp = channel == "WhatsApp" || channel == "Both";
            bool sendEmail = channel == "Email" || channel == "Both";

            var waRecipients = sendWhatsApp ? ParseRecipients(cfg.Recipients) : new List<string>();
            var emailRecipients = sendEmail ? ParseRecipients(cfg.EmailRecipients) : new List<string>();
            int totalTargets = waRecipients.Count + emailRecipients.Count;

            if (totalTargets == 0)
            {
                var msg = $"No recipients configured for channel '{channel}'.";
                await RecordRunAsync(cfg, triggeredBy, 0, 0, "Failed", msg, markSentDate: false, dt);
                return new AlertDispatchResult { AlertKey = cfg.AlertKey, AlertName = cfg.AlertName, Status = "Failed", Message = msg };
            }

            var companyName = await _dataAccess.GetCompanyNameAsync();
            var tempFiles = new List<string>();

            try
            {
                if (string.Equals(cfg.DeliveryFormat, "HTMLCard", StringComparison.OrdinalIgnoreCase))
                {
                    var table = await _dataAccess.BuildSqlReportTableAsync(cfg.AlertKey, dt);
                    if (!table.Rows.Any() && cfg.SkipIfEmpty && !ignoreSkipIfEmpty)
                    {
                        var skipMsg = $"No records found for {dt:dd-MMM-yyyy}; skipped.";
                        await RecordRunAsync(cfg, triggeredBy, totalTargets, 0, "SkippedEmpty", skipMsg, markSentDate: triggeredBy == "Scheduler", dt);
                        return new AlertDispatchResult { AlertKey = cfg.AlertKey, AlertName = cfg.AlertName, Status = "SkippedEmpty", RecipientsCount = totalTargets, Message = skipMsg };
                    }

                    var html = BuildHtmlCard(companyName, table);
                    var caption = $"*{cfg.AlertName}* — {companyName}\n{table.Subtitle}\n{table.FooterSummary}";
                    var fallbackText = BuildPlainTextSummary(companyName, table);

                    int waSuccess = 0;
                    foreach (var phone in waRecipients)
                    {
                        if (await PostWhatsAppHtmlCardAsync(phone, html, caption, fallbackText))
                            waSuccess++;
                    }

                    int emailSuccess = 0;
                    string? emailError = null;
                    if (emailRecipients.Any())
                    {
                        var (sent, err) = await SendEmailAsync(emailRecipients, $"{cfg.AlertName} — {dt:dd-MMM-yyyy}", html, isBodyHtml: true, attachments: null);
                        emailSuccess = sent;
                        emailError = err;
                    }

                    int totalSuccess = waSuccess + emailSuccess;
                    string status = totalSuccess == totalTargets ? "Sent" : (totalSuccess > 0 ? "Partial" : "Failed");
                    var parts = new List<string>();
                    if (waRecipients.Any()) parts.Add($"WA {waSuccess}/{waRecipients.Count}");
                    if (emailRecipients.Any()) parts.Add($"Email {emailSuccess}/{emailRecipients.Count}");
                    if (!string.IsNullOrWhiteSpace(emailError)) parts.Add($"EmailErr: {emailError}");
                    string details = $"{string.Join(" | ", parts)} ({table.Rows.Count} rows).";

                    await RecordRunAsync(cfg, triggeredBy, totalTargets, totalSuccess, status, details, markSentDate: totalSuccess > 0, dt);

                    return new AlertDispatchResult
                    {
                        AlertKey = cfg.AlertKey,
                        AlertName = cfg.AlertName,
                        Status = status,
                        RecipientsCount = totalTargets,
                        SuccessCount = totalSuccess,
                        Message = details
                    };
                }
                else
                {
                    // PDF Crystal Report delivery via AWM Reports API
                    if (cfg.SkipIfEmpty && !ignoreSkipIfEmpty)
                    {
                        int count = await _dataAccess.GetReportRecordCountAsync(cfg.AlertKey, dt);
                        if (count == 0)
                        {
                            var skipMsg = $"No records found for {dt:dd-MMM-yyyy}; skipped.";
                            await RecordRunAsync(cfg, triggeredBy, totalTargets, 0, "SkippedEmpty", skipMsg, markSentDate: triggeredBy == "Scheduler", dt);
                            return new AlertDispatchResult { AlertKey = cfg.AlertKey, AlertName = cfg.AlertName, Status = "SkippedEmpty", RecipientsCount = totalTargets, Message = skipMsg };
                        }
                    }

                    var reportRequests = await BuildCrystalReportRequestsAsync(cfg.AlertKey, dt);
                    if (!reportRequests.Any())
                    {
                        var skipMsg = $"No matching report items for {dt:dd-MMM-yyyy}.";
                        await RecordRunAsync(cfg, triggeredBy, totalTargets, 0, "SkippedEmpty", skipMsg, markSentDate: triggeredBy == "Scheduler", dt);
                        return new AlertDispatchResult { AlertKey = cfg.AlertKey, AlertName = cfg.AlertName, Status = "SkippedEmpty", RecipientsCount = totalTargets, Message = skipMsg };
                    }

                    string tempDir = Path.Combine(Path.GetTempPath(), "ImpulseScheduledAlerts");
                    Directory.CreateDirectory(tempDir);

                    foreach (var (fileName, req) in reportRequests)
                    {
                        var pdfBytes = await RenderCrystalReportPdfAsync(req);
                        if (pdfBytes != null && pdfBytes.Length > 0)
                        {
                            string fullPath = Path.Combine(tempDir, $"{fileName}_{dt:dd-MMM-yyyy}.pdf");
                            if (File.Exists(fullPath))
                            {
                                fullPath = Path.Combine(tempDir, $"{fileName}_{dt:dd-MMM-yyyy}_{DateTime.Now:HHmmss}.pdf");
                            }
                            await File.WriteAllBytesAsync(fullPath, pdfBytes);
                            tempFiles.Add(fullPath);
                        }
                    }

                    if (!tempFiles.Any())
                    {
                        var errMsg = "Failed to generate PDF from Reports API.";
                        await RecordRunAsync(cfg, triggeredBy, totalTargets, 0, "Failed", errMsg, markSentDate: false, dt);
                        return new AlertDispatchResult { AlertKey = cfg.AlertKey, AlertName = cfg.AlertName, Status = "Failed", RecipientsCount = totalTargets, Message = errMsg };
                    }

                    string caption = $"*{cfg.AlertName}*\n{companyName} — {dt:dd-MMM-yyyy}";
                    int waSuccess = 0;
                    foreach (var phone in waRecipients)
                    {
                        if (await PostWhatsAppWithAttachmentsAsync(phone, caption, tempFiles))
                            waSuccess++;
                    }

                    int emailSuccess = 0;
                    string? emailError = null;
                    if (emailRecipients.Any())
                    {
                        string emailBody = $"<div style='font-family:Calibri,Segoe UI,sans-serif;font-size:14px;color:#1f2937;'>"
                            + $"<p>Please find attached <strong>{WebUtility.HtmlEncode(cfg.AlertName)}</strong> for <strong>{dt:dd-MMM-yyyy}</strong>.</p>"
                            + $"<p style='color:#6b7280;font-size:12px;'>Sent automatically by {WebUtility.HtmlEncode(companyName)} — Impulse ERP</p></div>";
                        var (sent, err) = await SendEmailAsync(emailRecipients, $"{cfg.AlertName} — {dt:dd-MMM-yyyy}", emailBody, isBodyHtml: true, attachments: tempFiles);
                        emailSuccess = sent;
                        emailError = err;
                    }

                    int totalSuccess = waSuccess + emailSuccess;
                    string status = totalSuccess == totalTargets ? "Sent" : (totalSuccess > 0 ? "Partial" : "Failed");
                    var parts = new List<string>();
                    if (waRecipients.Any()) parts.Add($"WA {waSuccess}/{waRecipients.Count}");
                    if (emailRecipients.Any()) parts.Add($"Email {emailSuccess}/{emailRecipients.Count}");
                    if (!string.IsNullOrWhiteSpace(emailError)) parts.Add($"EmailErr: {emailError}");
                    string details = $"{tempFiles.Count} PDF(s) — {string.Join(" | ", parts)}.";

                    await RecordRunAsync(cfg, triggeredBy, totalTargets, totalSuccess, status, details, markSentDate: totalSuccess > 0, dt);

                    return new AlertDispatchResult
                    {
                        AlertKey = cfg.AlertKey,
                        AlertName = cfg.AlertName,
                        Status = status,
                        RecipientsCount = totalTargets,
                        SuccessCount = totalSuccess,
                        Message = details
                    };
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "DispatchAlertAsync failed for {AlertKey}", alertKey);
                await RecordRunAsync(cfg, triggeredBy, totalTargets, 0, "Failed", ex.Message, markSentDate: false, dt);
                return new AlertDispatchResult
                {
                    AlertKey = cfg.AlertKey,
                    AlertName = cfg.AlertName,
                    Status = "Failed",
                    RecipientsCount = totalTargets,
                    Message = ex.Message
                };
            }
            finally
            {
                foreach (var f in tempFiles)
                {
                    try { if (File.Exists(f)) File.Delete(f); } catch { }
                }
            }
        }

        private async Task<List<(string FilePrefix, ReportRequest Request)>> BuildCrystalReportRequestsAsync(string alertKey, DateTime dt)
        {
            var list = new List<(string, ReportRequest)>();
            string crDate = $"Date({dt.Year}, {dt.Month}, {dt.Day})";
            string dtLabel = dt.ToString("dd-MMM-yyyy");

            switch (alertKey)
            {
                case "BANK_VOUCHER":
                    list.Add(("Bank_Vouchers", new ReportRequest
                    {
                        ReportName = "VoucherList.rpt",
                        SelectionFormula = $"{{VLedger.VDate}} = {crDate} and LEFT({{VLedger.VchrNo}}, 3) = 'BPV'",
                        FormulaValues = new Dictionary<string, object> { { "FromTo", $"'{dtLabel}'" } }
                    }));
                    break;

                case "DAILY_CASH_BOOK":
                    list.Add(("Daily_Cash_Book", new ReportRequest
                    {
                        ReportName = "CashBookReport.rpt",
                        Parameters = new Dictionary<string, object>
                        {
                            { "@DTFrom", dt },
                            { "@DTTo", dt }
                        },
                        FormulaValues = new Dictionary<string, object> { { "FromTo", $"'{dtLabel}'" } }
                    }));
                    break;

                case "NEW_PO":
                    list.Add(("New_Master_POs", new ReportRequest
                    {
                        ReportName = "IssuanceList.rpt",
                        SelectionFormula = $"{{VVendIssued.MasterPONo}} <> '' and {{VVendIssued.DT}} = {crDate}"
                    }));
                    break;

                case "DAILY_MASTER_RECEIVING":
                    list.Add(("Daily_Master_Receiving", new ReportRequest
                    {
                        ReportName = "ReceivingList.rpt",
                        SelectionFormula = $"{{VVendReceivingList.MasterPONo}} <> '' and {{VVendReceivingList.DT}} = {crDate}",
                        FormulaValues = new Dictionary<string, object>
                        {
                            { "Filters", "'Master PO Only'" },
                            { "DateRange", $"'{dtLabel} to {dtLabel}'" }
                        }
                    }));
                    break;

                case "DAILY_ATTENDANCE_LATE":
                    list.Add(("Late_Coming_Report", new ReportRequest
                    {
                        ReportName = @"Payroll\LateAttReportDeptwise.rpt",
                        SelectionFormula = $"{{AttendanceSheet.DT}} = {crDate}"
                    }));
                    try
                    {
                        await _dataAccess.ExecuteAbsentListSpAsync(dt);
                        list.Add(("Absent_Summary_Report", new ReportRequest
                        {
                            ReportName = @"Payroll\rptEmpAbsentSheetSummary.rpt",
                            SelectionFormula = string.Empty
                        }));
                    }
                    catch (Exception ex)
                    {
                        _logger.LogWarning(ex, "SP_PrintEmpAbsentList failed; continuing with Late Coming report.");
                    }
                    break;

                case "NEW_HIRE":
                    list.Add(("New_Hired_Employees", new ReportRequest
                    {
                        ReportName = ReportNames.Payroll.NewHiredEmployees,
                        SelectionFormula = $"{{Employees.JoinDate}} in {crDate} to {crDate}",
                        FormulaValues = new Dictionary<string, object> { { "DateRange", $"'{dtLabel} to {dtLabel}'" } }
                    }));
                    break;

                case "TERMINATED_EMP":
                    list.Add(("Terminated_Employees", new ReportRequest
                    {
                        ReportName = ReportNames.Payroll.TerminatedEmployees,
                        SelectionFormula = $"{{VEmpLastInActiveDate.InActiveDT}} in {crDate} to {crDate}",
                        FormulaValues = new Dictionary<string, object> { { "DateRange", $"'{dtLabel} to {dtLabel}'" } }
                    }));
                    break;

                case "LOTS_DELAYED_PROCESS":
                    var monthBack = dt.AddDays(-90);
                    list.Add(("Lots_Delayed_At_Process", new ReportRequest
                    {
                        ReportName = "Lots_Delayed.rpt",
                        SelectionFormula = $"{{@Days_To_Process}} > {{VVendRcvdDetail.No_Of_Days}} and {{VVendRcvdDetail.DT}} in Date({monthBack.Year}, {monthBack.Month}, {monthBack.Day}) to {crDate}",
                        FormulaValues = new Dictionary<string, object> { { "DateRange", $"'{monthBack:dd-MMM-yyyy} to {dtLabel}'" } }
                    }));
                    break;

                case "FINALIZED_DISPATCH":
                    var dispatchIds = await _dataAccess.GetFinalizedDispatchIdsAsync(dt);
                    if (dispatchIds.Any())
                    {
                        list.Add(("Finalized_Dispatch_List", new ReportRequest
                        {
                            ReportName = "DispatchListFinal.rpt",
                            SelectionFormula = $"{{DispatchList.EntryID}} in [{string.Join(",", dispatchIds)}]"
                        }));
                    }
                    break;
            }

            return list;
        }

        private async Task<byte[]?> RenderCrystalReportPdfAsync(ReportRequest req)
        {
            var baseUrl = (_appSettings.BaseAddressForReports ?? string.Empty).TrimEnd('/');
            if (string.IsNullOrWhiteSpace(baseUrl))
            {
                throw new InvalidOperationException("BaseAddressForReports is not configured.");
            }

            using var handler = new HttpClientHandler { UseProxy = false };
            using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(120) };

            var json = JsonSerializer.Serialize(req);
            using var content = new StringContent(json, Encoding.UTF8, "application/json");
            var response = await client.PostAsync($"{baseUrl}/api/report", content);

            if (!response.IsSuccessStatusCode)
            {
                var errBody = await response.Content.ReadAsStringAsync();
                throw new InvalidOperationException($"Reports API returned {(int)response.StatusCode} for {req.ReportName}: {errBody}");
            }

            return await response.Content.ReadAsByteArrayAsync();
        }

        private async Task<bool> PostWhatsAppWithAttachmentsAsync(string phoneNumber, string message, List<string> attachments)
        {
            try
            {
                var sendUrl = _configuration["IntraOffice:WhatsAppNodeUrl"] ?? "http://127.0.0.1:3001/send";
                using var handler = new HttpClientHandler { UseProxy = false };
                using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(60) };

                var payload = new
                {
                    phoneNumber = phoneNumber,
                    message = message,
                    attachments = attachments
                };

                using var content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");
                var response = await client.PostAsync(sendUrl, content);
                return response.IsSuccessStatusCode;
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "WhatsApp PDF send failed for {Phone}", phoneNumber);
                return false;
            }
        }

        private async Task<bool> PostWhatsAppHtmlCardAsync(string phoneNumber, string html, string caption, string fallbackText)
        {
            try
            {
                var sendUrl = _configuration["IntraOffice:WhatsAppNodeUrl"] ?? "http://127.0.0.1:3001/send";
                var cardUrl = sendUrl.EndsWith("/send", StringComparison.OrdinalIgnoreCase)
                    ? sendUrl.Substring(0, sendUrl.Length - 5) + "/send-html-card"
                    : "http://127.0.0.1:3001/send-html-card";

                using var handler = new HttpClientHandler { UseProxy = false };
                using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(60) };

                var payload = new
                {
                    phoneNumber = phoneNumber,
                    html = html,
                    caption = caption,
                    fallbackText = fallbackText,
                    width = 860
                };

                using var content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");
                var response = await client.PostAsync(cardUrl, content);
                return response.IsSuccessStatusCode;
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "WhatsApp HTML card send failed for {Phone}", phoneNumber);
                return false;
            }
        }

        private async Task RecordRunAsync(
            ScheduledWhatsAppAlertConfig cfg,
            string triggeredBy,
            int recipientsCount,
            int successCount,
            string status,
            string details,
            bool markSentDate,
            DateTime reportDate)
        {
            await _dataAccess.MarkRunStatusAsync(cfg.AlertKey, markSentDate ? reportDate : null, $"{status}: {details}");
            await _dataAccess.LogRunAsync(new ScheduledWhatsAppAlertLogEntry
            {
                AlertKey = cfg.AlertKey,
                TriggeredBy = triggeredBy,
                RecipientsCount = recipientsCount,
                SuccessCount = successCount,
                Status = status,
                Details = details
            });
        }

        private async Task<(int SentCount, string? ErrorMessage)> SendEmailAsync(
            List<string> emailRecipients,
            string subject,
            string body,
            bool isBodyHtml,
            List<string>? attachments)
        {
            var smtp = await _dataAccess.GetActiveSmtpConfigAsync();
            if (smtp == null || string.IsNullOrWhiteSpace(smtp.SmtpServer) || string.IsNullOrWhiteSpace(smtp.SenderEmail))
            {
                return (0, "Active SMTP configuration not found (configure Setups -> Email & SMTP Settings).");
            }

            try
            {
                var password = !string.IsNullOrEmpty(smtp.PlainPassword)
                    ? smtp.PlainPassword
                    : _emailEncryption.Decrypt(smtp.EncryptedPassword);

                var username = string.IsNullOrWhiteSpace(smtp.Username) ? smtp.SenderEmail : smtp.Username;

                using var client = new SmtpClient(smtp.SmtpServer, smtp.SmtpPort)
                {
                    EnableSsl = smtp.EnableSsl,
                    Credentials = new NetworkCredential(username, password),
                    Timeout = 45000
                };

                using var mail = new MailMessage
                {
                    From = new MailAddress(smtp.SenderEmail, string.IsNullOrWhiteSpace(smtp.SenderName) ? "Impulse ERP" : smtp.SenderName),
                    Subject = subject,
                    Body = body,
                    IsBodyHtml = isBodyHtml
                };

                foreach (var addr in emailRecipients)
                {
                    mail.To.Add(addr);
                }

                if (attachments != null)
                {
                    foreach (var filePath in attachments)
                    {
                        if (File.Exists(filePath))
                        {
                            mail.Attachments.Add(new Attachment(filePath));
                        }
                    }
                }

                await client.SendMailAsync(mail);
                return (emailRecipients.Count, null);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "SMTP email send failed for scheduled alert.");
                return (0, ex.Message);
            }
        }

        private static string NormalizeChannel(string? channel)
        {
            if (string.Equals(channel, "Email", StringComparison.OrdinalIgnoreCase)) return "Email";
            if (string.Equals(channel, "Both", StringComparison.OrdinalIgnoreCase)) return "Both";
            return "WhatsApp";
        }

        private static List<string> ParseRecipients(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return new List<string>();
            return raw
                .Split(new[] { ',', ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim())
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static string BuildHtmlCard(string companyName, AlertTablePayload table)
        {
            var sb = new StringBuilder();
            sb.Append(@"<!DOCTYPE html><html><head><meta charset='utf-8'><style>
                body { margin: 0; padding: 18px; background: #f4f6f9; font-family: 'Segoe UI', Calibri, sans-serif; color: #1f2937; }
                .card { background: #ffffff; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 16px rgba(0,0,0,0.08); border: 1px solid #e5e7eb; }
                .hdr { background: linear-gradient(135deg, #1565C0, #0d47a1); color: #fff; padding: 14px 18px; }
                .hdr h2 { margin: 0; font-size: 18px; font-weight: 700; }
                .hdr .sub { font-size: 12px; opacity: 0.9; margin-top: 3px; }
                table { width: 100%; border-collapse: collapse; font-size: 12px; }
                th { background: #f1f5f9; color: #334155; text-transform: uppercase; font-size: 11px; padding: 8px 10px; text-align: left; border-bottom: 1px solid #cbd5e1; }
                td { padding: 7px 10px; border-bottom: 1px solid #e2e8f0; }
                tr:nth-child(even) td { background: #f8fafc; }
                .ftr { padding: 10px 18px; background: #f8fafc; font-weight: 700; font-size: 12px; color: #0f172a; border-top: 1px solid #cbd5e1; }
                .empty { padding: 24px; text-align: center; color: #64748b; font-size: 13px; }
            </style></head><body><div class='card'>");

            sb.Append($"<div class='hdr'><h2>{WebUtility.HtmlEncode(table.Title)}</h2><div class='sub'>{WebUtility.HtmlEncode(companyName)} &bull; {WebUtility.HtmlEncode(table.Subtitle)}</div></div>");

            if (!table.Rows.Any())
            {
                sb.Append("<div class='empty'>No records found.</div>");
            }
            else
            {
                sb.Append("<table><thead><tr>");
                foreach (var h in table.Headers)
                {
                    sb.Append($"<th>{WebUtility.HtmlEncode(h)}</th>");
                }
                sb.Append("</tr></thead><tbody>");

                foreach (var row in table.Rows.Take(40))
                {
                    sb.Append("<tr>");
                    foreach (var cell in row.Cells)
                    {
                        sb.Append($"<td>{WebUtility.HtmlEncode(cell)}</td>");
                    }
                    sb.Append("</tr>");
                }
                sb.Append("</tbody></table>");

                if (table.Rows.Count > 40)
                {
                    sb.Append($"<div class='empty' style='padding:8px;'>Showing top 40 of {table.Rows.Count} rows.</div>");
                }
            }

            if (!string.IsNullOrWhiteSpace(table.FooterSummary))
            {
                sb.Append($"<div class='ftr'>{WebUtility.HtmlEncode(table.FooterSummary)}</div>");
            }

            sb.Append("</div></body></html>");
            return sb.ToString();
        }

        private static string BuildPlainTextSummary(string companyName, AlertTablePayload table)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"*{table.Title}*");
            sb.AppendLine($"{companyName} — {table.Subtitle}");
            sb.AppendLine();
            foreach (var row in table.Rows.Take(15))
            {
                sb.AppendLine("• " + string.Join(" | ", row.Cells));
            }
            if (table.Rows.Count > 15)
            {
                sb.AppendLine($"...and {table.Rows.Count - 15} more row(s).");
            }
            if (!string.IsNullOrWhiteSpace(table.FooterSummary))
            {
                sb.AppendLine();
                sb.AppendLine($"*{table.FooterSummary}*");
            }
            return sb.ToString();
        }
    }
}
