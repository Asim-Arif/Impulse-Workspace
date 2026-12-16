using System;
using System.Collections.Generic;

namespace DataAccessLibrary.Models.ViewModels.Setup
{
    public class ScheduledWhatsAppAlertConfig
    {
        public int AlertID { get; set; }
        public string AlertKey { get; set; } = string.Empty;
        public string AlertName { get; set; } = string.Empty;
        public string Category { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string DeliveryFormat { get; set; } = "PDF";
        public string DeliveryChannel { get; set; } = "WhatsApp"; // WhatsApp, Email, Both
        public string ScheduleTime { get; set; } = "18:00";
        public bool SkipSunday { get; set; } = true;
        public bool SkipIfEmpty { get; set; } = true;
        public bool Enabled { get; set; } = false;
        public string Recipients { get; set; } = string.Empty;
        public string EmailRecipients { get; set; } = string.Empty;
        public DateTime? LastSentDate { get; set; }
        public DateTime? LastRunAt { get; set; }
        public string? LastStatus { get; set; }
        public int DisplayOrder { get; set; }
    }

    public class AlertSmtpConfig
    {
        public string SmtpServer { get; set; } = string.Empty;
        public int SmtpPort { get; set; } = 587;
        public string SenderEmail { get; set; } = string.Empty;
        public string SenderName { get; set; } = string.Empty;
        public string Username { get; set; } = string.Empty;
        public string EncryptedPassword { get; set; } = string.Empty;
        public string PlainPassword { get; set; } = string.Empty;
        public bool EnableSsl { get; set; } = true;
    }

    public class ScheduledWhatsAppAlertLogEntry
    {
        public long LogID { get; set; }
        public string AlertKey { get; set; } = string.Empty;
        public DateTime RunAt { get; set; }
        public string TriggeredBy { get; set; } = string.Empty;
        public int RecipientsCount { get; set; }
        public int SuccessCount { get; set; }
        public string Status { get; set; } = string.Empty;
        public string? Details { get; set; }
    }

    public class AlertTableRow
    {
        public List<string> Cells { get; set; } = new();
    }

    public class AlertTablePayload
    {
        public string Title { get; set; } = string.Empty;
        public string Subtitle { get; set; } = string.Empty;
        public List<string> Headers { get; set; } = new();
        public List<AlertTableRow> Rows { get; set; } = new();
        public string FooterSummary { get; set; } = string.Empty;
    }

    public class AlertDispatchResult
    {
        public string AlertKey { get; set; } = string.Empty;
        public string AlertName { get; set; } = string.Empty;
        public string Status { get; set; } = "Failed"; // Sent, SkippedEmpty, Partial, Failed
        public int RecipientsCount { get; set; }
        public int SuccessCount { get; set; }
        public string Message { get; set; } = string.Empty;
    }
}
