using System;
using System.Collections.Generic;

namespace DataAccessLibrary.Models.Setup
{
    public class AppAuditLogModel
    {
        public long Id { get; set; }
        public DateTime ChangedAt { get; set; } = DateTime.Now;
        public string UserName { get; set; } = string.Empty;
        public string? MachineName { get; set; }
        public string Module { get; set; } = string.Empty;
        public string? ScreenName { get; set; }
        public string TableName { get; set; } = string.Empty;
        public string RecordKey { get; set; } = string.Empty;
        public string Action { get; set; } = string.Empty; // Create, Update, Delete, Approve, Reject, Cancel
        public string? Summary { get; set; }
        public string? OldValuesJson { get; set; }
        public string? NewValuesJson { get; set; }
    }

    public class AuditLogFilterModel
    {
        public DateTime? DateFrom { get; set; }
        public DateTime? DateTo { get; set; }
        public string? UserName { get; set; }
        public string? Module { get; set; }
        public string? ScreenName { get; set; }
        public string? Action { get; set; }
        public string? TableName { get; set; }
        public string? SearchText { get; set; }
        public int PageNumber { get; set; } = 1;
        public int PageSize { get; set; } = 50;
    }

    public class AuditLogPageResult
    {
        public List<AppAuditLogModel> Items { get; set; } = new();
        public int TotalCount { get; set; }
    }

    public class AuditFieldDiffItem
    {
        public string FieldName { get; set; } = string.Empty;
        public string? OldValue { get; set; }
        public string? NewValue { get; set; }
        public bool IsChanged => !string.Equals(OldValue ?? string.Empty, NewValue ?? string.Empty, StringComparison.Ordinal);
    }
}
