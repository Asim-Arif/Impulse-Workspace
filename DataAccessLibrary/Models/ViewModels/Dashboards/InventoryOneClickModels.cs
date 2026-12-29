using System;
using System.Collections.Generic;

namespace DataAccessLibrary.Models.ViewModels.Dashboards
{
    public class InventoryOneClickRow
    {
        public int SortOrder { get; set; }
        public string RowKey { get; set; } = string.Empty;
        public string SectionCode { get; set; } = string.Empty;
        public string SectionTitle { get; set; } = string.Empty;
        public string ReportName { get; set; } = string.Empty;
        public string CountLabel { get; set; } = string.Empty;
        public int RecordCount { get; set; }
        public decimal TotalQty { get; set; }
        public decimal TotalValue { get; set; }
        public int? StoreId { get; set; }
        public string? StoreName { get; set; }
    }

    public class InventoryOneClickTrendPoint
    {
        public string MonthKey { get; set; } = string.Empty;
        public string MonthLabel { get; set; } = string.Empty;
        public decimal BilledValue { get; set; }
        public decimal UnbilledValue { get; set; }
        public decimal DispatchedValue { get; set; }
        public decimal MakerPOIssuedValue { get; set; }
    }

    public class InventoryOneClickSummaryResponse
    {
        public List<InventoryOneClickRow> Rows { get; set; } = new();
        public List<InventoryOneClickTrendPoint> MonthlyTrend { get; set; } = new();
        public DateTime GeneratedAt { get; set; } = DateTime.Now;
        public DateTime? FilterFrom { get; set; }
        public DateTime? FilterTo { get; set; }
    }

    public class InventoryOneClickDetailRow
    {
        public string RefNo { get; set; } = string.Empty;
        public string SecondaryRef { get; set; } = string.Empty;
        public string PartyOrLocation { get; set; } = string.Empty;
        public string ItemCode { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public string ProcessOrStatus { get; set; } = string.Empty;
        public DateTime? ActivityDT { get; set; }
        public decimal Qty { get; set; }
        public decimal UnitRate { get; set; }
        public decimal TotalValue { get; set; }
    }
}
