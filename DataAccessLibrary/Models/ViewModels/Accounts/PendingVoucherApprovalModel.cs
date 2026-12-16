using System;

namespace DataAccessLibrary.Models.ViewModels.Accounts
{
    public class PendingVoucherApprovalModel
    {
        public int RequestID { get; set; }
        public int? TaskItemId { get; set; }
        public string VoucherType { get; set; } = string.Empty;
        public DateTime VDate { get; set; }
        public decimal TotalAmount { get; set; }
        public string Summary { get; set; } = string.Empty;
        public string PayloadJson { get; set; } = string.Empty;
        public string? ChqBookNo { get; set; }
        public string? ChequeNo { get; set; }
        public string Status { get; set; } = "Pending"; // Pending, Approved, Rejected
        public string RequestedBy { get; set; } = string.Empty;
        public DateTime RequestedAt { get; set; }
        public string? ReviewedBy { get; set; }
        public DateTime? ReviewedAt { get; set; }
        public string? ReviewRemarks { get; set; }
        public string? PostedVchrNo { get; set; }
    }
}
