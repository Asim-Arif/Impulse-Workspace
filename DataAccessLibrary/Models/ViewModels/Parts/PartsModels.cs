using System;
using System.Collections.Generic;

namespace DataAccessLibrary.Models.ViewModels.Parts
{
    public class PartsVariableGroupDto
    {
        public int EntryID { get; set; }
        public string GroupName { get; set; } = string.Empty;
        public List<PartsVariableGroupItemDto> Items { get; set; } = new();
    }

    public class PartsVariableGroupItemDto
    {
        public int EntryID { get; set; }
        public int PVG_RefID { get; set; }
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Qty { get; set; } = 1;
    }

    public class PartsOrderListRow
    {
        public string OrderNo { get; set; } = string.Empty;
        public DateTime? DT { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string Country { get; set; } = string.Empty;
        public string? InternalRefNo { get; set; }
        public DateTime? DeliveryDT { get; set; }
        public int TotalOrderQty { get; set; }
        public int TotalShippedQty { get; set; }
        public int TotalBalanceQty { get; set; }
        public int Parts_Total_Qty { get; set; }
        public int Parts_PO_Qty { get; set; }
        public int TotalItems { get; set; }
        public int TotalClosed { get; set; }
        public string? OrderItemStatus { get; set; }
        public byte? OrderPriority { get; set; }
        public int WorkOrderCount { get; set; }
    }

    public class PartsWorkOrderListRow
    {
        public int EntryID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public DateTime? DT { get; set; }
        public DateTime? DT_Promise { get; set; }
        public DateTime? DTEntry { get; set; }
        public int MainItemCount { get; set; }
        public int TotalMainQty { get; set; }
        public int PartLineCount { get; set; }
        public int TotalPartsQty { get; set; }
        public int TotalDoneQty { get; set; }
    }

    public class PartsWorkOrderDto
    {
        public int EntryID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public DateTime DT { get; set; } = DateTime.Today;
        public DateTime DT_Promise { get; set; } = DateTime.Today.AddDays(15);
        public DateTime? DTEntry { get; set; }
        public List<PartsWorkOrderItemDto> Items { get; set; } = new();
    }

    public class PartsWorkOrderItemDto
    {
        public int EntryID { get; set; }
        public int PWO_RefID { get; set; }
        public int FOI_RefID { get; set; }
        public string ItemID_Main { get; set; } = string.Empty;
        public string MainItemName { get; set; } = string.Empty;
        public int Production_Qty { get; set; } = 1;
        public List<PartsWorkOrderItemPartDto> Parts { get; set; } = new();
    }

    public class PartsWorkOrderItemPartDto
    {
        public int EntryID { get; set; }
        public int PWOI_RefID { get; set; }
        public string ItemID_Part { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public int Production_Qty { get; set; } = 1;
        public int BomQtyPerUnit { get; set; } = 1;
        public string Parts_Type { get; set; } = "Fix";
        public int PVG_RefID { get; set; } = 0;
        public string? VariableGroupName { get; set; }
        // Status fields (populated on detail view from VParts_Work_Order_Items_Parts)
        public int TotalDone { get; set; }
        public float InHand { get; set; }
        public string? ProcessName { get; set; }
        public string? ProcessName_Next { get; set; }
    }

    public class PartsOrderItemForWoDto
    {
        public int FOI_RefID { get; set; }
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID_Main { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int OrderQty { get; set; }
        public int AlreadyWoQty { get; set; }
        public int BomPartCount { get; set; }
        public int SuggestedQty => Math.Max(0, OrderQty - AlreadyWoQty);
    }

    public class PartsLookupItem
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string DisplayText => string.IsNullOrEmpty(Name) ? Code : $"[{Code}] {Name}";
    }

    // ── Phase 4: Shop-Floor Production, QC, Semi-Finish & Assembly ───────────

    public class PartsProductionWorkOrderPartRow
    {
        public int EntryID { get; set; } // P_W_O_I_P_RefID
        public int PWO_RefID { get; set; }
        public int PWOI_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public DateTime? DT { get; set; }
        public DateTime? DT_Promise { get; set; }
        public string ItemID_Main { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public string ItemID_Part { get; set; } = string.Empty;
        public string ItemName_Part { get; set; } = string.Empty;
        public string Parts_Type { get; set; } = "Fix";
        public int Production_Qty { get; set; }
        public int TotalDone { get; set; }
        public float InHand { get; set; }
        public int RemainingToStart => Math.Max(0, Production_Qty - TotalDone - (int)InHand);
        public string? ProcessName { get; set; }
        public string? ProcessName_Next { get; set; }
    }

    public class PartsProcesswiseRow
    {
        public int EntryID { get; set; }
        public int? P_P_A_RefID { get; set; }
        public int? P_P_P_RefID { get; set; }
        public int? P_W_O_I_P_RefID { get; set; }
        public int? PWOI_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public string ItemID_Part { get; set; } = string.Empty;
        public string ItemName_Part { get; set; } = string.Empty;
        public int ProcessID { get; set; }
        public string ProcessName { get; set; } = string.Empty;
        public int? NextProcessID { get; set; }
        public string? ProcessName_Next { get; set; }
        public DateTime? DT { get; set; }
        public int Qty { get; set; }
        public int Rejection { get; set; }
        public int ReWork { get; set; }
        public int NetGoodQty => Math.Max(0, Qty - Rejection - ReWork);
        public bool Accepted { get; set; }
        public bool Accepted_Next { get; set; }
        public bool Forward { get; set; }
        public bool Accepted_QC { get; set; }
        public DateTime? DT_QC { get; set; }
        public int Rejection_QC { get; set; }
        public int ReWork_QC { get; set; }
        public int Move_To_SF { get; set; }
        public int ShowQCProcess { get; set; }
        public string? DeptID { get; set; }
        public string? DeptName { get; set; }
        public int QcInputQty => Math.Max(0, Qty - Rejection - ReWork - Move_To_SF);
        public int QcDoneQty => Math.Max(0, (Qty - Rejection - ReWork) - Rejection_QC - ReWork_QC - Move_To_SF);
        public bool IsSelected { get; set; }
        public string? UserName { get; set; }
        public DateTime? DTEntry { get; set; }
    }

    public class PartsShelfLookup
    {
        public int EntryID { get; set; }
        public string StoreName { get; set; } = string.Empty;
        public string RackNo { get; set; } = string.Empty;
        public string ShelfNo { get; set; } = string.Empty;
        public string DisplayText => $"{StoreName} / Rack {RackNo} / Shelf {ShelfNo}";
    }

    public class PartsSemiFinishPendingRow
    {
        public int EntryID { get; set; } // P_P_P_MTS_RefID
        public int P_P_P_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public string ItemID_Part { get; set; } = string.Empty;
        public string ItemName_Part { get; set; } = string.Empty;
        public string ProcessName { get; set; } = string.Empty;
        public int Qty { get; set; }
        public int Qty_Placed { get; set; }
        public int UnplacedQty => Math.Max(0, Qty - Qty_Placed);
        public DateTime? DTEntry { get; set; }
        public string? UserName { get; set; }
    }

    public class PartsSemiFinishStockRow
    {
        public string ItemID_Part { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public int NetQty { get; set; }
    }

    public class PartsSemiFinishShelfStockRow
    {
        public string ItemID_Part { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public int Shelf_RefID { get; set; }
        public string StoreName { get; set; } = string.Empty;
        public string RackNo { get; set; } = string.Empty;
        public string ShelfNo { get; set; } = string.Empty;
        public int NetQty { get; set; }
    }

    public class PartsAssemblyReadyRow
    {
        public int EntryID { get; set; } // P_P_A_RefID (Parts_Production_Assembly.EntryID)
        public int P_P_P_RefID { get; set; }
        public int PWOI_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public string ItemID_Part { get; set; } = string.Empty;
        public string ItemName_Part { get; set; } = string.Empty;
        public string ProcessName { get; set; } = string.Empty;
        public DateTime DT { get; set; }
        public int Qty { get; set; }
        public int Assembled_Qty { get; set; }
        public int BalanceQty { get; set; }
        public bool Forward { get; set; }
    }

    public class PartsMainItemLedgerRow
    {
        public int EntryID { get; set; }
        public int PWOI_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Qty { get; set; }
        public DateTime? DT { get; set; }
        public string? Remarks { get; set; }
        public string? UserName { get; set; }
        public DateTime? DTEntry { get; set; }
    }

    public class PartsFinishStockRow
    {
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int NetQty { get; set; }
    }

    // ── Phase 5: SF Adjustment, Finish Adjustment, Opening Stock, Skip Process & Machine/Emp/RM ──

    public class PartsMachineLookup
    {
        public int EntryID { get; set; }
        public string AssetID { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string DisplayText => string.IsNullOrWhiteSpace(AssetID) ? Description : $"[{AssetID}] {Description}";
    }

    public class PartsEmployeeLookup
    {
        public string EmpID { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string FName { get; set; } = string.Empty;
        public string Designation { get; set; } = string.Empty;
        public string DisplayText => EmpID != "0" ? $"[{EmpID}] {Name}" : Name;
    }

    public class PartsRmLookup
    {
        public int RMID { get; set; }
        public string RMCode { get; set; } = string.Empty;
        public string RMName { get; set; } = string.Empty;
        public double CompQty { get; set; }
        public string DisplayText => string.IsNullOrWhiteSpace(RMCode) ? RMName : $"[{RMCode}] {RMName}";
    }

    public class PartsSfPlacementAvailableRow
    {
        public int EntryID { get; set; } // P_P_P_MTSFP_RefID
        public string ItemID_Part { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public string ProcessName { get; set; } = string.Empty;
        public string StoreName { get; set; } = string.Empty;
        public string RackNo { get; set; } = string.Empty;
        public string ShelfNo { get; set; } = string.Empty;
        public int Qty { get; set; }
        public int Qty_Adjusted { get; set; }
        public int NetQty { get; set; }
        public DateTime? DT { get; set; }
    }

    public class PartsSfAdjustmentHistoryRow
    {
        public int EntryID { get; set; }
        public int PWOIP_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID_Part { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public int Qty { get; set; }
        public string? UserName { get; set; }
        public DateTime? DTEntry { get; set; }
    }

    public class PartsMainItemForAdjustmentRow
    {
        public int EntryID { get; set; } // P_M_I_RefID
        public int PWOI_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Qty { get; set; }
        public int AlreadyClosed { get; set; }
        public int AlreadyStock { get; set; }
        public int BalanceQty => Math.Max(0, Qty - AlreadyClosed - AlreadyStock);
        public DateTime? DT { get; set; }
        public bool Opening { get; set; }
        public string? Remarks { get; set; }
    }

    public class PartsMainItemAdjustmentHistoryRow
    {
        public int EntryID { get; set; }
        public int P_M_I_RefID { get; set; }
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Qty_Closed { get; set; }
        public int Qty_Stock { get; set; }
        public DateTime? DT { get; set; }
        public string? UserName { get; set; }
        public DateTime? DTEntry { get; set; }
    }

    public class PartsSfOpeningRow
    {
        public int PlacementId { get; set; } // P_P_P_Move_To_Semi_Finish_Placement.EntryID
        public int MtsRefId { get; set; }    // P_P_P_Move_To_Semi_Finish.EntryID
        public int PppRefId { get; set; }    // Parts_Production_Processwise.EntryID
        public string ItemID_Part { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public string ItemID_Main { get; set; } = string.Empty;
        public string ProcessName { get; set; } = string.Empty;
        public string StoreName { get; set; } = string.Empty;
        public string RackNo { get; set; } = string.Empty;
        public string ShelfNo { get; set; } = string.Empty;
        public int Qty { get; set; }
        public int NetQty { get; set; }
        public DateTime? DT { get; set; }
    }

    public class PartsFinishPendingPlacementRow
    {
        public int EntryID { get; set; } // Parts_Main_Items_Adjustment.EntryID (P_M_I_A_RefID)
        public int P_M_I_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Qty_Stock { get; set; }
        public int Qty_Placed { get; set; }
        public int PendingQty => Math.Max(0, Qty_Stock - Qty_Placed);
        public DateTime? DT { get; set; }
        public bool Opening { get; set; }
    }

    public class PartsFinishShelfStockRow
    {
        public int EntryID { get; set; } // Parts_Main_Items_Adjustment_Stock_Placement.EntryID (PMIASP_RefID)
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Shelf_RefID { get; set; }
        public string StoreName { get; set; } = string.Empty;
        public string RackNo { get; set; } = string.Empty;
        public string ShelfNo { get; set; } = string.Empty;
        public int Qty { get; set; }
        public int Qty_Adjusted { get; set; }
        public int NetQty { get; set; }
        public DateTime? DT { get; set; }
        public bool Opening { get; set; }
    }

    public class PartsWorkOrderItemForFinishAdjRow
    {
        public int PWOI_RefID { get; set; }
        public int PWO_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Production_Qty { get; set; }
        public int AlreadyAdjusted { get; set; }
        public int FinishStockInHand { get; set; }
        public int RemainingQty => Math.Max(0, Production_Qty - AlreadyAdjusted);
    }

    public class PartsWoFinishAdjHistoryRow
    {
        public int EntryID { get; set; }
        public int PWOI_RefID { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int Qty { get; set; }
        public string? UserName { get; set; }
        public DateTime? DTEntry { get; set; }
    }
}
