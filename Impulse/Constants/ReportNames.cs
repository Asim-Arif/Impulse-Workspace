namespace Impulse.Constants
{
    public static class ReportNames
    {
        // Root Reports
        public const string Voucher = "Voucher.rpt";
        public const string BOD_Meetings_Participants = "BOD_Meetings_Participants.rpt";
        public const string EditedVouchers = "EditedVouchers.rpt";
        public const string TrialBalance = "TrialBalance.rpt";
        public const string TrialBalance_II = "TrialBalance_II.rpt";
        public const string TrialBalance_Opening = "TrialBalance_Opening.rpt";
        public const string TrialBalance_Closing = "TrialBalance_Closing.rpt";
        public const string CashnBankStatus = "CashnBankStatus.rpt";
        public const string ChequeReceivingList = "ChequeReceivingList.rpt";
        public const string ImportantTasksList = "ImportantTasksList.rpt";
        public const string ImportantTasks = "ImportantTasks.rpt";
        public const string BillsReceived = "BillsReceived.rpt";
        public const string BillsReceivedList = "BillsReceivedList.rpt";
        public const string NTN_CNIC_Nos_List = "NTN_CNIC_Nos.rpt";
        public const string LetterDispatchRegister = "Letter_Dispatch_Register.rpt";
        public const string CostCenterReport = "Cost_Center_Report.rpt";
        public const string AccountsBreakup = "Accounts_Breakup.rpt";
        public const string PrintedChequeHistory = "PrintedChequeHistory.rpt";
        public const string VoucherList_TaxPayable = "VoucherList_TaxPayable.rpt";
        public const string BelowTaxLimitReport = "BelowTaxLimitReport.rpt";
        public const string TaxDeductionReport = "TaxDeductionReport.rpt";
        public const string TaxExemptedReport = "TaxExemptedReport.rpt";
        public const string TaxNotApplicableReport = "TaxNotApplicableReport.rpt";
        public const string TaxDetailReportHeadwise = "TaxDetailReportHeadwise.rpt";
        public const string AccountsAgingReport = "Accounts_Again_Report.rpt";
        public const string DepreciationSchedule = "DepreciationSchedule.rpt";
        public const string Accounts_Datewise = "Accounts_Datewise.rpt";

        // Notes To Accounts
        public const string NotesToAccounts = "BalanceSheet_Notes_SIAL.rpt";
        public const string BalanceSheet = "rptBalanceSheet_SIAL.rpt";
        public const string ProfitandLoss = "rptProfitandLoss_SIAL.rpt";
        public const string CashFlowSummary = "CashFlowSummary.rpt";
        public const string CashFlowSummary_WOZ = "CashFlowSummary_WOZ.rpt";
        public const string CashFlowSummary_Headwise = "CashFlowSummary_Headwise.rpt";
        public const string CashFlowStatement = "CashFlowStatment_SIAL.rpt";

        // Accounts Subfolder
        public static class Accounts
        {
            private const string Folder = "";
            public const string TrialBalance = Folder + "TrialBalance.rpt";
            public const string Ledger = Folder + "GeneralLedger.rpt";
            public const string Cheques_M1 = Folder + "Cheques_M1.rpt";
            public const string LedgerWithTitle = Folder + "Ledger_WithOtherHead.rpt";
            public const string Transaction_Report = Folder + "Transaction_Report.rpt";
            public const string PrintLedgerReport = Folder + "Ledger.rpt";
            public const string PrintAccounts = Folder + "Accounts.rpt";
            public const string AccountsWithOpening = Folder + "AccountsWithOpening.rpt";
            public const string CashBookReport = Folder + "CashBookReport.rpt";
        }

        // Payroll Subfolder
        public static class Payroll
        {
            private const string Folder = "Payroll/";
            public const string PaySlip = Folder + "rptPayslip.rpt";

            // Employee List Reports
            public const string EmpList                = Folder + "rptEmpList.rpt";
            public const string DeptList               = Folder + "rptDeptList.rpt";
            public const string EmpListWithOldID       = Folder + "rptEmpListWithOldID.rpt";
            public const string EmpListDesignationwise = Folder + "rptEmpListDesignationwise.rpt";
            public const string EmpListWithoutSal      = Folder + "rptEmpListWithoutSal.rpt";
            public const string EmpCards               = Folder + "rptEmpCards.rpt";
            public const string EmpDetail              = Folder + "rptEmpDetail.rpt";
            public const string EmpCardFields          = Folder + "rptEmpCardFields.rpt";
            public const string EmpListWCardID         = Folder + "rptEmpListWCardID.rpt";
            public const string EmpListPercentage      = Folder + "rptEmpListPercentage.rpt";
            public const string AppForm                = Folder + "rptAppForm.rpt";
            public const string EmpSalHistory          = Folder + "rptEmpSalHistory.rpt";
            public const string EmpSalaryLedger        = Folder + "EmpSalaryLedger.rpt";
            public const string TerminatedEmployees        = Folder + "TerminatedEmployees.rpt";
            public const string NewHiredEmployees          = Folder + "NewHiredEmployees.rpt";
            public const string EmployeesTargetsPerformance = Folder + "Employees_Targets_Performance.rpt";
            public const string AdvanceSalaryReportFilled   = Folder + "AdvanceSalaryReport_Filled.rpt";
            public const string AdvanceSalarySlip           = Folder + "AdvanceSalary_Slip.rpt";
            public const string EmpLedger                  = Folder + "rptEmpLedgerWLTOT.rpt";


            public const string DailyOverTime          = Folder + "DailyOverTime.rpt";
            public const string DailyGatePass          = Folder + "DailyGatePass.rpt";
            public const string EmployeesGatePass      = Folder + "Employees_Gate_Pass.rpt";

            // Biometric Ledger / Daily Attendance Reports
            public const string MonthlyAttendanceStatus   = Folder + "MonthlyAttendanceStatus.rpt";
            public const string MonthlyAttendanceRegister = Folder + "MonthlyAttendanceRegister.rpt";
            public const string OverTimeMonthlyRegister   = Folder + "OverTimeMonthlyRegister.rpt";
            public const string MissingAttendance         = Folder + "MissingAttendance.rpt";
            public const string LateAttReportDeptwise   = Folder + "LateAttReportDeptwise.rpt";
            public const string DailyAttendance        = Folder + "rptDailyAttendance.rpt";
            public const string DailyAttendanceByDate  = Folder + "DailyAttendance.rpt";


            public const string AbsentLeaveSummary     = Folder + "rptAbsentLeaveSummary.rpt";
            public const string AbsentLeaveDetail      = Folder + "rptAbsentLeaveDetail.rpt";
            public const string EmpAbsentSheetSummary  = Folder + "rptEmpAbsentSheetSummary.rpt";
            public const string LeavesList             = Folder + "LeavesList.rpt";
            public const string LateComers             = Folder + "LateComers.rpt";
            public const string PresentEmpList         = Folder + "rptPresentEmpList.rpt";
            public const string EmpLeaveBalanceMonthly = Folder + "rptEmpLeaveBalanceMonthly.rpt";
            public const string Holidays               = Folder + "rptHolidays.rpt";

            // Advance Reports
            public const string LongTermAdvanceReceipt = Folder + "LongTermAdvanceReceipt.rpt";

            // Salary Sheet & Payslip Reports
            public const string SalarySheet             = Folder + "SalarySheet.rpt";
            public const string SalarySheetDetail       = Folder + "rptSalarySheet.rpt";
            public const string SalarySheetUnFinal      = Folder + "rptSalarySheetUnFinal.rpt";
            public const string SalarySheetSummary      = Folder + "rptSalarySummary.rpt";
            public const string SalarySheetInternal     = Folder + "rptSalarySheetInternal.rpt";
            public const string EmpListNegativeSalaries = Folder + "EmpListNegativeSalaries.rpt";
            public const string LateEmpList             = Folder + "rptLateEmpList.rpt";
            public const string RupeeStructure          = Folder + "rptRupeeStructure.rpt";
            public const string PaySlipRule9            = Folder + "rptPayslip_Rule9.rpt";
            public const string PaySlipMini             = Folder + "rptPayslip_Mini.rpt";
            public const string PaySlipFull             = Folder + "rptPayslip_Full.rpt";
            public const string SalaryPacket            = Folder + "rptSalaryPacket.rpt";
            public const string PaySlipInternal         = Folder + "rptPayslipInternal.rpt";
            public const string OverTimePaymentSheet    = Folder + "rptOverTimePaymentSheet.rpt";

            // Social Security Reports
            public const string SocialSecuritySheet     = Folder + "rptSocialSecurity.rpt";
            public const string SocialSecurityForm      = Folder + "rptSSForm.rpt";
            public const string NonSocialSecurity       = Folder + "rptNonSocialSecurity.rpt";

            // EOBI Reports
            public const string EOBISheet               = Folder + "rptOldAge.rpt";
            public const string NonEOBI                = Folder + "rptNonEOBI.rpt";

            // Designation Reports
            public const string DesignationsList        = Folder + "Designations.rpt";
            public const string DesignationDetail      = Folder + "Designation.rpt";

            // Loan & Advance Ledger Reports
            public const string ShortTermLoanLedger      = Folder + "ShortTermLoanLedger.rpt";
            public const string EmployeeLoanLedger       = Folder + "EmployeeLoanLedger.rpt";
            public const string EmpLoanBalance           = Folder + "rptEmpLoanBalance.rpt";
            public const string EmpLoanBalanceTerminated = Folder + "rptEmpLoanBalanceTerminated.rpt";
        }


        // Export Subfolder
        public static class Export
        {
            private const string Folder = ""; // Since legacy reports are usually flat in RptPath
            public const string PartShippedItemwise = Folder + "rptPartiallyShippedOrdersItemwise.rpt";
            public const string CombinedOrderItemwise = Folder + "CombinedOrderReportItemwise.rpt";
            public const string PartShippedOrders = Folder + "rptPartiallyShippedOrders.rpt";
            public const string ProductionExportCost = Folder + "OrderwiseProductionExportCost.rpt";
            public const string OrderPlanningReport = Folder + "OrderPlanningReport.rpt";
            public const string OrderPlanningMultipleOrders = Folder + "Order_Planning_Report_Multiple_Orders.rpt";
            public const string FOrderList = Folder + "rptFOrderList.rpt";
            public const string PTCQEL = Folder + "PTCQEL.rpt";
            public const string PTC = Folder + "PTC.rpt";
            public const string CustOrderStatus = Folder + "rptCustOrderStatus.rpt";
            public const string ProdOrderMakerwise = Folder + "rptProductionOrderMakerwise.rpt";
            public const string ProdOrderGroupWise = Folder + "rptProductionOrderWranglerGroupWise.rpt";
            public const string ProdOrderWrangler1 = Folder + "rptProductionOrderWrangler_1.rpt";
            public const string ProdOrderWrangler = Folder + "rptProductionOrderWrangler.rpt";
            public const string ProductionOrder = Folder + "rptProductionOrder.rpt";
            public const string ProdOrderBalanceQty = Folder + "rptProductionOrderBalanceQty.rpt";
            public const string ProdOrderMarkingPlan = Folder + "rptProductionOrderWranglerMarkingPlan.rpt";
            public const string ProdOrderWValue = Folder + "rptProductionOrderWValue.rpt";
            public const string ProdOrderPackingWithKits = Folder + "rptProductionOrderWValue_Set_Items.rpt";
            public const string ProdOrderRM = Folder + "ProductionOrder_RM.rpt";
            public const string ProdOrderPacking = Folder + "ProductionOrder_Packing.rpt";
            public const string ProdOrderStatus = Folder + "rptProductionOrder_Status.rpt";
            public const string ProdOrderDetails = Folder + "rptProductionOrder_Details.rpt";
            public const string ProdOrderBalance = Folder + "Production_Order_Balance.rpt";
            public const string PrintOrderSlip = Folder + "Print_Order_Slip.rpt";
            public const string PrintOrderPictures = Folder + "Print_Order_Pictures.rpt";
            public const string CustomerPO = Folder + "CustomerPO.rpt";
            public const string OrderItemList = Folder + "OrderItemList.rpt";
            public const string ProductionTimeLine = Folder + "ProductionTimeLineReport.rpt";
            public const string UrgentItemsForm = Folder + "UrgetItemsRequestForm.rpt";
            public const string SemiFinishStock = Folder + "Order_SemiFinishStock.rpt";
            public const string FinishStock = Folder + "Order_FinishStock.rpt";
            public const string ScoreBoard = Folder + "ScoreBoard.rpt";
            public const string OrdersLogSheet = Folder + "Orders_Log_Sheet.rpt";
            public const string BalanceOrdersCT = Folder + "Balance_Orders_CT.rpt";
            public const string OrderStatusLog = Folder + "OrderStatusLog.rpt";
            public const string OrderStatusLogEx = Folder + "OrderStatusLog_Ex.rpt";
            public const string OrderPurchasePlanningLog = Folder + "OrderPurchasePlanningLog.rpt";
            public const string UrgentRequest = Folder + "UrgentRequest.rpt";
            public const string OrderCheckSheet = Folder + "OrderCheckSheet.rpt";
            public const string TrackRemainingQty = Folder + "Track_Remaining_Qty.rpt";
            public const string CustomerOrderMakerPOStatus = Folder + "CustomerOrder_MakerPO_Status.rpt";
            public const string OrderStatusValuationShipped = Folder + "OrderStatusValuation_Shipped.rpt";
            public const string OrderStatusValuationPacked = Folder + "OrderStatusValuation_Packed.rpt";
            public const string BookedInventoryValuationLotwise = Folder + "BookedInventoryValuation_Lotwise.rpt";
            public const string BookedInventoryValuationOrderwise = Folder + "BookedInventoryValuation_Orderwise.rpt";
            public const string TotalExport = Folder + "TotalExport.rpt";
        }

        // Stock Subfolder
        public static class Stock
        {
            private const string Folder = ""; // Flat in RptPath
            public const string StockLedger = Folder + "StockLedger.rpt";
            public const string SFTrayCard = Folder + "SF_Tray_Card.rpt";
            public const string SFLedger = Folder + "SFLedger.rpt";
            public const string SFOpeningSlip = Folder + "SF_Opening_Slip.rpt";
            public const string SFTransactions = Folder + "SFStockTransactions.rpt";
            public const string SFStockDetail = Folder + "Items_SFStock_Detail.rpt";
            public const string BinWiseSFStockStatus = Folder + "BinWiseSemiFinishStockStatus.rpt";
            public const string BinWiseSFStockStatus_ProdStats = Folder + "BinWiseSemiFinishStockStatus_ProdStats.rpt";
            public const string RackWiseSFStockStatus = Folder + "RackWiseSemiFinishStockStatus.rpt";
            public const string DailyStockList = Folder + "DailyStockList.rpt";
            public const string DailyStockListZero = Folder + "DailyStockList_Zero.rpt";
            public const string CustomerCatalogWithDetails = Folder + "CustomerCatalogWithDetails.rpt";
            public const string CustStockList = Folder + "CustStockList.rpt";
            public const string CustPriceList = Folder + "rptCustomerPriceList.rpt";
            public const string StockTransactions = Folder + "StockTransactions.rpt";
            public const string FinishStockDetail = Folder + "Items_FinishedStock_Detail.rpt";
            public const string BinWiseFinishStockStatus = Folder + "BinWiseStockStatusOfItems_Lot_Batch_Wise.rpt";
            public const string BinWiseFinishStockStatus_ProdStats = Folder + "BinWiseFinishStockStatus_ProdStats.rpt";
            public const string RackWiseFinishStockStatus = Folder + "RackWiseFinishStockStatus.rpt";
            public const string FinishStockReceivingSlip = Folder + "Finished_Stock_Receiving_Slip.rpt";
            public const string FinishStockIssuanceSlip = Folder + "Finished_Stock_Issuance_Slip.rpt";
            public const string FinishItemLedger = Folder + "ItemLedger.rpt";
            public const string FinishItemLedgerBinCard = Folder + "ItemLedger_BC.rpt";
        }

        // Company Subfolder
        public static class Company
        {
            private const string Folder = ""; // Flat in RptPath
            public const string CombCustStockList = Folder + "CombCustStockList.rpt";
            public const string CustomerCatalog = Folder + "CustomerCatalog.rpt";
            public const string CustomerCatalogWithDetails = Folder + "CustomerCatalogWithDetails.rpt";
            public const string CustStockList = Folder + "CustStockList.rpt";
            public const string CustPriceList = Folder + "rptCustomerPriceList.rpt";
        }

        // QMS Subfolder
        public static class QMS
        {
            private const string Folder = "";
            public const string CustomerComplaint = Folder + "CustomerComplaints.rpt";
            public const string CustomerComplaintsList = Folder + "CustomerComplaints_List.rpt";
            public const string CustomerComplaintsListWithoutPrice = Folder + "CustomerComplaints_List_WP.rpt";
            public const string CAPA = Folder + "CAPA.rpt";
            public const string CAPAReport = Folder + "CAPAReport.rpt";
            public const string CreditNote = Folder + "QMS_CreditNote.rpt";
            public const string NonCompliance = Folder + "NC.rpt";
            public const string SupplierEvaluation = Folder + "SupplierEvaluation.rpt";
            public const string SupplierReEvaluation = Folder + "SupplierReEvalution.rpt";
            public const string CustomerComplaintsGraph = Folder + "Customer_Complaints_Graph.rpt";
            public const string CustomerComplaintsItemGroupwiseGraph = Folder + "Customer_Complaints_ItemGroupwise_Graph.rpt";
            public const string ClaimsStatisticsGraph = Folder + "Claims_Statistics_Graph.rpt";
            public const string QMSDocumentDistributionList = Folder + "QMSDocument_DistributionList.rpt";
        }

        // Budgeting Subfolder
        public static class Budgeting
        {
            private const string Folder = "";
            public const string FinancialBudgeting_Expenses = Folder + "FinancialBudgeting_Expenses.rpt";
            public const string FinancialBudgeting_Monthwise = Folder + "FinancialBudgeting_Monthwise.rpt";
            public const string FinancialBudgeting_Monthwise_Revisions = Folder + "FinancialBudgeting_Monthwise_Revisions.rpt";
            public const string Financial_Budgeting_Expenses_Report_Quarterwise = Folder + "Financial_Budgeting_Expenses_Report_Quarterwise.rpt";
            public const string Financial_Budgeting_Report_Glance = Folder + "Financial_Budgeting_Report_Glance.rpt";
            public const string Financial_Budgeting_Report_Quarterwise = Folder + "Financial_Budgeting_Report_Quarterwise.rpt";

            // Aliases
            public const string BudgetMonthwise = FinancialBudgeting_Monthwise;
            public const string BudgetMonthwiseRevision = FinancialBudgeting_Monthwise_Revisions;
            public const string BudgetExpenses = FinancialBudgeting_Expenses;
            public const string BudgetQuarterwise = Financial_Budgeting_Report_Quarterwise;
            public const string BudgetQuarterwiseExpenses = Financial_Budgeting_Expenses_Report_Quarterwise;
            public const string BudgetGlance = Financial_Budgeting_Report_Glance;
            public const string BudgetDateRange = FinancialBudgeting_Expenses;
        }

        // Fixed Assets Subfolder
        public static class FixedAssets
        {
            private const string Folder = "";
            public const string FixedAssetsReport = Folder + "FixedAssets.rpt";
            public const string FixedAssetsRegister = Folder + "FixedAssetsRegister.rpt";
            public const string FixedAssetsRegister_Departments = Folder + "FixedAssetsRegister_Departments.rpt";
            public const string FixedAssetsRegister_Departments_New = Folder + "FixedAssetsRegister_Departments_New.rpt";
            public const string FixedAssetsRegister_Depreciation = Folder + "FixedAssetsRegister_Depreciation.rpt";
            public const string FixedAssetsRegister_Disposed = Folder + "FixedAssetsRegister_Disposed.rpt";
            public const string FixedAssetsRegister_Fully_Depreciated_Assets = Folder + "FixedAssetsRegister_Fully_Depreciated_Assets.rpt";
            public const string FixedAssetsRegister_Fully_Depreciated_Assets_Summary = Folder + "FixedAssetsRegister_Fully_Depreciated_Assets_Summary.rpt";
            public const string FixedAssetsRegister_Monthwise = Folder + "FixedAssetsRegister_Monthwise.rpt";
            public const string FixedAssetsRegister_Monthwise_Summary = Folder + "FixedAssetsRegister_Monthwise_Summary.rpt";
            public const string FixedAssetsRegister_Summary = Folder + "FixedAssetsRegister_Summary.rpt";
            public const string FixedAssetsRegister_WrittenOff = Folder + "FixedAssetsRegister_WrittenOff.rpt";
            public const string FixedAssets_CalibrationList = Folder + "FixedAssets_CalibrationList.rpt";
            public const string FixedAssets_Datewise = Folder + "FixedAssets_Datewise.rpt";
            public const string FixedAssets_FuelSlip = Folder + "FixedAssets_FuelSlip.rpt";
            public const string FixedAssets_RepairSlip = Folder + "FixedAssets_RepairSlip.rpt";

            // Aliases
            public const string FixedAssetsDatewise = FixedAssets_Datewise;
            public const string FixedAssetsRepairSlip = FixedAssets_RepairSlip;
        }

        // Gate Management Subfolder
        public static class GateManagement
        {
            private const string Folder = "";
            public const string DailyGateRcv = Folder + "DailyGateRcv.rpt";
            public const string Courier_Issuance_Slip = Folder + "Courier_Issuance_Slip.rpt";
            public const string Courier_Issuance_List = Folder + "Courier_Issuance_List.rpt";
            public const string GatePass_Return = Folder + "GatePass_Return.rpt";
            public const string GatePass_Return_List = Folder + "GatePass_Return_List.rpt";
            public const string GatePass_Return_List_Detail = Folder + "GatePass_Return_List_Detail.rpt";
            public const string GatePass_Return_Receiving = Folder + "GatePass_Return_Receiving.rpt";
            public const string MiscGateInTemp = Folder + "MiscGateInTemp.rpt";
            public const string MiscGateInTempList = Folder + "MiscGateInTempList.rpt";
            public const string MiscGateInTempList_Detail = Folder + "MiscGateInTempList_Detail.rpt";
            public const string MiscGateOut = Folder + "MiscGateOut.rpt";
            public const string MiscGateOutList = Folder + "MiscGateOutList.rpt";
            public const string Sales_Gatepass = Folder + "Sales_Gatepass.rpt";
            public const string Sales_Gatepass_Original = Folder + "Sales_Gatepass_Original.rpt";
            public const string Visitor = Folder + "Visitor.rpt";
            public const string VisitorGateInList = Folder + "VisitorGateInList.rpt";
        }

        // Parts & Assembly Module (ARI Add-on)
        public static class Parts
        {
            private const string Folder = "";
            public const string Parts_Catalogue = Folder + "Parts_Catalogue.rpt";
            public const string Items_Parts = Folder + "Items_Parts.rpt";
            public const string Items_Parts_Detail = Folder + "Items_Parts_Detail.rpt";
            public const string Items_Parts_Detail_List = Folder + "Items_Parts_Detail_List.rpt";
            public const string PartsList_Itemwise = Folder + "PartsList_Itemwise.rpt";
            public const string PartwiseMainItems = Folder + "PartwiseMainItems.rpt";
            public const string CustomerPO_ItemParts = Folder + "CustomerPO_ItemParts.rpt";
            public const string Production_Order_Report_Parts = Folder + "Production_Order_Report_Parts.rpt";
            public const string Order_Parts_SemiFinishStock = Folder + "Order_Parts_SemiFinishStock.rpt";
            public const string Order_Parts_FinishStock = Folder + "Order_Parts_FinishStock.rpt";
            public const string Order_SemiFinishStock = Folder + "Order_SemiFinishStock.rpt";
            public const string PartsProductionPlanningReport_Datewise = Folder + "PartsProductionPlanningReport_Datewise.rpt";
            public const string PartsProductionPlanningReport_Partwise = Folder + "PartsProductionPlanningReport_Partwise.rpt";
            public const string CustomerPO_ItemParts_WO = Folder + "CustomerPO_ItemParts_WO.rpt";
            public const string CustomerPO_ItemParts_WO_MainItemWise = Folder + "CustomerPO_ItemParts_WO_MainItemWise.rpt";
            public const string CustomerPO_ItemParts_WO_Status = Folder + "CustomerPO_ItemParts_WO_Status.rpt";
            public const string WorkOrderCustomerPO_ItemParts = Folder + "WorkOrderCustomerPO_ItemParts.rpt";
            public const string WorkOrderPartsProductionPlanningReport_Datewise = Folder + "WorkOrderPartsProductionPlanningReport_Datewise.rpt";
            public const string WorkOrderPartsProductionPlanningReport_Partwise = Folder + "WorkOrderPartsProductionPlanningReport_Partwise.rpt";
            public const string PTC_Parts = Folder + "PTC_Parts.rpt";
            public const string PartsWithSemiFinishStock = Folder + "PartsWithSemiFinishStock.rpt";
            public const string PartsWithFinishStock = Folder + "PartsWithFinishStock.rpt";
            public const string ArticlewiseSales_Parts = Folder + "ArticlewiseSales_Parts.rpt";
            public const string ItemParts_WO_Status_ProcessWise = Folder + "ItemParts_WO_Status_ProcessWise.rpt";
            public const string WorkOrderStatus_QtyWise = Folder + "WorkOrderStatus_QtyWise.rpt";
        }

        // Production Subfolder
        public static class Production
        {
            private const string Folder = "";
            public const string ReceivingList_Milestone_OpenLots         = Folder + "ReceivingList_Milestone_OpenLots.rpt";
            public const string ReceivingList_Milestone_Billed_NotClosed = Folder + "ReceivingList_Milestone_Billed_NotClosed.rpt";
            public const string ReceivingList_Milestone_Billed_Closed    = Folder + "ReceivingList_Milestone_Billed_Closed.rpt";
            public const string ReceivingList_NonBilled_Mature           = Folder + "ReceivingList_NonBilled_Mature.rpt";
            public const string InventoryOneClick_DispatchNotShipped     = Folder + "InventoryOneClick_DispatchNotShipped.rpt";
            public const string InventoryOneClick_ShippedNotClosed       = Folder + "InventoryOneClick_ShippedNotClosed.rpt";
            public const string InventoryOneClick_Maker_Open_POs         = Folder + "InventoryOneClick_Maker_Open_POs.rpt";
            public const string RunningLotsStock                         = Folder + "RunningLotsStock.rpt";
            public const string RunningLots_Value                        = Folder + "RunningLots_Value.rpt";
            public const string RMList_Value                             = Folder + "RMList_Value.rpt";
            public const string RunningLots                              = Folder + "RunningLots.rpt";
            public const string ReWorkLots                               = Folder + "ReWorkLots.rpt";
            public const string Maker_Open_POs                           = Folder + "Maker_Open_POs.rpt";
            public const string RM_PO_List                               = Folder + "RM_PO_List.rpt";
            public const string ItemSpecification                        = Folder + "ItemSpecification.rpt";
            public const string ItemSpecification_Detail                 = Folder + "ItemSpecification_Detail.rpt";
            public const string PPDashBoard_RunningLots                  = Folder + "PPDashBoard_RunningLots.rpt";
            public const string PPDashBoard_FinishStoreLots              = Folder + "PPDashBoard_FinishStoreLots.rpt";
            public const string PPDashBoard_RMLinkedLots                 = Folder + "PPDashBoard_RMLinkedLots.rpt";
            public const string IssList                                  = Folder + "IssList.rpt";
            public const string MasterPOStatus                           = Folder + "MasterPOStatus.rpt";
            public const string ItemWiseAvgProcessDuration               = Folder + "ItemWiseAvgProcessDuration.rpt";
        }
    }
}
