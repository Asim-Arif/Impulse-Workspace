using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;

namespace DataAccessLibrary.Interface.Parts
{
    public interface IPartsDataAccess
    {
        // Variable Part Groups
        Task<List<PartsVariableGroupDto>> GetVariableGroupsAsync();
        Task<int> SaveVariableGroupAsync(PartsVariableGroupDto dto);
        Task<(bool CanDelete, string Reason)> DeleteVariableGroupAsync(int entryId);
        Task<List<PartsLookupItem>> GetPartsCatalogLookupAsync();
        Task<List<PartsLookupItem>> GetMainItemsWithBomLookupAsync();

        // Orders -> Parts Planning
        Task<List<PartsOrderListRow>> GetPartsOrderListAsync(string? custCode = null, string? statusFilter = null, DateTime? fromDate = null, DateTime? toDate = null);
        Task<List<string>> GetCustomersLookupAsync();
        Task<List<string>> GetOrdersByCustomerAsync(string custCode);
        Task<List<string>> GetAllOrdersLookupAsync();

        // Parts Work Orders
        Task<List<PartsWorkOrderListRow>> GetWorkOrdersAsync(string? custCode = null, string? orderNo = null, DateTime? fromDate = null, DateTime? toDate = null, string? statusFilter = null);
        Task<int> GetFirstWorkOrderItemIdAsync(int workOrderId);
        Task<PartsWorkOrderDto?> GetWorkOrderByIdAsync(int workOrderId);
        Task<List<PartsWorkOrderItemPartDto>> GetWorkOrderPartsStatusAsync(int workOrderId);
        Task<List<PartsOrderItemForWoDto>> GetOrderItemsForWorkOrderAsync(string orderNo);
        Task<List<PartsWorkOrderItemPartDto>> ExplodeMainItemBomAsync(string mainItemId, int mainQty);
        Task<int> SaveWorkOrderAsync(PartsWorkOrderDto dto);
        Task<(bool Success, string Message)> DeleteWorkOrderAsync(int workOrderId);

        // Phase 4: Shop-Floor Parts Production & Processwise Forwarding
        Task<List<PartsProductionWorkOrderPartRow>> GetWorkOrderPartsReadyForProductionAsync(string? custCode = null, string? orderNo = null);
        Task<(bool Success, string Message)> StartPartProductionBatchAsync(int pwoipRefId, int qty, DateTime prodDate, string userName, string machineName);
        Task<List<PartsProcesswiseRow>> GetProcesswiseProductionAsync(string? custCode = null, string? orderNo = null, int? processId = null, bool onlyActive = true, DateTime? fromDate = null, DateTime? toDate = null);
        Task<List<(int ProcessID, string ProcessName)>> GetPartsProcessesLookupAsync();
        Task<List<(int ProcessID, string ProcessName)>> GetPartSubsequentProcessesLookupAsync(string partId, int currentProcessId);
        Task<(bool Success, string Message)> AcceptProcesswiseRowAsync(int pppEntryId, string userName, string machineName);
        Task<(bool Success, string Message)> AcceptSelectedProcesswiseRowsAsync(List<int> entryIds, string userName, string machineName);
        Task<(bool Success, string Message)> RejectSelectedProcesswiseRowsAsync(List<int> entryIds);
        Task<(bool Success, string Message)> UpdateProcesswiseProgressAsync(int pppEntryId, int qty, int rejection, int rework, DateTime prodDate, string userName, string machineName);
        Task<(bool Success, string Message)> ForwardProcesswiseRowAsync(int pppEntryId, string userName, string machineName);
        Task<(bool Success, string Message)> MoveProcesswiseToSemiFinishAsync(int pppEntryId, int qty, string? remarks, string userName, string machineName);
        Task<(bool Success, string Message)> MoveMultipleProcesswiseToSemiFinishAsync(List<(int PppEntryId, int Qty)> items, string? remarks, string userName, string machineName);

        // Phase 4: Parts QC
        Task<List<PartsProcesswiseRow>> GetPartsQcQueueAsync(string? custCode = null, string? orderNo = null, bool includeApproved = false);
        Task<List<PartsProcesswiseRow>> GetPartsQcDashboardAsync(DateTime fromDate, DateTime toDate, string? custCode = null, string? orderNo = null, string? partId = null, string? mainItemId = null, string? deptId = null, int? processId = null);
        Task<List<PartsLookupItem>> GetDepartmentsLookupAsync();
        Task<List<PartsLookupItem>> GetMainItemsCatalogLookupAsync();
        Task<(bool Success, string Message)> AcceptPartsQcRowAsync(int pppEntryId, string userName, string machineName);
        Task<(bool Success, string Message)> AcceptSelectedQcRowsAsync(List<int> entryIds, string userName, string machineName);
        Task<(bool Success, string Message)> RejectSelectedQcRowsAsync(List<int> entryIds);
        Task<(bool Success, string Message)> ApprovePartsQcAsync(int pppEntryId, int rejectionQc, int reworkQc, DateTime qcDate, string userName, string machineName);
        Task<(bool Success, string Message)> ForwardSelectedQcRowsAsync(List<int> entryIds, string userName, string machineName);

        // Phase 4: Semi-Finish Stock & Shelf Placement
        Task<List<PartsSemiFinishPendingRow>> GetPendingSemiFinishMovesAsync();
        Task<List<PartsShelfLookup>> GetStoreShelfsLookupAsync();
        Task<(bool Success, string Message)> PlaceSemiFinishOnShelfAsync(int mtsRefId, int shelfRefId, int qty, DateTime placeDate, string userName, string machineName);
        Task<List<PartsSemiFinishStockRow>> GetSemiFinishStockSummaryAsync();
        Task<List<PartsSemiFinishShelfStockRow>> GetSemiFinishStockShelfwiseAsync();

        // Phase 4: Main Item Assembly & Finish Stock
        Task<List<PartsAssemblyReadyRow>> GetAssemblyReadyPartsAsync(string? custCode = null, string? orderNo = null);
        Task<(bool Success, string Message)> AssembleMainItemAsync(int pwoiRefId, string mainItemId, int mainQty, DateTime assemblyDate, string? remarks, List<(int PpaRefId, int ConsumeQty)> consumedParts, string userName, string machineName);
        Task<List<PartsMainItemLedgerRow>> GetAssembledMainItemsLedgerAsync(DateTime? fromDate = null, DateTime? toDate = null);
        Task<List<PartsFinishStockRow>> GetPartsFinishStockAsync();

        // Phase 5: Machine/Emp/RM Batch Header, Skip Process, SF Adjustment, Finish Adjustment & Opening Stock
        Task<List<PartsMachineLookup>> GetMachinesLookupAsync();
        Task<List<PartsEmployeeLookup>> GetEmployeesLookupAsync();
        Task<List<PartsRmLookup>> GetPartsRmLookupAsync();
        Task<List<PartsRmLookup>> GetPartRmComponentsAsync(string partId);
        Task<(bool Success, string Message)> StartPartProductionBatchDetailedAsync(
            int pwoipRefId, int qty, DateTime prodDate, int? faRefId, string? empId, int? rmId, int qtyRm, string userName, string machineName);
        Task<(bool Success, string Message)> SkipProcesswiseStepAsync(int pppEntryId, int newProcessId, string userName, string machineName);
        Task<List<PartsSfPlacementAvailableRow>> GetAvailableSfPlacementsForPartAsync(string? partId = null);
        Task<List<(int ProcessID, string ProcessName)>> GetPartProcessesLookupAsync(string partId);
        Task<List<PartsLookupItem>> GetMainItemsForPartLookupAsync(string partId);
        Task<Dictionary<string, int>> GetMainItemPartBomRatiosAsync(string mainItemId);
        Task<(bool Success, string Message)> SaveSfToProductionAdjustmentAsync(
            int pwoipRefId, List<(int MtsfpRefId, int Qty)> shelfAllocations, string userName, string machineName, int targetProcessId = 0);
        Task<List<PartsSfAdjustmentHistoryRow>> GetSfAdjustmentHistoryAsync();
        Task<List<PartsMainItemForAdjustmentRow>> GetMainItemsForAdjustmentAsync(string? search = null);
        Task<(bool Success, string Message)> SaveMainItemAdjustmentAsync(
            int pmiRefId, int qtyClosed, int qtyStock, DateTime adjDate, string userName, string machineName);
        Task<List<PartsMainItemAdjustmentHistoryRow>> GetMainItemAdjustmentHistoryAsync();
        Task<(bool Success, string Message)> SaveSemiFinishOpeningStockAsync(
            string partId, int processId, int shelfRefId, int qty, DateTime openDate, string? remarks, string userName, string machineName, string? mainItemId = null);
        Task<List<PartsSfOpeningRow>> GetSemiFinishOpeningStockListAsync();
        Task<(bool Success, string Message)> UpdateSemiFinishOpeningStockQtyAsync(int placementId, int newQty);
        Task<(bool Success, string Message)> DeleteSemiFinishOpeningStockAsync(int placementId);
        Task<(bool Success, string Message)> SaveFinishOpeningStockAsync(
            string mainItemId, int qty, DateTime openDate, string? remarks, string userName, string machineName, int shelfRefId = 0);
        Task<List<PartsFinishPendingPlacementRow>> GetPendingFinishPlacementsAsync();
        Task<(bool Success, string Message)> PlaceFinishStockOnShelfAsync(int pmiaRefId, int shelfRefId, int qty, DateTime placeDate, string userName, string machineName);
        Task<List<PartsFinishShelfStockRow>> GetFinishStockShelfwiseAsync(string? mainItemId = null);
        Task<List<PartsWorkOrderItemForFinishAdjRow>> GetWorkOrderItemsForFinishAdjustmentAsync(string? search = null);
        Task<(bool Success, string Message)> SaveFinishToWorkOrderAdjustmentAsync(
            int pwoiRefId, List<(int PmiaspRefId, int Qty)> shelfAllocations, string userName, string machineName);
        Task<List<PartsWoFinishAdjHistoryRow>> GetWoFinishAdjustmentHistoryAsync();
    }
}
