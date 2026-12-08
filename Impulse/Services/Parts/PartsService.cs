using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Parts;
using DataAccessLibrary.Models.ViewModels.Parts;

namespace Impulse.Services.Parts
{
    public class PartsService : IPartsService
    {
        private readonly IPartsDataAccess _da;

        public PartsService(IPartsDataAccess da)
        {
            _da = da;
        }

        public Task<List<PartsVariableGroupDto>> GetVariableGroupsAsync() => _da.GetVariableGroupsAsync();
        public Task<int> SaveVariableGroupAsync(PartsVariableGroupDto dto) => _da.SaveVariableGroupAsync(dto);
        public Task<(bool CanDelete, string Reason)> DeleteVariableGroupAsync(int entryId) => _da.DeleteVariableGroupAsync(entryId);
        public Task<List<PartsLookupItem>> GetPartsCatalogLookupAsync() => _da.GetPartsCatalogLookupAsync();
        public Task<List<PartsLookupItem>> GetMainItemsWithBomLookupAsync() => _da.GetMainItemsWithBomLookupAsync();

        public Task<List<PartsOrderListRow>> GetPartsOrderListAsync(string? custCode = null, string? statusFilter = null, DateTime? fromDate = null, DateTime? toDate = null)
            => _da.GetPartsOrderListAsync(custCode, statusFilter, fromDate, toDate);
        public Task<List<string>> GetCustomersLookupAsync() => _da.GetCustomersLookupAsync();
        public Task<List<string>> GetOrdersByCustomerAsync(string custCode) => _da.GetOrdersByCustomerAsync(custCode);

        public Task<List<PartsWorkOrderListRow>> GetWorkOrdersAsync(string? custCode = null, string? orderNo = null, DateTime? fromDate = null, DateTime? toDate = null)
            => _da.GetWorkOrdersAsync(custCode, orderNo, fromDate, toDate);
        public Task<PartsWorkOrderDto?> GetWorkOrderByIdAsync(int workOrderId) => _da.GetWorkOrderByIdAsync(workOrderId);
        public Task<List<PartsWorkOrderItemPartDto>> GetWorkOrderPartsStatusAsync(int workOrderId) => _da.GetWorkOrderPartsStatusAsync(workOrderId);
        public Task<List<PartsOrderItemForWoDto>> GetOrderItemsForWorkOrderAsync(string orderNo) => _da.GetOrderItemsForWorkOrderAsync(orderNo);
        public Task<List<PartsWorkOrderItemPartDto>> ExplodeMainItemBomAsync(string mainItemId, int mainQty) => _da.ExplodeMainItemBomAsync(mainItemId, mainQty);
        public Task<int> SaveWorkOrderAsync(PartsWorkOrderDto dto) => _da.SaveWorkOrderAsync(dto);
        public Task<(bool Success, string Message)> DeleteWorkOrderAsync(int workOrderId) => _da.DeleteWorkOrderAsync(workOrderId);

        // Phase 4: Shop-Floor Parts Production, QC, Semi-Finish & Assembly
        public Task<List<PartsProductionWorkOrderPartRow>> GetWorkOrderPartsReadyForProductionAsync(string? custCode = null, string? orderNo = null)
            => _da.GetWorkOrderPartsReadyForProductionAsync(custCode, orderNo);
        public Task<(bool Success, string Message)> StartPartProductionBatchAsync(int pwoipRefId, int qty, DateTime prodDate, string userName, string machineName)
            => _da.StartPartProductionBatchAsync(pwoipRefId, qty, prodDate, userName, machineName);
        public Task<List<PartsProcesswiseRow>> GetProcesswiseProductionAsync(string? custCode = null, string? orderNo = null, int? processId = null, bool onlyActive = true)
            => _da.GetProcesswiseProductionAsync(custCode, orderNo, processId, onlyActive);
        public Task<List<(int ProcessID, string ProcessName)>> GetPartsProcessesLookupAsync()
            => _da.GetPartsProcessesLookupAsync();
        public Task<(bool Success, string Message)> AcceptProcesswiseRowAsync(int pppEntryId, string userName, string machineName)
            => _da.AcceptProcesswiseRowAsync(pppEntryId, userName, machineName);
        public Task<(bool Success, string Message)> UpdateProcesswiseProgressAsync(int pppEntryId, int qty, int rejection, int rework, DateTime prodDate, string userName, string machineName)
            => _da.UpdateProcesswiseProgressAsync(pppEntryId, qty, rejection, rework, prodDate, userName, machineName);
        public Task<(bool Success, string Message)> ForwardProcesswiseRowAsync(int pppEntryId, string userName, string machineName)
            => _da.ForwardProcesswiseRowAsync(pppEntryId, userName, machineName);
        public Task<(bool Success, string Message)> MoveProcesswiseToSemiFinishAsync(int pppEntryId, int qty, string? remarks, string userName, string machineName)
            => _da.MoveProcesswiseToSemiFinishAsync(pppEntryId, qty, remarks, userName, machineName);

        public Task<List<PartsProcesswiseRow>> GetPartsQcQueueAsync(string? custCode = null, string? orderNo = null, bool includeApproved = false)
            => _da.GetPartsQcQueueAsync(custCode, orderNo, includeApproved);
        public Task<List<PartsProcesswiseRow>> GetPartsQcDashboardAsync(DateTime fromDate, DateTime toDate, string? custCode = null, string? orderNo = null, string? partId = null, string? mainItemId = null, string? deptId = null, int? processId = null)
            => _da.GetPartsQcDashboardAsync(fromDate, toDate, custCode, orderNo, partId, mainItemId, deptId, processId);
        public Task<List<PartsLookupItem>> GetDepartmentsLookupAsync() => _da.GetDepartmentsLookupAsync();
        public Task<List<PartsLookupItem>> GetMainItemsCatalogLookupAsync() => _da.GetMainItemsCatalogLookupAsync();
        public Task<(bool Success, string Message)> AcceptPartsQcRowAsync(int pppEntryId, string userName, string machineName)
            => _da.AcceptPartsQcRowAsync(pppEntryId, userName, machineName);
        public Task<(bool Success, string Message)> ApprovePartsQcAsync(int pppEntryId, int rejectionQc, int reworkQc, DateTime qcDate, string userName, string machineName)
            => _da.ApprovePartsQcAsync(pppEntryId, rejectionQc, reworkQc, qcDate, userName, machineName);
        public Task<(bool Success, string Message)> ForwardSelectedQcRowsAsync(List<int> entryIds, string userName, string machineName)
            => _da.ForwardSelectedQcRowsAsync(entryIds, userName, machineName);

        public Task<List<PartsSemiFinishPendingRow>> GetPendingSemiFinishMovesAsync()
            => _da.GetPendingSemiFinishMovesAsync();
        public Task<List<PartsShelfLookup>> GetStoreShelfsLookupAsync()
            => _da.GetStoreShelfsLookupAsync();
        public Task<(bool Success, string Message)> PlaceSemiFinishOnShelfAsync(int mtsRefId, int shelfRefId, int qty, DateTime placeDate, string userName, string machineName)
            => _da.PlaceSemiFinishOnShelfAsync(mtsRefId, shelfRefId, qty, placeDate, userName, machineName);
        public Task<List<PartsSemiFinishStockRow>> GetSemiFinishStockSummaryAsync()
            => _da.GetSemiFinishStockSummaryAsync();
        public Task<List<PartsSemiFinishShelfStockRow>> GetSemiFinishStockShelfwiseAsync()
            => _da.GetSemiFinishStockShelfwiseAsync();

        public Task<List<PartsAssemblyReadyRow>> GetAssemblyReadyPartsAsync(string? custCode = null, string? orderNo = null)
            => _da.GetAssemblyReadyPartsAsync(custCode, orderNo);
        public Task<(bool Success, string Message)> AssembleMainItemAsync(int pwoiRefId, string mainItemId, int mainQty, DateTime assemblyDate, string? remarks, List<(int PpaRefId, int ConsumeQty)> consumedParts, string userName, string machineName)
            => _da.AssembleMainItemAsync(pwoiRefId, mainItemId, mainQty, assemblyDate, remarks, consumedParts, userName, machineName);
        public Task<List<PartsMainItemLedgerRow>> GetAssembledMainItemsLedgerAsync(DateTime? fromDate = null, DateTime? toDate = null)
            => _da.GetAssembledMainItemsLedgerAsync(fromDate, toDate);
        public Task<List<PartsFinishStockRow>> GetPartsFinishStockAsync()
            => _da.GetPartsFinishStockAsync();

        // Phase 5
        public Task<List<PartsMachineLookup>> GetMachinesLookupAsync() => _da.GetMachinesLookupAsync();
        public Task<List<PartsEmployeeLookup>> GetEmployeesLookupAsync() => _da.GetEmployeesLookupAsync();
        public Task<List<PartsRmLookup>> GetPartsRmLookupAsync() => _da.GetPartsRmLookupAsync();
        public Task<(bool Success, string Message)> StartPartProductionBatchDetailedAsync(
            int pwoipRefId, int qty, DateTime prodDate, int? faRefId, string? empId, int? rmId, int qtyRm, string userName, string machineName)
            => _da.StartPartProductionBatchDetailedAsync(pwoipRefId, qty, prodDate, faRefId, empId, rmId, qtyRm, userName, machineName);
        public Task<(bool Success, string Message)> SkipProcesswiseStepAsync(int pppEntryId, int newProcessId, string userName, string machineName)
            => _da.SkipProcesswiseStepAsync(pppEntryId, newProcessId, userName, machineName);
        public Task<List<PartsSfPlacementAvailableRow>> GetAvailableSfPlacementsForPartAsync(string? partId = null)
            => _da.GetAvailableSfPlacementsForPartAsync(partId);
        public Task<(bool Success, string Message)> SaveSfToProductionAdjustmentAsync(
            int pwoipRefId, List<(int MtsfpRefId, int Qty)> shelfAllocations, string userName, string machineName)
            => _da.SaveSfToProductionAdjustmentAsync(pwoipRefId, shelfAllocations, userName, machineName);
        public Task<List<PartsSfAdjustmentHistoryRow>> GetSfAdjustmentHistoryAsync()
            => _da.GetSfAdjustmentHistoryAsync();
        public Task<List<PartsMainItemForAdjustmentRow>> GetMainItemsForAdjustmentAsync(string? search = null)
            => _da.GetMainItemsForAdjustmentAsync(search);
        public Task<(bool Success, string Message)> SaveMainItemAdjustmentAsync(
            int pmiRefId, int qtyClosed, int qtyStock, DateTime adjDate, string userName, string machineName)
            => _da.SaveMainItemAdjustmentAsync(pmiRefId, qtyClosed, qtyStock, adjDate, userName, machineName);
        public Task<List<PartsMainItemAdjustmentHistoryRow>> GetMainItemAdjustmentHistoryAsync()
            => _da.GetMainItemAdjustmentHistoryAsync();
        public Task<(bool Success, string Message)> SaveSemiFinishOpeningStockAsync(
            string partId, int processId, int shelfRefId, int qty, DateTime openDate, string? remarks, string userName, string machineName)
            => _da.SaveSemiFinishOpeningStockAsync(partId, processId, shelfRefId, qty, openDate, remarks, userName, machineName);
        public Task<(bool Success, string Message)> SaveFinishOpeningStockAsync(
            string mainItemId, int qty, DateTime openDate, string? remarks, string userName, string machineName)
            => _da.SaveFinishOpeningStockAsync(mainItemId, qty, openDate, remarks, userName, machineName);
    }
}
