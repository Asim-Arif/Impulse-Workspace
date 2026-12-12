using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Parts;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Services.Setup;

namespace Impulse.Services.Parts
{
    public class PartsService : IPartsService
    {
        private readonly IPartsDataAccess _da;
        private readonly IAuditLogService _auditLog;

        public PartsService(IPartsDataAccess da, IAuditLogService auditLog)
        {
            _da = da;
            _auditLog = auditLog;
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
        public Task<List<string>> GetAllOrdersLookupAsync() => _da.GetAllOrdersLookupAsync();

        public Task<List<PartsWorkOrderListRow>> GetWorkOrdersAsync(string? custCode = null, string? orderNo = null, DateTime? fromDate = null, DateTime? toDate = null, string? statusFilter = null)
            => _da.GetWorkOrdersAsync(custCode, orderNo, fromDate, toDate, statusFilter);
        public Task<int> GetFirstWorkOrderItemIdAsync(int workOrderId) => _da.GetFirstWorkOrderItemIdAsync(workOrderId);
        public Task<PartsWorkOrderDto?> GetWorkOrderByIdAsync(int workOrderId) => _da.GetWorkOrderByIdAsync(workOrderId);
        public Task<List<PartsWorkOrderItemPartDto>> GetWorkOrderPartsStatusAsync(int workOrderId) => _da.GetWorkOrderPartsStatusAsync(workOrderId);
        public Task<List<PartsOrderItemForWoDto>> GetOrderItemsForWorkOrderAsync(string orderNo) => _da.GetOrderItemsForWorkOrderAsync(orderNo);
        public Task<List<PartsWorkOrderItemPartDto>> ExplodeMainItemBomAsync(string mainItemId, int mainQty) => _da.ExplodeMainItemBomAsync(mainItemId, mainQty);
        public async Task<int> SaveWorkOrderAsync(PartsWorkOrderDto dto)
        {
            bool isEdit = dto.EntryID > 0;
            PartsWorkOrderDto? before = isEdit ? await _da.GetWorkOrderByIdAsync(dto.EntryID) : null;
            int id = await _da.SaveWorkOrderAsync(dto);
            if (id > 0)
            {
                string key = $"WO-#{id}";
                if (isEdit)
                    await _auditLog.LogUpdateAsync("Parts", "Parts_Work_Orders", key, before, dto, $"Updated Parts Work Order {key} (Order: {dto.OrderNo})");
                else
                    await _auditLog.LogCreateAsync("Parts", "Parts_Work_Orders", key, dto, $"Created Parts Work Order {key} (Order: {dto.OrderNo})");
            }
            return id;
        }
        public async Task<(bool Success, string Message)> DeleteWorkOrderAsync(int workOrderId)
        {
            var before = await _da.GetWorkOrderByIdAsync(workOrderId);
            var res = await _da.DeleteWorkOrderAsync(workOrderId);
            if (res.Success)
            {
                await _auditLog.LogDeleteAsync("Parts", "Parts_Work_Orders", $"WO-#{workOrderId}", before, $"Deleted Parts Work Order WO-#{workOrderId}");
            }
            return res;
        }

        // Phase 4: Shop-Floor Parts Production, QC, Semi-Finish & Assembly
        public Task<List<PartsProductionWorkOrderPartRow>> GetWorkOrderPartsReadyForProductionAsync(string? custCode = null, string? orderNo = null)
            => _da.GetWorkOrderPartsReadyForProductionAsync(custCode, orderNo);
        public Task<(bool Success, string Message)> StartPartProductionBatchAsync(int pwoipRefId, int qty, DateTime prodDate, string userName, string machineName)
            => _da.StartPartProductionBatchAsync(pwoipRefId, qty, prodDate, userName, machineName);
        public Task<List<PartsProcesswiseRow>> GetProcesswiseProductionAsync(string? custCode = null, string? orderNo = null, int? processId = null, bool onlyActive = true, DateTime? fromDate = null, DateTime? toDate = null)
            => _da.GetProcesswiseProductionAsync(custCode, orderNo, processId, onlyActive, fromDate, toDate);
        public Task<List<(int ProcessID, string ProcessName)>> GetPartsProcessesLookupAsync()
            => _da.GetPartsProcessesLookupAsync();
        public Task<List<(int ProcessID, string ProcessName)>> GetPartSubsequentProcessesLookupAsync(string partId, int currentProcessId)
            => _da.GetPartSubsequentProcessesLookupAsync(partId, currentProcessId);
        public Task<(bool Success, string Message)> AcceptProcesswiseRowAsync(int pppEntryId, string userName, string machineName)
            => _da.AcceptProcesswiseRowAsync(pppEntryId, userName, machineName);
        public Task<(bool Success, string Message)> AcceptSelectedProcesswiseRowsAsync(List<int> entryIds, string userName, string machineName)
            => _da.AcceptSelectedProcesswiseRowsAsync(entryIds, userName, machineName);
        public Task<(bool Success, string Message)> RejectSelectedProcesswiseRowsAsync(List<int> entryIds)
            => _da.RejectSelectedProcesswiseRowsAsync(entryIds);
        public Task<(bool Success, string Message)> UpdateProcesswiseProgressAsync(int pppEntryId, int qty, int rejection, int rework, DateTime prodDate, string userName, string machineName)
            => _da.UpdateProcesswiseProgressAsync(pppEntryId, qty, rejection, rework, prodDate, userName, machineName);
        public Task<(bool Success, string Message)> ForwardProcesswiseRowAsync(int pppEntryId, string userName, string machineName)
            => _da.ForwardProcesswiseRowAsync(pppEntryId, userName, machineName);
        public Task<(bool Success, string Message)> MoveProcesswiseToSemiFinishAsync(int pppEntryId, int qty, string? remarks, string userName, string machineName)
            => _da.MoveProcesswiseToSemiFinishAsync(pppEntryId, qty, remarks, userName, machineName);
        public Task<(bool Success, string Message)> MoveMultipleProcesswiseToSemiFinishAsync(List<(int PppEntryId, int Qty)> items, string? remarks, string userName, string machineName)
            => _da.MoveMultipleProcesswiseToSemiFinishAsync(items, remarks, userName, machineName);

        public Task<List<PartsProcesswiseRow>> GetPartsQcQueueAsync(string? custCode = null, string? orderNo = null, bool includeApproved = false)
            => _da.GetPartsQcQueueAsync(custCode, orderNo, includeApproved);
        public Task<List<PartsProcesswiseRow>> GetPartsQcDashboardAsync(DateTime fromDate, DateTime toDate, string? custCode = null, string? orderNo = null, string? partId = null, string? mainItemId = null, string? deptId = null, int? processId = null)
            => _da.GetPartsQcDashboardAsync(fromDate, toDate, custCode, orderNo, partId, mainItemId, deptId, processId);
        public Task<List<PartsLookupItem>> GetDepartmentsLookupAsync() => _da.GetDepartmentsLookupAsync();
        public Task<List<PartsLookupItem>> GetMainItemsCatalogLookupAsync() => _da.GetMainItemsCatalogLookupAsync();
        public Task<(bool Success, string Message)> AcceptPartsQcRowAsync(int pppEntryId, string userName, string machineName)
            => _da.AcceptPartsQcRowAsync(pppEntryId, userName, machineName);
        public Task<(bool Success, string Message)> AcceptSelectedQcRowsAsync(List<int> entryIds, string userName, string machineName)
            => _da.AcceptSelectedQcRowsAsync(entryIds, userName, machineName);
        public Task<(bool Success, string Message)> RejectSelectedQcRowsAsync(List<int> entryIds)
            => _da.RejectSelectedQcRowsAsync(entryIds);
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
        public async Task<(bool Success, string Message)> AssembleMainItemAsync(int pwoiRefId, string mainItemId, int mainQty, DateTime assemblyDate, string? remarks, List<(int PpaRefId, int ConsumeQty)> consumedParts, string userName, string machineName)
        {
            var res = await _da.AssembleMainItemAsync(pwoiRefId, mainItemId, mainQty, assemblyDate, remarks, consumedParts, userName, machineName);
            if (res.Success)
            {
                await _auditLog.LogCreateAsync("Parts", "Parts_Main_Items_Assembled", mainItemId,
                    new Dictionary<string, object?> { ["PWOI_RefID"] = pwoiRefId, ["MainItemID"] = mainItemId, ["MainQty"] = mainQty, ["AssemblyDate"] = assemblyDate, ["PartsConsumed"] = consumedParts?.Count ?? 0, ["Remarks"] = remarks },
                    $"Assembled {mainQty:N0} pcs of Main Item '{mainItemId}' (WO Item #{pwoiRefId})");
            }
            return res;
        }
        public Task<List<PartsMainItemLedgerRow>> GetAssembledMainItemsLedgerAsync(DateTime? fromDate = null, DateTime? toDate = null)
            => _da.GetAssembledMainItemsLedgerAsync(fromDate, toDate);
        public Task<List<PartsFinishStockRow>> GetPartsFinishStockAsync()
            => _da.GetPartsFinishStockAsync();

        // Phase 5
        public Task<List<PartsMachineLookup>> GetMachinesLookupAsync() => _da.GetMachinesLookupAsync();
        public Task<List<PartsEmployeeLookup>> GetEmployeesLookupAsync() => _da.GetEmployeesLookupAsync();
        public Task<List<PartsRmLookup>> GetPartsRmLookupAsync() => _da.GetPartsRmLookupAsync();
        public Task<List<PartsRmLookup>> GetPartRmComponentsAsync(string partId) => _da.GetPartRmComponentsAsync(partId);
        public Task<(bool Success, string Message)> StartPartProductionBatchDetailedAsync(
            int pwoipRefId, int qty, DateTime prodDate, int? faRefId, string? empId, int? rmId, int qtyRm, string userName, string machineName)
            => _da.StartPartProductionBatchDetailedAsync(pwoipRefId, qty, prodDate, faRefId, empId, rmId, qtyRm, userName, machineName);
        public async Task<(bool Success, string Message)> SkipProcesswiseStepAsync(int pppEntryId, int newProcessId, string userName, string machineName)
        {
            var res = await _da.SkipProcesswiseStepAsync(pppEntryId, newProcessId, userName, machineName);
            if (res.Success)
            {
                await _auditLog.LogActionAsync("Parts", "Parts_Production_Processwise", $"#{pppEntryId}", "Update",
                    $"Skipped process on Parts batch #{pppEntryId} to Process #{newProcessId}",
                    null, new Dictionary<string, object?> { ["EntryID"] = pppEntryId, ["NewProcessID"] = newProcessId });
            }
            return res;
        }
        public Task<List<PartsSfPlacementAvailableRow>> GetAvailableSfPlacementsForPartAsync(string? partId = null)
            => _da.GetAvailableSfPlacementsForPartAsync(partId);
        public Task<List<(int ProcessID, string ProcessName)>> GetPartProcessesLookupAsync(string partId)
            => _da.GetPartProcessesLookupAsync(partId);
        public Task<List<PartsLookupItem>> GetMainItemsForPartLookupAsync(string partId)
            => _da.GetMainItemsForPartLookupAsync(partId);
        public Task<Dictionary<string, int>> GetMainItemPartBomRatiosAsync(string mainItemId)
            => _da.GetMainItemPartBomRatiosAsync(mainItemId);
        public async Task<(bool Success, string Message)> SaveSfToProductionAdjustmentAsync(
            int pwoipRefId, List<(int MtsfpRefId, int Qty)> shelfAllocations, string userName, string machineName, int targetProcessId = 0)
        {
            var res = await _da.SaveSfToProductionAdjustmentAsync(pwoipRefId, shelfAllocations, userName, machineName, targetProcessId);
            if (res.Success)
            {
                int totalQty = shelfAllocations?.Sum(x => x.Qty) ?? 0;
                await _auditLog.LogCreateAsync("Parts", "Parts_SF_Adjustment", $"PWOIP-#{pwoipRefId}",
                    new Dictionary<string, object?> { ["PWOIP_RefID"] = pwoipRefId, ["TotalQty"] = totalQty, ["TargetProcessID"] = targetProcessId },
                    $"Adjusted {totalQty:N0} pcs from Parts SF Stock into Production (WO Part #{pwoipRefId})");
            }
            return res;
        }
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
            string partId, int processId, int shelfRefId, int qty, DateTime openDate, string? remarks, string userName, string machineName, string? mainItemId = null)
            => _da.SaveSemiFinishOpeningStockAsync(partId, processId, shelfRefId, qty, openDate, remarks, userName, machineName, mainItemId);
        public Task<List<PartsSfOpeningRow>> GetSemiFinishOpeningStockListAsync()
            => _da.GetSemiFinishOpeningStockListAsync();
        public Task<(bool Success, string Message)> UpdateSemiFinishOpeningStockQtyAsync(int placementId, int newQty)
            => _da.UpdateSemiFinishOpeningStockQtyAsync(placementId, newQty);
        public Task<(bool Success, string Message)> DeleteSemiFinishOpeningStockAsync(int placementId)
            => _da.DeleteSemiFinishOpeningStockAsync(placementId);
        public Task<(bool Success, string Message)> SaveFinishOpeningStockAsync(
            string mainItemId, int qty, DateTime openDate, string? remarks, string userName, string machineName, int shelfRefId = 0)
            => _da.SaveFinishOpeningStockAsync(mainItemId, qty, openDate, remarks, userName, machineName, shelfRefId);
        public Task<List<PartsFinishPendingPlacementRow>> GetPendingFinishPlacementsAsync()
            => _da.GetPendingFinishPlacementsAsync();
        public Task<(bool Success, string Message)> PlaceFinishStockOnShelfAsync(int pmiaRefId, int shelfRefId, int qty, DateTime placeDate, string userName, string machineName)
            => _da.PlaceFinishStockOnShelfAsync(pmiaRefId, shelfRefId, qty, placeDate, userName, machineName);
        public Task<List<PartsFinishShelfStockRow>> GetFinishStockShelfwiseAsync(string? mainItemId = null)
            => _da.GetFinishStockShelfwiseAsync(mainItemId);
        public Task<List<PartsWorkOrderItemForFinishAdjRow>> GetWorkOrderItemsForFinishAdjustmentAsync(string? search = null)
            => _da.GetWorkOrderItemsForFinishAdjustmentAsync(search);
        public async Task<(bool Success, string Message)> SaveFinishToWorkOrderAdjustmentAsync(
            int pwoiRefId, List<(int PmiaspRefId, int Qty)> shelfAllocations, string userName, string machineName)
        {
            var res = await _da.SaveFinishToWorkOrderAdjustmentAsync(pwoiRefId, shelfAllocations, userName, machineName);
            if (res.Success)
            {
                int totalQty = shelfAllocations?.Sum(x => x.Qty) ?? 0;
                await _auditLog.LogCreateAsync("Parts", "P_M_I_W_O_I_Adjustment", $"PWOI-#{pwoiRefId}",
                    new Dictionary<string, object?> { ["PWOI_RefID"] = pwoiRefId, ["TotalQty"] = totalQty },
                    $"Pulled {totalQty:N0} pcs from Parts Finish Stock to Work Order Item #{pwoiRefId}");
            }
            return res;
        }
        public Task<List<PartsWoFinishAdjHistoryRow>> GetWoFinishAdjustmentHistoryAsync()
            => _da.GetWoFinishAdjustmentHistoryAsync();
    }
}
