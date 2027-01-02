using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class MakerRcvListService : IMakerRcvListService
    {
        private readonly IMakerRcvListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public MakerRcvListService(IMakerRcvListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<(List<MakerRcvListItem> Items, string ReportSql)> GetListAsync(MakerRcvListFilter filter) => _dataAccess.GetListAsync(filter);
        public Task<List<LookupItemInt>> GetMakersAsync() => _dataAccess.GetMakersAsync();
        public Task<List<LookupItemString>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();
        public Task<List<LookupItemString>> GetItemCategoriesAsync() => _dataAccess.GetItemCategoriesAsync();
        public Task<List<LookupItemInt>> GetItemGroupsAsync() => _dataAccess.GetItemGroupsAsync();
        public Task<List<LookupItemString>> GetItemsAsync() => _dataAccess.GetItemsAsync();
        public Task<List<LookupItemInt>> GetProcessesAsync() => _dataAccess.GetProcessesAsync();
        public async Task<bool> DeleteReceivingAsync(long vrdEntryId, string userName, string machineName)
        {
            var ok = await _dataAccess.DeleteReceivingAsync(vrdEntryId, userName, machineName);
            if (ok)
                await _auditLog.LogDeleteAsync("Production", "VendRcvdDetail", vrdEntryId.ToString(), new { VrdEntryId = vrdEntryId, UserName = userName }, $"Deleted maker receiving entry #{vrdEntryId}");
            return ok;
        }

        public async Task<bool> CloseLotAsync(string lotNo, string userName, string machineName)
        {
            var ok = await _dataAccess.CloseLotAsync(lotNo, userName, machineName);
            if (ok)
                await _auditLog.LogActionAsync("Production", "Lots_Closed", lotNo, "Close", $"Closed lot #{lotNo}");
            return ok;
        }

        public async Task<(bool Success, string Message)> MarkMoveToStoreAsync(long vrdEntryId, string userName, string machineName)
        {
            var res = await _dataAccess.MarkMoveToStoreAsync(vrdEntryId, userName, machineName);
            if (res.Success)
                await _auditLog.LogActionAsync("Production", "VendRcvdDetail", vrdEntryId.ToString(), "Transfer", $"Marked receiving #{vrdEntryId} move-to-store: {res.Message}");
            return res;
        }

        public async Task<bool> UpdateManualPTCNoAsync(string lotNo, string manualPTCNo)
        {
            var ok = await _dataAccess.UpdateManualPTCNoAsync(lotNo, manualPTCNo);
            if (ok)
                await _auditLog.LogUpdateAsync("Production", "Lots_List", lotNo, null, new { LotNo = lotNo, ManualPTCNo = manualPTCNo }, $"Updated Manual PTC No for lot #{lotNo} to {manualPTCNo}");
            return ok;
        }
        public Task<int> CheckIssuanceExistsAsync(long vrdEntryId) => _dataAccess.CheckIssuanceExistsAsync(vrdEntryId);
        public Task<int> CheckLotSplitExistsAsync(long vrdEntryId) => _dataAccess.CheckLotSplitExistsAsync(vrdEntryId);
        public Task<int> CheckBillingExistsAsync(long vrdEntryId) => _dataAccess.CheckBillingExistsAsync(vrdEntryId);
        public Task<bool> GetUserRightAsync(string rightName, string userName) => _dataAccess.GetUserRightAsync(rightName, userName);

        // Split / Transfer Lot lookups
        public Task<List<LookupItemString>> GetDistinctCustomerCodesAsync() => _dataAccess.GetDistinctCustomerCodesAsync();
        public Task<List<OrderLookupItem>> GetOrdersForCustomerAsync(string custCode, string? itemCode = null) => _dataAccess.GetOrdersForCustomerAsync(custCode, itemCode);
        public Task<List<LookupItemString>> GetArticlesForOrderAsync(string orderNo) => _dataAccess.GetArticlesForOrderAsync(orderNo);
        public Task<List<StoreLookupItem>> GetStoresAsync() => _dataAccess.GetStoresAsync();
        public Task<List<ShelfLookupItem>> GetShelvesByStoreAsync(int storeRefId) => _dataAccess.GetShelvesByStoreAsync(storeRefId);
        public Task<string> GetShelfRemarksAsync(string itemCode, int processId, int shelfRefId) => _dataAccess.GetShelfRemarksAsync(itemCode, processId, shelfRefId);

        // Split / Transfer Lot transactions
        public async Task<bool> ChangeOrderNoAsync(ChangeOrderNoRequest request)
        {
            var ok = await _dataAccess.ChangeOrderNoAsync(request);
            if (ok)
                await _auditLog.LogActionAsync("Production", "VendRcvdDetail", request.LotNo, "Transfer", $"Changed order for lot #{request.LotNo} from {request.FromOrderNo} to {request.ToOrderNo} (Qty: {request.OriginalQty})", null, request);
            return ok;
        }

        public async Task<string> SplitLotAsync(SplitLotRequest request)
        {
            var newLotNo = await _dataAccess.SplitLotAsync(request);
            if (!string.IsNullOrWhiteSpace(newLotNo))
                await _auditLog.LogActionAsync("Production", "LotTransferDetails", request.OriginalLotNo, "Split", $"Split lot #{request.OriginalLotNo} -> new lot #{newLotNo} (SplitQty: {request.SplitQty}, ToOrder: {request.SplitOrderNo})", null, new { request.EntryID, request.OriginalLotNo, NewLotNo = newLotNo, request.FromOrderNo, request.SplitOrderNo, request.SplitItemCode, request.SplitQty, request.Remarks });
            return newLotNo;
        }

        public async Task<bool> TransferToSFStockAsync(TransferSFStockRequest request)
        {
            var ok = await _dataAccess.TransferToSFStockAsync(request);
            if (ok)
                await _auditLog.LogActionAsync("Production", "StockOrderOpening", request.LotNo, "Transfer", $"Transferred lot #{request.LotNo} ({request.ItemCode}, Qty: {request.TransferQty}) to Semi-Finish Stock", null, request);
            return ok;
        }

        // Inspection Data
        public Task<InspectionDataDto> GetInspectionDataAsync(long vrdEntryId) => _dataAccess.GetInspectionDataAsync(vrdEntryId);
        public Task<List<InspectionParameterItem>> GetProcessInspectionParametersAsync(int processId) => _dataAccess.GetProcessInspectionParametersAsync(processId);
        public async Task<bool> SaveInspectionDataAsync(SaveInspectionRequest request)
        {
            var ok = await _dataAccess.SaveInspectionDataAsync(request);
            if (ok)
                await _auditLog.LogUpdateAsync("Production", "VendRcvdDetailInspection", request.VRD_RefID.ToString(), null, new { request.VRD_RefID, request.DT, request.LotStatus, request.Disposation, request.Comments, ParameterCount = request.Parameters?.Count ?? 0 }, $"Saved lot inspection for VRD #{request.VRD_RefID} ({(request.LotStatus ? "Fail" : "Pass")})");
            return ok;
        }

        // Rejection Gate-Pass
        public Task<long> GetRejectionGatePassWastageCountAsync(IEnumerable<long> vendReceivedEntryIds) => _dataAccess.GetRejectionGatePassWastageCountAsync(vendReceivedEntryIds);
    }
}


