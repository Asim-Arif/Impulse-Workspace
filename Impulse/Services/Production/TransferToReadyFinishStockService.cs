using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class TransferToReadyFinishStockService : ITransferToReadyFinishStockService
    {
        private readonly ITransferToReadyFinishStockDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public TransferToReadyFinishStockService(ITransferToReadyFinishStockDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<LookupItemInt>> GetMakersAsync() => _dataAccess.GetMakersAsync();
        public Task<List<LookupItemString>> GetArticlesAsync() => _dataAccess.GetArticlesAsync();
        public Task<List<StoreLookupDto>> GetStoresAsync() => _dataAccess.GetStoresAsync();
        public Task<List<ShelfLookupDto>> GetShelvesByStoreAsync(int storeId) => _dataAccess.GetShelvesByStoreAsync(storeId);
        public Task<string> GetShelfRemarksAsync(string itemId, int shelfRefId) => _dataAccess.GetShelfRemarksAsync(itemId, shelfRefId);
        public Task<List<ReadyFinishStockAvailableItem>> GetAvailableLotsAsync(ReadyFinishStockFilter filter) => _dataAccess.GetAvailableLotsAsync(filter);
        public async Task<PostTransferResult> PostTransferToReadyFinishAsync(PostTransferRequest request)
        {
            var res = await _dataAccess.PostTransferToReadyFinishAsync(request);
            if (res.Success)
            {
                await _auditLog.LogCreateAsync("Production", "TransferredToReadyFinishLots", request.ArticleId ?? "Transfer",
                    request,
                    $"Transferred {request.Items?.Count ?? 0} lot(s) to Ready Finish Stock (Item: {request.ArticleId}, Shelf #{request.SelectedShelfId})");
            }
            return res;
        }
    }
}
