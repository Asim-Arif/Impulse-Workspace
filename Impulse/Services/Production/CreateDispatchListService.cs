using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class CreateDispatchListService : ICreateDispatchListService
    {
        private readonly ICreateDispatchListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public CreateDispatchListService(ICreateDispatchListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<LookupItemString>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();
        public Task<List<string>> GetCountriesByCustomerAsync(string custCode) => _dataAccess.GetCountriesByCustomerAsync(custCode);
        public Task<List<LookupItemInt>> GetMakersAsync() => _dataAccess.GetMakersAsync();
        public Task<List<LookupItemString>> GetArticlesAsync() => _dataAccess.GetArticlesAsync();
        public Task<List<FinalizedLotItem>> GetAvailableFinalizedLotsAsync(DispatchListFilter filter) => _dataAccess.GetAvailableFinalizedLotsAsync(filter);
        public Task<string?> GetInnerLabelReportNameAsync(string custCode, string country, bool otherLabel = false, bool manualQty = false)
            => _dataAccess.GetInnerLabelReportNameAsync(custCode, country, otherLabel, manualQty);
        public Task<LoadedDispatchListForEdit?> GetDispatchListForEditAsync(long entryId) => _dataAccess.GetDispatchListForEditAsync(entryId);
        public async Task<SaveDispatchListResult> SaveDispatchListAsync(SaveDispatchListRequest request)
        {
            bool isUpdate = request.EntryID > 0;
            LoadedDispatchListForEdit? before = isUpdate ? await _dataAccess.GetDispatchListForEditAsync(request.EntryID) : null;

            var result = await _dataAccess.SaveDispatchListAsync(request);
            if (result.Success)
            {
                string key = !string.IsNullOrWhiteSpace(request.DispatchListNo)
                    ? $"{request.DispatchListNo} (#{result.DispatchListEntryID})"
                    : $"#{result.DispatchListEntryID}";

                int totalLines = request.Items?.Count ?? 0;
                decimal totalQty = request.Items?.Sum(x => x.Qty) ?? 0;
                int delLines = request.DeletedInnerIDs?.Count ?? 0;

                var newSnap = new Dictionary<string, object?>
                {
                    ["EntryID"] = result.DispatchListEntryID,
                    ["DispatchListNo"] = request.DispatchListNo,
                    ["CustCode"] = request.CustCode,
                    ["Country"] = request.Country,
                    ["LineCount"] = totalLines,
                    ["TotalQty"] = totalQty,
                    ["DeletedLines"] = delLines
                };

                if (isUpdate)
                {
                    var oldSnap = before == null ? null : new Dictionary<string, object?>
                    {
                        ["EntryID"] = before.EntryID,
                        ["DispatchListNo"] = before.DispatchListNo,
                        ["CustCode"] = before.CustCode,
                        ["Country"] = before.Country,
                        ["LineCount"] = before.Items?.Count ?? 0,
                        ["TotalQty"] = before.Items?.Sum(x => x.Qty) ?? 0,
                        ["DeletedLines"] = 0
                    };
                    await _auditLog.LogUpdateAsync("Production", "DispatchList", key, oldSnap, newSnap,
                        $"Updated Dispatch List '{request.DispatchListNo}' ({totalLines} box line(s), {totalQty:N0} pcs" + (delLines > 0 ? $", {delLines} removed)" : ")"));
                }
                else
                {
                    await _auditLog.LogCreateAsync("Production", "DispatchList", key, newSnap,
                        $"Created Dispatch List '{request.DispatchListNo}' for {request.CustCode} ({totalLines} box line(s), {totalQty:N0} pcs)");
                }
            }
            return result;
        }
    }
}
