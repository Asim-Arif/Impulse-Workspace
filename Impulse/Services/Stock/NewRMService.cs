using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Company;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class NewRMService : INewRMService
    {
        private readonly INewRMDataAccess _newRMDataAccess;
        private readonly IAuditLogService _auditLog;

        public NewRMService(INewRMDataAccess newRMDataAccess, IAuditLogService auditLog)
        {
            _newRMDataAccess = newRMDataAccess;
            _auditLog = auditLog;
        }

        public async Task<bool> DeleteRMAsync(int id)
        {
            var before = await _newRMDataAccess.GetRMAsync(id);
            bool ok = await _newRMDataAccess.DeleteRMAsync(id);
            if (ok)
            {
                string key = !string.IsNullOrWhiteSpace(before?.RMID1) ? $"{before.RMID1} (#{id})" : $"#{id}";
                await _auditLog.LogDeleteAsync("Stock", "RM", key, before, $"Deleted Raw Material '{before?.Description}' ({key})");
            }
            return ok;
        }

        public async Task<List<ItemLookupModel>> GetAvailableItemsAsync()
        {
            return await _newRMDataAccess.GetAvailableItemsAsync();
        }

        public async Task<List<RawMaterialLookupModel>> GetAvailableRawMaterialsAsync(int? catalogType = null)
        {
            return await _newRMDataAccess.GetAvailableRawMaterialsAsync(catalogType);
        }

        public Task<NewRMViewModel> GetRMAsync(int rmId)
        {
            return _newRMDataAccess.GetRMAsync(rmId);
        }

        public async Task<int> SaveRMAsync(NewRMViewModel model)
        {
            if (model.RMID == 0)
            {
                int id = await _newRMDataAccess.InsertRMAsync(model);
                if (id > 0)
                {
                    string key = !string.IsNullOrWhiteSpace(model.RMID1) ? $"{model.RMID1} (#{id})" : $"#{id}";
                    await _auditLog.LogCreateAsync("Stock", "RM", key, model, $"Created Raw Material '{model.Description}' ({key})");
                }
                return id;
            }
            else
            {
                var before = await _newRMDataAccess.GetRMAsync(model.RMID);
                await _newRMDataAccess.UpdateRMAsync(model);
                string key = !string.IsNullOrWhiteSpace(model.RMID1) ? $"{model.RMID1} (#{model.RMID})" : $"#{model.RMID}";
                await _auditLog.LogUpdateAsync("Stock", "RM", key, before, model, $"Updated Raw Material '{model.Description}' ({key})");
                return model.RMID;
            }
        }

        public async Task<bool> UpdateRMAsync(NewRMViewModel model)
        {
            var before = await _newRMDataAccess.GetRMAsync(model.RMID);
            bool ok = await _newRMDataAccess.UpdateRMAsync(model);
            if (ok)
            {
                string key = !string.IsNullOrWhiteSpace(model.RMID1) ? $"{model.RMID1} (#{model.RMID})" : $"#{model.RMID}";
                await _auditLog.LogUpdateAsync("Stock", "RM", key, before, model, $"Updated Raw Material '{model.Description}' ({key})");
            }
            return ok;
        }
    }
}
