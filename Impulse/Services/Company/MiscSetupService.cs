using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Company
{
    public class MiscSetupService : IMiscSetupService
    {
        private readonly IMiscSetupDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public MiscSetupService(IMiscSetupDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<GenericLookupModel>> GetLookupDataAsync(MiscSetupConfig config, int? catalogType = null)
        {
            return _dataAccess.GetLookupDataAsync(config, catalogType);
        }

        public async Task<bool> InsertLookupDataAsync(MiscSetupConfig config, GenericLookupModel model, int? catalogType = null)
        {
            bool ok = await _dataAccess.InsertLookupDataAsync(config, model, catalogType);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Company", config.TableName, model.Description, model,
                    $"Added {config.PageTitle} entry '{model.Description}'");
            }
            return ok;
        }

        public async Task<bool> UpdateLookupDataAsync(MiscSetupConfig config, GenericLookupModel model)
        {
            bool ok = await _dataAccess.UpdateLookupDataAsync(config, model);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Company", config.TableName, model.Id.ToString(), null, model,
                    $"Updated {config.PageTitle} entry #{model.Id} ('{model.Description}')");
            }
            return ok;
        }

        public async Task<bool> DeleteLookupDataAsync(MiscSetupConfig config, int id)
        {
            bool ok = await _dataAccess.DeleteLookupDataAsync(config, id);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Company", config.TableName, id.ToString(), new { Id = id, Table = config.TableName },
                    $"Deleted {config.PageTitle} entry #{id}");
            }
            return ok;
        }
    }
}
