using DataAccessLibrary.Models.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace DataAccessLibrary.Interface.Company
{
    public interface IMiscSetupDataAccess
    {
        Task<List<GenericLookupModel>> GetLookupDataAsync(MiscSetupConfig config, int? catalogType = null);
        Task<bool> InsertLookupDataAsync(MiscSetupConfig config, GenericLookupModel model, int? catalogType = null);
        Task<bool> UpdateLookupDataAsync(MiscSetupConfig config, GenericLookupModel model);
        Task<bool> DeleteLookupDataAsync(MiscSetupConfig config, int id);
    }
}
