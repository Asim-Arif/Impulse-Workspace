using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Company;

namespace DataAccessLibrary.Interface.Company
{
    public interface ISecuritySettingsDataAccess
    {
        Task<List<SecuritySettingItem>> GetAllAsync();
        Task UpdatePasswordAsync(int entryId, string encryptedPassword, bool isEncrypted = true);
    }
}
