using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;

namespace Impulse.Services.Company
{
    public interface ISecuritySettingsService
    {
        Task<List<SecuritySettingItem>> GetAllAsync();
        Task UpdatePasswordAsync(int entryId, string plainPassword);
    }

    public class SecuritySettingsService : ISecuritySettingsService
    {
        private readonly ISecuritySettingsDataAccess _dataAccess;

        public SecuritySettingsService(ISecuritySettingsDataAccess dataAccess)
        {
            _dataAccess = dataAccess;
        }

        public async Task<List<SecuritySettingItem>> GetAllAsync()
        {
            var items = await _dataAccess.GetAllAsync();
            foreach (var item in items)
            {
                item.DecryptedPassword = item.RawPassword;
            }
            return items;
        }

        public async Task UpdatePasswordAsync(int entryId, string plainPassword)
        {
            await _dataAccess.UpdatePasswordAsync(entryId, plainPassword ?? string.Empty, isEncrypted: false);
        }
    }
}
