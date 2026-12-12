using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;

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
        private readonly IAuditLogService _auditLog;

        public SecuritySettingsService(ISecuritySettingsDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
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
            await _auditLog.LogActionAsync("Company", "SecuritySettings", entryId.ToString(), "Update",
                $"Updated Security Setting password for Entry #{entryId}");
        }
    }
}
