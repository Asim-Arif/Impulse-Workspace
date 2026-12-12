using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Production
{
    public class MakerService : IMakerService
    {
        private readonly IMakerDataAccess _makerDataAccess;
        private readonly IAuditLogService _auditLog;

        public MakerService(IMakerDataAccess makerDataAccess, IAuditLogService auditLog)
        {
            _makerDataAccess = makerDataAccess;
            _auditLog = auditLog;
        }

        public Task<MakerDto?> GetMakerByIdAsync(long vendId)
        {
            return _makerDataAccess.GetMakerByIdAsync(vendId);
        }

        public Task<List<ProcessModel>> GetAllProcessesAsync()
        {
            return _makerDataAccess.GetAllProcessesAsync();
        }

        public Task<List<int>> GetMakerProcessIdsAsync(long vendId)
        {
            return _makerDataAccess.GetMakerProcessIdsAsync(vendId);
        }

        public Task<List<MakerCategoryModel>> GetMakerCategoriesAsync()
        {
            return _makerDataAccess.GetMakerCategoriesAsync();
        }

        public Task<List<string>> GetPaymentTermsAsync()
        {
            return _makerDataAccess.GetPaymentTermsAsync();
        }

        public Task<string> GenerateNextMakerCodeAsync()
        {
            return _makerDataAccess.GenerateNextMakerCodeAsync();
        }

        public Task<string> GenerateNextAccNoAsync(string parentAccNo)
        {
            return _makerDataAccess.GenerateNextAccNoAsync(parentAccNo);
        }

        public Task<bool> IsNicDuplicateAsync(string nicNo, long? excludeVendId)
        {
            return _makerDataAccess.IsNicDuplicateAsync(nicNo, excludeVendId);
        }

        public async Task<long> SaveMakerAsync(MakerDto dto, List<int> processIds)
        {
            long vendId = await _makerDataAccess.SaveMakerAsync(dto);
            await _makerDataAccess.SaveMakerProcessesAsync(vendId, processIds);
            string key = !string.IsNullOrWhiteSpace(dto.VendID1) ? $"{dto.VendID1} (#{vendId})" : $"#{vendId}";
            await _auditLog.LogCreateAsync("Production", "Makers", key, dto, $"Created Maker '{dto.VenderName}' ({key})");
            return vendId;
        }

        public async Task UpdateMakerAsync(MakerDto dto, List<int> processIds)
        {
            var before = await _makerDataAccess.GetMakerByIdAsync(dto.VendID);
            await _makerDataAccess.UpdateMakerAsync(dto);
            await _makerDataAccess.SaveMakerProcessesAsync(dto.VendID, processIds);
            string key = !string.IsNullOrWhiteSpace(dto.VendID1) ? $"{dto.VendID1} (#{dto.VendID})" : $"#{dto.VendID}";
            await _auditLog.LogUpdateAsync("Production", "Makers", key, before, dto, $"Updated Maker '{dto.VenderName}' ({key})");
        }
    }
}
