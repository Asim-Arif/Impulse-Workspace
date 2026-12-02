using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.FixedAssets;
using DataAccessLibrary.Models.ViewModels.FixedAssets;

namespace Impulse.Services.FixedAssets
{
    public interface IFixedAssetMaintenanceService
    {
        Task<List<FixedAssetMaintenanceAssetItem>> GetAssetsLookupAsync();
        Task<List<FixedAssetEmployeeLookupItem>> GetEmployeesLookupAsync();

        Task<List<FixedAssetFuelSlipListItem>> GetFuelSlipsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null);
        Task<List<FixedAssetFuelSlipListItem>> GetRecentFuelSlipsForAssetAsync(string assetId, int top = 10);
        Task<int> InsertFuelSlipAsync(FixedAssetFuelSlipDto dto);

        Task<List<FixedAssetRepairLogListItem>> GetRepairLogsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null);
        Task<int> InsertRepairLogAsync(FixedAssetRepairLogDto dto);
    }

    public class FixedAssetMaintenanceService : IFixedAssetMaintenanceService
    {
        private readonly IFixedAssetMaintenanceDataAccess _dataAccess;
        private readonly IAuditService _auditService;

        public FixedAssetMaintenanceService(IFixedAssetMaintenanceDataAccess dataAccess, IAuditService auditService)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
        }

        public Task<List<FixedAssetMaintenanceAssetItem>> GetAssetsLookupAsync()
            => _dataAccess.GetAssetsLookupAsync();

        public Task<List<FixedAssetEmployeeLookupItem>> GetEmployeesLookupAsync()
            => _dataAccess.GetEmployeesLookupAsync();

        public Task<List<FixedAssetFuelSlipListItem>> GetFuelSlipsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null)
            => _dataAccess.GetFuelSlipsAsync(dtFrom, dtTo, assetId);

        public Task<List<FixedAssetFuelSlipListItem>> GetRecentFuelSlipsForAssetAsync(string assetId, int top = 10)
            => _dataAccess.GetRecentFuelSlipsForAssetAsync(assetId, top);

        public Task<int> InsertFuelSlipAsync(FixedAssetFuelSlipDto dto)
        {
            dto.UserName = _auditService.GetCurrentUserName();
            dto.MachineName = _auditService.GetClientIpAddress();
            return _dataAccess.InsertFuelSlipAsync(dto);
        }

        public Task<List<FixedAssetRepairLogListItem>> GetRepairLogsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null)
            => _dataAccess.GetRepairLogsAsync(dtFrom, dtTo, assetId);

        public Task<int> InsertRepairLogAsync(FixedAssetRepairLogDto dto)
        {
            dto.UserName = _auditService.GetCurrentUserName();
            dto.MachineName = _auditService.GetClientIpAddress();
            return _dataAccess.InsertRepairLogAsync(dto);
        }
    }
}
