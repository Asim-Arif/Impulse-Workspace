using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.FixedAssets;
using DataAccessLibrary.Models.ViewModels.FixedAssets;
using Impulse.Services.Setup;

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
        private readonly IAuditLogService _auditLog;

        public FixedAssetMaintenanceService(IFixedAssetMaintenanceDataAccess dataAccess, IAuditService auditService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<List<FixedAssetMaintenanceAssetItem>> GetAssetsLookupAsync()
            => _dataAccess.GetAssetsLookupAsync();

        public Task<List<FixedAssetEmployeeLookupItem>> GetEmployeesLookupAsync()
            => _dataAccess.GetEmployeesLookupAsync();

        public Task<List<FixedAssetFuelSlipListItem>> GetFuelSlipsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null)
            => _dataAccess.GetFuelSlipsAsync(dtFrom, dtTo, assetId);

        public Task<List<FixedAssetFuelSlipListItem>> GetRecentFuelSlipsForAssetAsync(string assetId, int top = 10)
            => _dataAccess.GetRecentFuelSlipsForAssetAsync(assetId, top);

        public async Task<int> InsertFuelSlipAsync(FixedAssetFuelSlipDto dto)
        {
            dto.UserName = _auditService.GetCurrentUserName();
            dto.MachineName = _auditService.GetClientIpAddress();
            int id = await _dataAccess.InsertFuelSlipAsync(dto);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("FixedAssets", "FuelSlip", id.ToString(), dto,
                    $"Recorded Fuel Slip #{id} for Asset '{dto.AssetID}' ({dto.Qty} {dto.Fuel})");
            }
            return id;
        }

        public Task<List<FixedAssetRepairLogListItem>> GetRepairLogsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null)
            => _dataAccess.GetRepairLogsAsync(dtFrom, dtTo, assetId);

        public async Task<int> InsertRepairLogAsync(FixedAssetRepairLogDto dto)
        {
            dto.UserName = _auditService.GetCurrentUserName();
            dto.MachineName = _auditService.GetClientIpAddress();
            int id = await _dataAccess.InsertRepairLogAsync(dto);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("FixedAssets", "RepairLog", id.ToString(), dto,
                    $"Recorded Repair Log #{id} for Asset '{dto.AssetID}' (Cost: {dto.CostOfRepair:N0})");
            }
            return id;
        }
    }
}
