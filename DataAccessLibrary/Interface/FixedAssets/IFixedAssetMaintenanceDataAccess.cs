using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.FixedAssets;

namespace DataAccessLibrary.Interface.FixedAssets
{
    public interface IFixedAssetMaintenanceDataAccess
    {
        Task<List<FixedAssetMaintenanceAssetItem>> GetAssetsLookupAsync();
        Task<List<FixedAssetEmployeeLookupItem>> GetEmployeesLookupAsync();

        // Fuel Slips
        Task<List<FixedAssetFuelSlipListItem>> GetFuelSlipsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null);
        Task<List<FixedAssetFuelSlipListItem>> GetRecentFuelSlipsForAssetAsync(string assetId, int top = 10);
        Task<int> InsertFuelSlipAsync(FixedAssetFuelSlipDto dto);

        // Repair Logs
        Task<List<FixedAssetRepairLogListItem>> GetRepairLogsAsync(DateTime dtFrom, DateTime dtTo, string? assetId = null);
        Task<int> InsertRepairLogAsync(FixedAssetRepairLogDto dto);
    }
}
