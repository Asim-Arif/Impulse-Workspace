using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Dashboards;
using DataAccessLibrary.Models.ViewModels.Dashboards;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Dashboards
{
    public class InventoryOneClickService : IInventoryOneClickService
    {
        private readonly IInventoryOneClickDataAccess _dataAccess;
        private readonly ILogger<InventoryOneClickService> _logger;

        public InventoryOneClickService(
            IInventoryOneClickDataAccess dataAccess,
            ILogger<InventoryOneClickService> logger)
        {
            _dataAccess = dataAccess;
            _logger = logger;
        }

        public async Task<InventoryOneClickSummaryResponse> GetSummaryAsync(DateTime? dtFrom, DateTime? dtTo)
        {
            try
            {
                return await _dataAccess.GetSummaryAsync(dtFrom, dtTo);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error loading Inventory One-Click Report summary ({From} - {To})", dtFrom, dtTo);
                throw;
            }
        }

        public async Task<List<InventoryOneClickDetailRow>> GetDetailAsync(string rowKey, DateTime? dtFrom, DateTime? dtTo)
        {
            try
            {
                return await _dataAccess.GetDetailAsync(rowKey, dtFrom, dtTo);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error loading Inventory One-Click Report detail for {RowKey}", rowKey);
                throw;
            }
        }
    }
}
