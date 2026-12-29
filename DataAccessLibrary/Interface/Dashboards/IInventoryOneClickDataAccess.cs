using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Dashboards;

namespace DataAccessLibrary.Interface.Dashboards
{
    public interface IInventoryOneClickDataAccess
    {
        Task<InventoryOneClickSummaryResponse> GetSummaryAsync(DateTime? dtFrom, DateTime? dtTo);
        Task<List<InventoryOneClickDetailRow>> GetDetailAsync(string rowKey, DateTime? dtFrom, DateTime? dtTo);
    }
}
