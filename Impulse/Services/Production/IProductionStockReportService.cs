using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Production;

namespace Impulse.Services.Production
{
    public interface IProductionStockReportService
    {
        Task<LocationWiseStockFilterLookups> GetLocationWiseStockLookupsAsync();
        ReportRequest BuildSemiFinishLocationWiseReportRequest(LocationWiseStockFilterSelection filter, bool useProdStatsReport = false);
        ReportRequest BuildFinishLocationWiseReportRequest(LocationWiseStockFilterSelection filter, bool useProdStatsReport = false);
    }
}
