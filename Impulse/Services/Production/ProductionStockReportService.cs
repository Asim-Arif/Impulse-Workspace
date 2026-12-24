using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Constants;

namespace Impulse.Services.Production
{
    public class ProductionStockReportService : IProductionStockReportService
    {
        private readonly IProductionStockReportDataAccess _dataAccess;

        public ProductionStockReportService(IProductionStockReportDataAccess dataAccess)
        {
            _dataAccess = dataAccess;
        }

        public Task<LocationWiseStockFilterLookups> GetLocationWiseStockLookupsAsync()
            => _dataAccess.GetLocationWiseStockLookupsAsync();

        public ReportRequest BuildSemiFinishLocationWiseReportRequest(LocationWiseStockFilterSelection filter, bool useProdStatsReport = false)
        {
            string formula = "{VItemsWithShelfWiseStock.Qty}>0";
            formula += BuildCommonFilters(filter);

            return new ReportRequest
            {
                ReportName = useProdStatsReport
                    ? ReportNames.Stock.BinWiseSFStockStatus_ProdStats
                    : ReportNames.Stock.BinWiseSFStockStatus,
                SelectionFormula = formula
            };
        }

        public ReportRequest BuildFinishLocationWiseReportRequest(LocationWiseStockFilterSelection filter, bool useProdStatsReport = false)
        {
            string formula = "{VItemsWithShelfWiseStock.NetQty}>0";
            formula += BuildCommonFilters(filter);

            return new ReportRequest
            {
                ReportName = useProdStatsReport
                    ? ReportNames.Stock.BinWiseFinishStockStatus_ProdStats
                    : ReportNames.Stock.BinWiseFinishStockStatus,
                SelectionFormula = formula
            };
        }

        private static string BuildCommonFilters(LocationWiseStockFilterSelection filter)
        {
            string extra = string.Empty;

            if (!filter.AllStores && filter.SelectedStoreIds.Any())
            {
                string storeIds = string.Join(",", filter.SelectedStoreIds.Distinct());
                extra += $" AND {{VStoreShelfs.Store_RefID}} IN[{storeIds}]";
            }

            if (filter.SubCategoryGroupId.HasValue && filter.SubCategoryGroupId.Value > 0)
            {
                extra += $" AND {{VItems.GroupID}}={filter.SubCategoryGroupId.Value}";
            }

            if (!string.IsNullOrWhiteSpace(filter.ItemId) && filter.ItemId != "0")
            {
                string safeItemId = filter.ItemId.Trim().Replace("'", "''");
                extra += $" AND {{VItems.ItemID}}='{safeItemId}'";
            }

            return extra;
        }
    }
}
