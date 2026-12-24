using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Production;

namespace DataAccessLibrary.Interface.Production
{
    public interface IProductionStockReportDataAccess
    {
        Task<LocationWiseStockFilterLookups> GetLocationWiseStockLookupsAsync();
    }
}
