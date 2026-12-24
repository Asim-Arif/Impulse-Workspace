using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;

namespace DataAccessLibrary.DAC.Production
{
    public class ProductionStockReportDataAccess : IProductionStockReportDataAccess
    {
        private readonly IConfiguration _configuration;

        public ProductionStockReportDataAccess(IConfiguration configuration)
        {
            _configuration = configuration;
        }

        private string ConnectionString => _configuration.GetConnectionString("DefaultConnection")
            ?? _configuration.GetConnectionString("ImpulseDatabase")
            ?? string.Empty;

        public async Task<LocationWiseStockFilterLookups> GetLocationWiseStockLookupsAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);

            const string storesSql = @"
                SELECT EntryID, LTRIM(RTRIM(StoreName)) AS StoreName
                FROM dbo.Stores
                WHERE StoreName IS NOT NULL AND LTRIM(RTRIM(StoreName)) <> ''
                ORDER BY LTRIM(RTRIM(StoreName));";

            const string subCatSql = @"
                SELECT ID, LTRIM(RTRIM(Description)) AS Description
                FROM dbo.ItemGroups
                WHERE Description IS NOT NULL AND LTRIM(RTRIM(Description)) <> ''
                ORDER BY LTRIM(RTRIM(Description));";

            const string itemsSql = @"
                SELECT ItemID, ISNULL(ItemName, '') AS ItemName, GroupID
                FROM dbo.Items
                WHERE ISNULL(InActive, 0) = 0
                ORDER BY ItemID;";

            var lookups = new LocationWiseStockFilterLookups
            {
                Stores = (await db.QueryAsync<LocationWiseStockStoreOption>(storesSql)).ToList(),
                SubCategories = (await db.QueryAsync<LocationWiseStockSubCategoryOption>(subCatSql)).ToList(),
                Items = (await db.QueryAsync<LocationWiseStockItemOption>(itemsSql)).ToList()
            };

            return lookups;
        }
    }
}
