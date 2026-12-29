using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Dashboards;
using DataAccessLibrary.Models.ViewModels.Dashboards;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;

namespace DataAccessLibrary.DAC.Dashboards
{
    public class InventoryOneClickDataAccess : IInventoryOneClickDataAccess
    {
        private readonly string _connectionString;

        public InventoryOneClickDataAccess(IConfiguration configuration)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        public async Task<InventoryOneClickSummaryResponse> GetSummaryAsync(DateTime? dtFrom, DateTime? dtTo)
        {
            using var db = CreateConnection();
            var parameters = new DynamicParameters();
            parameters.Add("@DTFrom", dtFrom, DbType.DateTime);
            parameters.Add("@DTTo", dtTo, DbType.DateTime);

            using var multi = await db.QueryMultipleAsync(
                "dbo.SP_InventoryOneClickReport_Summary",
                parameters,
                commandType: CommandType.StoredProcedure,
                commandTimeout: 60);

            var rows = (await multi.ReadAsync<InventoryOneClickRow>()).ToList();
            var trend = (await multi.ReadAsync<InventoryOneClickTrendPoint>()).ToList();

            return new InventoryOneClickSummaryResponse
            {
                Rows = rows,
                MonthlyTrend = trend,
                GeneratedAt = DateTime.Now,
                FilterFrom = dtFrom,
                FilterTo = dtTo
            };
        }

        public async Task<List<InventoryOneClickDetailRow>> GetDetailAsync(string rowKey, DateTime? dtFrom, DateTime? dtTo)
        {
            using var db = CreateConnection();
            var parameters = new DynamicParameters();
            parameters.Add("@RowKey", rowKey, DbType.String, size: 50);
            parameters.Add("@DTFrom", dtFrom, DbType.DateTime);
            parameters.Add("@DTTo", dtTo, DbType.DateTime);

            var list = await db.QueryAsync<InventoryOneClickDetailRow>(
                "dbo.SP_InventoryOneClickReport_Detail",
                parameters,
                commandType: CommandType.StoredProcedure,
                commandTimeout: 60);

            return list.ToList();
        }
    }
}
