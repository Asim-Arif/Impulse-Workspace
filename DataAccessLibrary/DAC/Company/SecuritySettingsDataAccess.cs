using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Microsoft.Extensions.Configuration;

namespace DataAccessLibrary.DAC.Company
{
    public class SecuritySettingsDataAccess : ISecuritySettingsDataAccess
    {
        private readonly string _connectionString;

        public SecuritySettingsDataAccess(IConfiguration configuration)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        public async Task<List<SecuritySettingItem>> GetAllAsync()
        {
            using var db = CreateConnection();
            const string sql = @"
                SELECT
                    EntryID,
                    ISNULL(SettingName, '') AS SettingName,
                    ISNULL(Password, '') AS RawPassword,
                    ISNULL(PasswordEncrypted, 0) AS PasswordEncrypted
                FROM dbo.Security
                ORDER BY EntryID";

            return (await db.QueryAsync<SecuritySettingItem>(sql)).ToList();
        }

        public async Task UpdatePasswordAsync(int entryId, string encryptedPassword, bool isEncrypted = true)
        {
            using var db = CreateConnection();
            const string sql = @"
                UPDATE dbo.Security
                SET Password = @Password,
                    PasswordEncrypted = @PasswordEncrypted
                WHERE EntryID = @EntryID";

            var parameters = new DynamicParameters();
            parameters.Add("@EntryID", entryId, DbType.Int32);
            parameters.Add("@Password", encryptedPassword ?? string.Empty, DbType.AnsiString, size: 50);
            parameters.Add("@PasswordEncrypted", isEncrypted, DbType.Boolean);

            await db.ExecuteAsync(sql, parameters);
        }
    }
}
