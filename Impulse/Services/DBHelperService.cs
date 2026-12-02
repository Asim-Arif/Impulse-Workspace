using DataAccessLibrary;
using DataAccessLibrary.Interface.Accounts;
using Impulse;
using Microsoft.PowerBI.Api.Models;
using System.Data;

namespace Impulse.Services
{
    public class DBHelperService : IDBHelperService
    {
        private readonly IDBHelper _dbHelper;
        private Encryption encryption = new Encryption();
        public DBHelperService(IDBHelper dbHelper)
        {
            _dbHelper = dbHelper;            
        }
        public int getSingleIntValue(string strFieldName, string strTableName, string strCondition = "", object? parameters = null)
        { 
            return _dbHelper.getSingleIntValue(strFieldName, strTableName, strCondition,parameters);
        }
        public async Task<DateTime?> getSingleDateValue(string strFieldName, string strTableName, string strCondition = "", object? parameters = null)
        {
            return await _dbHelper.getSingleDateValue(strFieldName, strTableName, strCondition, parameters);
        }
        public async Task<string> getGeneralDataValueAsync(string strDataSetting)
        {
            return await _dbHelper.getGeneralDataValueAsync(strDataSetting);
        }
        public async Task<string> getDatabasePasswordAsync(string strDataSetting)
        {
            var (rawPassword, isEncrypted) = await _dbHelper.getSecuritySettingAsync(strDataSetting);
            if (string.IsNullOrEmpty(rawPassword))
                return string.Empty;

            if (isEncrypted)
            {
                return encryption.CryptRC4(rawPassword, "AwmWrangler");
            }

            return rawPassword;
        }
        public async Task<bool> VerifySecurityPasswordAsync(string strDataSetting, string enteredPassword)
        {
            if (string.IsNullOrEmpty(enteredPassword))
                return false;

            var (rawPassword, _) = await _dbHelper.getSecuritySettingAsync(strDataSetting);
            if (string.IsNullOrEmpty(rawPassword))
                return false;

            // 1. Check direct (unencrypted) match
            if (string.Equals(enteredPassword, rawPassword, StringComparison.Ordinal))
                return true;

            // 2. Check RC4-decrypted match (legacy VB6 encrypted values)
            try
            {
                string decrypted = encryption.CryptRC4(rawPassword, "AwmWrangler");
                if (!string.IsNullOrEmpty(decrypted) && string.Equals(enteredPassword, decrypted, StringComparison.Ordinal))
                    return true;
            }
            catch
            {
                // Ignore RC4 decryption errors on non-RC4 values
            }

            return false;
        }
        public int ExecuteDirectInsertUpdate(string strQuery)
        { 
            return _dbHelper.ExecuteDirectInsertUpdate(strQuery);
        }
        public async Task<string> getSingleStringValue(string strFieldName, string strTableName, string strCondition = "")
        { 
            return await _dbHelper.getSingleStringValue(strFieldName, strTableName, strCondition);
        }
        public async Task<int> getSingleIntValueasync(string strFieldName, string strTableName, string strCondition = "")
        { 
            return await _dbHelper.getSingleIntValueasync(strFieldName, strTableName, strCondition);
        }
        public async Task<T> GetSingleValueAsync<T>(string strFieldName, string strTableName, string strCondition = "")
        {
            return await _dbHelper.GetSingleValueAsync<T>(strFieldName, strTableName, strCondition);
        }
        public async Task<List<T>> GetListAsync<T>(string strFieldName, string strTableName, string strCondition = "", IDbConnection? existingDb = null, IDbTransaction? existingTrans = null) 
        {
            return await _dbHelper.GetListAsync<T>(strFieldName,strTableName,strCondition, existingDb,existingTrans);
        }
        public async Task<string> GetMaxBillingInvoiceNo(DateTime InvDT, string strinvtype)
        {
            return await _dbHelper.GetMaxBillingInvoiceNo(InvDT, strinvtype);
        }
        public async Task<int> ExecuteAsync(string sql, object? param = null) 
        {
            return await _dbHelper.ExecuteAsync(sql, param);
        }
        public async Task<double> getSingleDoubleValueasync(string strFieldName, string strTableName, string strCondition = "")
        {
            return await _dbHelper.getSingleDoubleValueasync(strFieldName, strTableName, strCondition);
        }

    }
}
