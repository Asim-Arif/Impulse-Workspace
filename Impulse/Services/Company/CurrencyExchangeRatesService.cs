using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Company
{
    public class CurrencyExchangeRatesService : ICurrencyExchangeRatesService
    {
        private readonly ICurrencyExchangeRatesDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public CurrencyExchangeRatesService(ICurrencyExchangeRatesDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<CurrencyExchangeRateModel>> GetRatesForDateAsync(DateTime date)
        {
            return _dataAccess.GetRatesForDateAsync(date);
        }

        public async Task<int> SaveRateAsync(DateTime date, string currency, float rate, int entryId)
        {
            int id = await _dataAccess.SaveRateAsync(date, currency, rate, entryId);
            if (id > 0)
            {
                await _auditLog.LogUpdateAsync("Company", "CurrencyExchangeRate", $"{currency}:{date:yyyy-MM-dd}", null,
                    new { Date = date.ToString("yyyy-MM-dd"), Currency = currency, Rate = rate, EntryID = id },
                    $"Saved Exchange Rate for {currency} on {date:dd-MMM-yyyy}: {rate}");
            }
            return id;
        }
    }
}
