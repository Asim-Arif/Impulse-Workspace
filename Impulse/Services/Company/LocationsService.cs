using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Company
{
    public class LocationsService : ILocationsService
    {
        private readonly ILocationsDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public LocationsService(ILocationsDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<CountryNodeModel>> GetFullTreeAsync()
        {
            return _dataAccess.GetFullTreeAsync();
        }

        public async Task<bool> InsertCountryAsync(string countryName)
        {
            bool ok = await _dataAccess.InsertCountryAsync(countryName);
            if (ok) await _auditLog.LogCreateAsync("Company", "Country", countryName, new { Country = countryName }, $"Created Country '{countryName}'");
            return ok;
        }

        public async Task<bool> UpdateCountryAsync(string oldCountryName, string newCountryName)
        {
            bool ok = await _dataAccess.UpdateCountryAsync(oldCountryName, newCountryName);
            if (ok) await _auditLog.LogUpdateAsync("Company", "Country", oldCountryName, new { Country = oldCountryName }, new { Country = newCountryName }, $"Renamed Country '{oldCountryName}' to '{newCountryName}'");
            return ok;
        }

        public async Task<bool> DeleteCountryAsync(string countryName)
        {
            bool ok = await _dataAccess.DeleteCountryAsync(countryName);
            if (ok) await _auditLog.LogDeleteAsync("Company", "Country", countryName, new { Country = countryName }, $"Deleted Country '{countryName}'");
            return ok;
        }

        public async Task<bool> InsertCityAsync(string countryName, string cityName)
        {
            bool ok = await _dataAccess.InsertCityAsync(countryName, cityName);
            if (ok) await _auditLog.LogCreateAsync("Company", "City", $"{countryName}:{cityName}", new { Country = countryName, City = cityName }, $"Created City '{cityName}' in '{countryName}'");
            return ok;
        }

        public async Task<bool> UpdateCityAsync(int cityId, string cityName)
        {
            bool ok = await _dataAccess.UpdateCityAsync(cityId, cityName);
            if (ok) await _auditLog.LogUpdateAsync("Company", "City", cityId.ToString(), null, new { CityID = cityId, City = cityName }, $"Updated City #{cityId} to '{cityName}'");
            return ok;
        }

        public async Task<bool> DeleteCityAsync(int cityId)
        {
            bool ok = await _dataAccess.DeleteCityAsync(cityId);
            if (ok) await _auditLog.LogDeleteAsync("Company", "City", cityId.ToString(), new { CityID = cityId }, $"Deleted City #{cityId}");
            return ok;
        }

        public async Task<bool> InsertPortAsync(int cityId, string portName)
        {
            bool ok = await _dataAccess.InsertPortAsync(cityId, portName);
            if (ok) await _auditLog.LogCreateAsync("Company", "Port", $"{cityId}:{portName}", new { CityID = cityId, Port = portName }, $"Created Port '{portName}' in City #{cityId}");
            return ok;
        }

        public async Task<bool> UpdatePortAsync(int portId, string portName)
        {
            bool ok = await _dataAccess.UpdatePortAsync(portId, portName);
            if (ok) await _auditLog.LogUpdateAsync("Company", "Port", portId.ToString(), null, new { PortID = portId, Port = portName }, $"Updated Port #{portId} to '{portName}'");
            return ok;
        }

        public async Task<bool> DeletePortAsync(int portId)
        {
            bool ok = await _dataAccess.DeletePortAsync(portId);
            if (ok) await _auditLog.LogDeleteAsync("Company", "Port", portId.ToString(), new { PortID = portId }, $"Deleted Port #{portId}");
            return ok;
        }
    }
}
