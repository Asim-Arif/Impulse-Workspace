using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class EmployeeDashboardService : IEmployeeDashboardService
    {
        private readonly IEmployeeDashboardDataAccess _dataAccess;

        public EmployeeDashboardService(IEmployeeDashboardDataAccess dataAccess)
        {
            _dataAccess = dataAccess;
        }

        public Task<EmployeeDashboardFactorySummary> GetFactorySummaryAsync()
            => _dataAccess.GetFactorySummaryAsync();

        public Task<List<EmployeeDashboardLookupItem>> GetEmployeesAsync()
            => _dataAccess.GetEmployeesAsync();

        public Task<EmployeeDashboardProfile?> GetEmployeeDashboardAsync(string empId, int year, int month)
            => _dataAccess.GetEmployeeDashboardAsync(empId, year, month);
    }
}
