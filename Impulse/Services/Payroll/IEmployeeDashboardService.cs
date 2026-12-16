using DataAccessLibrary.Models.ViewModels.Payroll;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public interface IEmployeeDashboardService
    {
        Task<EmployeeDashboardFactorySummary> GetFactorySummaryAsync();
        Task<List<EmployeeDashboardLookupItem>> GetEmployeesAsync();
        Task<EmployeeDashboardProfile?> GetEmployeeDashboardAsync(string empId, int year, int month);
    }
}
