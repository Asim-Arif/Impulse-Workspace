using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Production;

namespace DataAccessLibrary.Interface.Production
{
    public interface IProcessDataAccess
    {
        Task<List<ProcessListItem>> GetProcessesAsync(bool isInspectionProcess = false, int? catalogType = null);
        Task<ProcessModel?> GetProcessByIdAsync(int processId);
        Task<ProcessLookups> GetLookupsAsync(int? catalogType = null);
        Task<int> SaveProcessAsync(ProcessModel model);
        Task<bool> UpdateProcessAsync(ProcessModel model);
        Task<(bool CanDelete, string Reason)> CanDeleteProcessAsync(int processId);
        Task<bool> DeleteProcessAsync(int processId);

        // Inspection Points
        Task<List<ProcessInspectionPointModel>> GetInspectionPointsAsync(int processId);
        Task<bool> AddInspectionPointAsync(ProcessInspectionPointModel point);
        Task<bool> UpdateInspectionPointAsync(ProcessInspectionPointModel point);
        Task<bool> DeleteInspectionPointAsync(int entryId);
    }
}
