using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Production;

namespace DataAccessLibrary.Interface.Production
{
    public interface IProcessGroupDataAccess
    {
        Task<List<ProcessGroupListItem>> GetProcessGroupsAsync(int? catalogType = null);
        Task<ProcessGroupDto?> GetProcessGroupByIdAsync(int entryId);
        Task<int> SaveProcessGroupAsync(ProcessGroupDto model);
        Task<bool> UpdateProcessGroupAsync(ProcessGroupDto model);
        Task<(bool CanDelete, string Reason)> CanDeleteProcessGroupAsync(int entryId);
        Task<bool> DeleteProcessGroupAsync(int entryId);
        Task<bool> UpdateItemProcessesFromProcessGroupAsync(int entryId);
        Task<List<LookupItemInt>> GetAvailableProcessesLookupAsync(int? catalogType = null);
        Task<List<string>> GetHubNamesAsync();
        Task<bool> AddHubNameAsync(string hubName);
        Task<(bool CanDelete, string Reason)> CanDeleteHubNameAsync(string hubName);
        Task<bool> DeleteHubNameAsync(string hubName);
        Task<List<ProcessGroupHubOverviewDto>> GetGroupHubOverviewAsync(int groupId);
        Task<bool> SaveGroupHubSupervisorsAsync(int groupId, string hubName, List<int> userIds);
    }
}
