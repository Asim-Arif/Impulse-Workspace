using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;

namespace Impulse.Services.Production
{
    public class ProcessGroupService : IProcessGroupService
    {
        private readonly IProcessGroupDataAccess _dataAccess;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public ProcessGroupService(IProcessGroupDataAccess dataAccess, IAuditService auditService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<List<ProcessGroupListItem>> GetProcessGroupsAsync(int? catalogType = null) => _dataAccess.GetProcessGroupsAsync(catalogType);

        public Task<ProcessGroupDto?> GetProcessGroupByIdAsync(int entryId) => _dataAccess.GetProcessGroupByIdAsync(entryId);

        public async Task<int> SaveProcessGroupAsync(ProcessGroupDto model)
        {
            if (string.IsNullOrWhiteSpace(model.GroupName))
                throw new InvalidOperationException("Please enter a Group Name/Description.");

            if (model.Processes == null || !model.Processes.Any())
                throw new InvalidOperationException("Please add at least one Process to this Group sequence.");

            int id = await _dataAccess.SaveProcessGroupAsync(model);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("Production", "ProcessGroups", $"#{id}", model, $"Created Process Group '{model.GroupName}' ({model.Processes.Count} process(es))");
            }
            return id;
        }

        public async Task<bool> UpdateProcessGroupAsync(ProcessGroupDto model)
        {
            if (string.IsNullOrWhiteSpace(model.GroupName))
                throw new InvalidOperationException("Please enter a Group Name/Description.");

            if (model.Processes == null || !model.Processes.Any())
                throw new InvalidOperationException("Please add at least one Process to this Group sequence.");

            var before = await _dataAccess.GetProcessGroupByIdAsync(model.EntryID);
            bool ok = await _dataAccess.UpdateProcessGroupAsync(model);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Production", "ProcessGroups", $"#{model.EntryID}", before, model, $"Updated Process Group '{model.GroupName}' ({model.Processes.Count} process(es))");
            }
            return ok;
        }

        public Task<(bool CanDelete, string Reason)> CanDeleteProcessGroupAsync(int entryId) => _dataAccess.CanDeleteProcessGroupAsync(entryId);

        public async Task<bool> DeleteProcessGroupAsync(int entryId)
        {
            var before = await _dataAccess.GetProcessGroupByIdAsync(entryId);
            bool ok = await _dataAccess.DeleteProcessGroupAsync(entryId);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Production", "ProcessGroups", $"#{entryId}", before, $"Deleted Process Group '{before?.GroupName}' (#{entryId})");
            }
            return ok;
        }

        public Task<bool> UpdateItemProcessesFromProcessGroupAsync(int entryId) => _dataAccess.UpdateItemProcessesFromProcessGroupAsync(entryId);

        public Task<List<LookupItemInt>> GetAvailableProcessesLookupAsync(int? catalogType = null) => _dataAccess.GetAvailableProcessesLookupAsync(catalogType);

        public Task<List<string>> GetHubNamesAsync() => _dataAccess.GetHubNamesAsync();

        public Task<bool> AddHubNameAsync(string hubName) => _dataAccess.AddHubNameAsync(hubName);

        public Task<(bool CanDelete, string Reason)> CanDeleteHubNameAsync(string hubName) => _dataAccess.CanDeleteHubNameAsync(hubName);

        public Task<bool> DeleteHubNameAsync(string hubName) => _dataAccess.DeleteHubNameAsync(hubName);

        public Task<List<ProcessGroupHubOverviewDto>> GetGroupHubOverviewAsync(int groupId) => _dataAccess.GetGroupHubOverviewAsync(groupId);

        public Task<bool> SaveGroupHubSupervisorsAsync(int groupId, string hubName, List<int> userIds) => _dataAccess.SaveGroupHubSupervisorsAsync(groupId, hubName, userIds);
    }
}
