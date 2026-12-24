using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Production;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Setup;

namespace Impulse.Services.Production
{
    public class ProcessService : IProcessService
    {
        private readonly IProcessDataAccess _dataAccess;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public ProcessService(IProcessDataAccess dataAccess, IAuditService auditService, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<List<ProcessListItem>> GetProcessesAsync(bool isInspectionProcess = false, int? catalogType = null) => _dataAccess.GetProcessesAsync(isInspectionProcess, catalogType);

        public Task<ProcessModel?> GetProcessByIdAsync(int processId) => _dataAccess.GetProcessByIdAsync(processId);

        public Task<ProcessLookups> GetLookupsAsync(int? catalogType = null) => _dataAccess.GetLookupsAsync(catalogType);

        public async Task<int> SaveProcessAsync(ProcessModel model)
        {
            if (string.IsNullOrWhiteSpace(model.Description))
                throw new InvalidOperationException("Please enter a valid Process Name.");

            int id = await _dataAccess.SaveProcessAsync(model);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("Production", "Processes", $"#{id}", model, $"Created Process '{model.Description}' (#{id})");
            }
            return id;
        }

        public async Task<bool> UpdateProcessAsync(ProcessModel model)
        {
            if (string.IsNullOrWhiteSpace(model.Description))
                throw new InvalidOperationException("Please enter a valid Process Name.");

            var before = await _dataAccess.GetProcessByIdAsync(model.ProcessID);
            bool ok = await _dataAccess.UpdateProcessAsync(model);
            if (ok)
            {
                await _auditLog.LogUpdateAsync("Production", "Processes", $"#{model.ProcessID}", before, model, $"Updated Process '{model.Description}' (#{model.ProcessID})");
            }
            return ok;
        }

        public Task<(bool CanDelete, string Reason)> CanDeleteProcessAsync(int processId) => _dataAccess.CanDeleteProcessAsync(processId);

        public async Task<bool> DeleteProcessAsync(int processId)
        {
            var before = await _dataAccess.GetProcessByIdAsync(processId);
            bool ok = await _dataAccess.DeleteProcessAsync(processId);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Production", "Processes", $"#{processId}", before, $"Deleted Process '{before?.Description}' (#{processId})");
            }
            return ok;
        }

        public Task<List<ProcessInspectionPointModel>> GetInspectionPointsAsync(int processId) => _dataAccess.GetInspectionPointsAsync(processId);

        public async Task<bool> AddInspectionPointAsync(ProcessInspectionPointModel point)
        {
            if (string.IsNullOrWhiteSpace(point.Point_Description))
                throw new InvalidOperationException("Please enter an inspection checkpoint description.");

            return await _dataAccess.AddInspectionPointAsync(point);
        }

        public async Task<bool> UpdateInspectionPointAsync(ProcessInspectionPointModel point)
        {
            if (string.IsNullOrWhiteSpace(point.Point_Description))
                throw new InvalidOperationException("Please enter an inspection checkpoint description.");

            return await _dataAccess.UpdateInspectionPointAsync(point);
        }

        public Task<bool> DeleteInspectionPointAsync(int entryId) => _dataAccess.DeleteInspectionPointAsync(entryId);
    }
}
