using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;

namespace Impulse.Services.Stock
{
    public class RMIssuanceListService : IRMIssuanceListService
    {
        private readonly IRMIssuanceListDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public RMIssuanceListService(IRMIssuanceListDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public async Task<IEnumerable<RMGroupLookupModel>> GetRMGroupsAsync()
        {
            return await _dataAccess.GetRMGroupsAsync();
        }

        public async Task<IEnumerable<DepartmentLookupModel>> GetDepartmentsAsync()
        {
            return await _dataAccess.GetDepartmentsAsync();
        }

        public async Task<IEnumerable<RMIssuanceListRowModel>> GetRMIssuanceListAsync(
            DateTime dtFrom, 
            DateTime dtTo, 
            string? materialId = null, 
            int? groupId = null, 
            string? employeeId = null, 
            int? vendorId = null, 
            string? deptId = null,
            int catalogType = 0)
        {
            return await _dataAccess.GetRMIssuanceListAsync(dtFrom, dtTo, materialId, groupId, employeeId, vendorId, deptId, catalogType);
        }

        public async Task<bool> DeleteIssuanceAsync(string issNo)
        {
            var ok = await _dataAccess.DeleteIssuanceAsync(issNo);
            if (ok)
                await _auditLog.LogDeleteAsync("Stock", "RMIssuance", issNo, new { IssNo = issNo }, $"Deleted RM issuance #{issNo}");
            return ok;
        }
    }
}
