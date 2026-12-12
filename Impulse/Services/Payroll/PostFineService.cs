using DataAccessLibrary.Interface.Payroll;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Impulse.Services.Setup;
using System;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class PostFineService : IPostFineService
    {
        private readonly IPostFineDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public PostFineService(IPostFineDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public async Task SaveFineAsync(PostFineDto dto)
        {
            if (string.IsNullOrWhiteSpace(dto.EmpID))
            {
                throw new InvalidOperationException("Please select a valid employee.");
            }
            if (dto.Amount <= 0)
            {
                throw new InvalidOperationException("Fine Amount must be greater than zero.");
            }

            await _dataAccess.SaveFineAsync(dto);
            await _auditLog.LogCreateAsync("Payroll", "PostFine", dto.EmpID, dto,
                $"Posted Fine for '{dto.EmpID}' (Amount: {dto.Amount:N2})");
        }
    }
}
