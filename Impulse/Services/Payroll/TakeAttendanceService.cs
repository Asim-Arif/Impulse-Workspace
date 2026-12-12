using DataAccessLibrary.Interface.Payroll;
using Impulse.Services.Setup;
using System;
using System.Threading.Tasks;

namespace Impulse.Services.Payroll
{
    public class TakeAttendanceService : ITakeAttendanceService
    {
        private readonly ITakeAttendanceDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public TakeAttendanceService(ITakeAttendanceDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public async Task<bool> ProcessPunchAsync(string empId, DateTime date, string punchTimeStr, string userName = "System", string computerName = "Unknown")
        {
            bool ok = await _dataAccess.ProcessPunchAsync(empId, date, punchTimeStr, userName, computerName);
            if (ok)
            {
                await _auditLog.LogCreateAsync("Payroll", "AttendancePunch", $"{empId}:{date:yyyy-MM-dd}",
                    new { EmpID = empId, Date = date, PunchTime = punchTimeStr },
                    $"Processed Attendance Punch for '{empId}' ({date:dd-MMM-yyyy} {punchTimeStr})");
            }
            return ok;
        }

        public Task<int> ReCalculateAttendanceAsync(DateTime dateFrom, DateTime dateTo, string deptId, string empId)
        {
            return _dataAccess.ReCalculateAttendanceAsync(dateFrom, dateTo, deptId, empId);
        }

        public async Task<int> AutoGenerateAttendanceAsync(string deptId, string empId, DateTime dateFrom, DateTime dateTo)
        {
            int count = await _dataAccess.AutoGenerateAttendanceAsync(deptId, empId, dateFrom, dateTo);
            if (count > 0)
            {
                await _auditLog.LogActionAsync("Payroll", "AutoGenerateAttendance", $"{dateFrom:yyyy-MM-dd}..{dateTo:yyyy-MM-dd}", "Create",
                    $"Auto-generated {count} attendance record(s) (Dept: {deptId}, Emp: {empId})");
            }
            return count;
        }

        public async Task<int> CompleteMissingAttendanceAsync(string deptId, string empId, DateTime dateFrom, DateTime dateTo)
        {
            int count = await _dataAccess.CompleteMissingAttendanceAsync(deptId, empId, dateFrom, dateTo);
            if (count > 0)
            {
                await _auditLog.LogActionAsync("Payroll", "CompleteMissingAttendance", $"{dateFrom:yyyy-MM-dd}..{dateTo:yyyy-MM-dd}", "Update",
                    $"Completed {count} missing attendance record(s) (Dept: {deptId}, Emp: {empId})");
            }
            return count;
        }
    }
}
