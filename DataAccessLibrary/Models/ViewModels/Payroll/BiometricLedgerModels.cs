using System;

namespace DataAccessLibrary.Models.ViewModels.Payroll
{
    /// <summary>
    /// Result row from SP_DeptSettings — one per department for the selected date.
    /// </summary>
    public class BiometricDeptSummaryRow
    {
        private string _deptId = string.Empty;
        public string DeptID { get => _deptId; set => _deptId = value?.Trim() ?? string.Empty; }
        public string Name         { get; set; } = string.Empty;
        public int    TotalEmps    { get; set; }
        public string EnterTime    { get; set; } = string.Empty;
        public string ExitTime     { get; set; } = string.Empty;
        public double WorkingHrs   { get; set; }
        public int    Color        { get; set; }          // VB long color value
        public int    TotalAbs     { get; set; }
        public int    LateComing   { get; set; }
        public int    ShortTimes   { get; set; }
        public int    ExcessTimes  { get; set; }

        // Computed helpers
        public int TotalPresent => TotalEmps - TotalAbs;

        /// <summary>
        /// Converts the legacy VB color int (BGR) to an HTML hex color string (#RRGGBB).
        /// </summary>
        public string HtmlColor
        {
            get
            {
                if (Color == 0) return "#343a40";
                int r = Color & 0xFF;
                int g = (Color >> 8) & 0xFF;
                int b = (Color >> 16) & 0xFF;
                return $"#{r:X2}{g:X2}{b:X2}";
            }
        }

        /// <summary>
        /// A very light (10% opacity) version of the dept color for row backgrounds.
        /// </summary>
        public string HtmlColorLight
        {
            get
            {
                if (Color == 0) return "rgba(52,58,64,0.08)";
                int r = Color & 0xFF;
                int g = (Color >> 8) & 0xFF;
                int b = (Color >> 16) & 0xFF;
                return $"rgba({r},{g},{b},0.10)";
            }
        }
    }

    /// <summary>
    /// One attendance row per employee per date — from VEmpTimes1 RIGHT OUTER JOIN VEmp.
    /// </summary>
    public class BiometricEmployeeRow
    {
        private string _deptId = string.Empty;
        private string _empId = string.Empty;
        public string DeptID { get => _deptId; set => _deptId = value?.Trim() ?? string.Empty; }
        public string EmpID  { get => _empId; set => _empId = value?.Trim() ?? string.Empty; }
        public string Name      { get; set; } = string.Empty;
        public int    EntryID   { get; set; }           // 0 = absent (no punch record)
        public DateTime? DT     { get; set; }
        public string InTime    { get; set; } = string.Empty;
        public string OutTime   { get; set; } = string.Empty;
        public double Hrs       { get; set; }
        public double LateHours { get; set; }
        public double ExtraHrs  { get; set; }

        public bool IsAbsent => EntryID == 0;

        /// <summary>Formats Hrs as H:MM string.</summary>
        public string NetTimeDisplay
        {
            get
            {
                if (Hrs <= 0) return string.Empty;
                int h = (int)Hrs;
                int m = (int)Math.Round((Hrs - h) * 60);
                return $"{h}:{m:D2}";
            }
        }

        /// <summary>Formats LateHours as H:MM string.</summary>
        public string LateTimeDisplay
        {
            get
            {
                if (LateHours <= 0) return string.Empty;
                int h = (int)LateHours;
                int m = (int)Math.Round((LateHours - h) * 60);
                return $"{h}:{m:D2}";
            }
        }
    }

    /// <summary>
    /// IFace (ZKTeco) biometric machine record from AttendanceMachine table.
    /// Only MachineType = 3 (IFace) machines are loaded.
    /// </summary>
    public class BiometricMachineItem
    {
        public int    EntryID     { get; set; }
        public string IPAddress   { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public int    MachineNo   { get; set; }
        public int    MachineType { get; set; }
        public string Clientkey   { get; set; } = "Default";

        public string DisplayText => $"{Description} ({IPAddress}){(string.IsNullOrWhiteSpace(Clientkey) || Clientkey.Equals("Default", StringComparison.OrdinalIgnoreCase) ? "" : $" [{Clientkey}]")}";
    }

    /// <summary>
    /// A punch record read from the IFace machine — used to call TakeAttendanceService.
    /// </summary>
    public class IFacePunchRecord
    {
        public string    EmpID            { get; set; } = string.Empty;
        public DateTime  AttDate          { get; set; }
        public string    AttTime          { get; set; } = string.Empty;  // "HH:mm"
        /// <summary>
        /// Exact unadjusted punch timestamp from the biometric device (including seconds).
        /// Used for accurate chronological sorting across night-shift rollovers.
        /// Nullable for backwards compatibility with older Sync Agents.
        /// </summary>
        public DateTime? RawPunchDateTime { get; set; }
    }

    /// <summary>
    /// Command dispatched from cloud VPS to an office sync agent.
    /// </summary>
    public class BiometricAgentReadCommand
    {
        public string RequestId    { get; set; } = string.Empty;
        public string IPAddress    { get; set; } = string.Empty;
        public int    MachineNo    { get; set; } = 1;
        public int    PortNo       { get; set; } = 4370;
        public string Prefix       { get; set; } = "EMP";
        public bool   ClearLogs    { get; set; } = false;
        public string UserName     { get; set; } = "System";
        public string ComputerName { get; set; } = "Unknown";
    }

    /// <summary>
    /// Result returned by the sync agent to the cloud VPS after reading the machine.
    /// Carries full machine/user metadata so spooled retries and late completions
    /// still log accurately to AttendanceMachineReadLog even after a VPS restart.
    /// </summary>
    public class BiometricAgentReadResult
    {
        public string    RequestId          { get; set; } = string.Empty;
        public bool      Success            { get; set; }
        public string    ErrorMessage       { get; set; } = string.Empty;
        public List<IFacePunchRecord> Punches { get; set; } = new();
        public string    ClientKey          { get; set; } = string.Empty;
        public string    IPAddress          { get; set; } = string.Empty;
        public int       MachineNo          { get; set; } = 1;
        public string    UserName           { get; set; } = string.Empty;
        public string    ComputerName       { get; set; } = string.Empty;
        public DateTime? ReadStartTime      { get; set; }
        public DateTime? ReadEndTime        { get; set; }
        public bool      IsSpoolRetry       { get; set; }
        public bool      ClearLogsRequested { get; set; }
        public bool      ClearLogsSucceeded { get; set; }
        public List<string> SkippedRawEntries { get; set; } = new();
    }

    /// <summary>
    /// Server acknowledgement returned by BiometricAgentHub.ReportReadResult
    /// ONLY after punches have been durably committed to SQL Server.
    /// </summary>
    public class BiometricBatchAck
    {
        public bool   Accepted          { get; set; }
        public bool   Success           { get; set; }
        public int    RecordsRead       { get; set; }
        public int    RecordsProcessed  { get; set; }
        public int    DuplicatesSkipped { get; set; }
        public int    UnknownEmployees  { get; set; }
        public string Message           { get; set; } = string.Empty;
        public string ErrorMessage      { get; set; } = string.Empty;
    }
}

