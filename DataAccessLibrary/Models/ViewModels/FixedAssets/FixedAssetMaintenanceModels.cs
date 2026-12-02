using System;

namespace DataAccessLibrary.Models.ViewModels.FixedAssets
{
    public class FixedAssetMaintenanceAssetItem
    {
        public string AssetID { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string DisplayText => string.IsNullOrWhiteSpace(AssetID) || AssetID == "0"
            ? Description
            : $"[{AssetID}] {Description}";
    }

    public class FixedAssetEmployeeLookupItem
    {
        public string EmpID { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string? FName { get; set; }
        public string? Designation { get; set; }
        public string? DeptName { get; set; }

        public string DisplayText
        {
            get
            {
                string prefix = string.IsNullOrWhiteSpace(EmpID) || EmpID == "0" ? "" : $"[{EmpID}] ";
                string extra = string.Empty;
                if (!string.IsNullOrWhiteSpace(Designation)) extra += $" — {Designation}";
                if (!string.IsNullOrWhiteSpace(DeptName)) extra += $" ({DeptName})";
                return $"{prefix}{Name}{extra}";
            }
        }
    }

    public class FixedAssetFuelSlipListItem
    {
        public int EntryID { get; set; }
        public string AssetID { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public DateTime? DT { get; set; }
        public int MeterReading { get; set; }
        public float Qty { get; set; }
        public string Fuel { get; set; } = string.Empty;
        public string EmpID { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string Remarks { get; set; } = string.Empty;
        public string UserName { get; set; } = string.Empty;
        public string MachineName { get; set; } = string.Empty;
        public DateTime? DTEntry { get; set; }

        public string AssetDisplay => string.IsNullOrWhiteSpace(AssetID) ? Description : $"({AssetID}) {Description}";
        public string EmployeeDisplay => string.IsNullOrWhiteSpace(EmpID) ? Name : $"({EmpID}) {Name}";
    }

    public class FixedAssetFuelSlipDto
    {
        public string AssetID { get; set; } = string.Empty;
        public DateTime DT { get; set; } = DateTime.Today;
        public int MeterReading { get; set; }
        public float Qty { get; set; }
        public string Fuel { get; set; } = "Super";
        public string EmpID { get; set; } = string.Empty;
        public string Remarks { get; set; } = string.Empty;
        public string UserName { get; set; } = string.Empty;
        public string MachineName { get; set; } = string.Empty;
    }

    public class FixedAssetRepairLogListItem
    {
        public int EntryID { get; set; }
        public string AssetID { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public DateTime? DT { get; set; }
        public string Remarks { get; set; } = string.Empty;
        public int MeterReading { get; set; }
        public DateTime? ScheduleDT { get; set; }
        public int CostOfRepair { get; set; }
        public string BillReference { get; set; } = string.Empty;
        public string UserName { get; set; } = string.Empty;
        public string MachineName { get; set; } = string.Empty;
        public DateTime? DTEntry { get; set; }

        public string AssetDisplay => string.IsNullOrWhiteSpace(AssetID) ? Description : $"({AssetID}) {Description}";
    }

    public class FixedAssetRepairLogDto
    {
        public string AssetID { get; set; } = string.Empty;
        public DateTime DT { get; set; } = DateTime.Today;
        public int MeterReading { get; set; }
        public DateTime ScheduleDT { get; set; } = DateTime.Today.AddDays(7);
        public int CostOfRepair { get; set; }
        public string BillReference { get; set; } = string.Empty;
        public string Remarks { get; set; } = string.Empty;
        public string UserName { get; set; } = string.Empty;
        public string MachineName { get; set; } = string.Empty;
    }
}
