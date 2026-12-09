using DataAccessLibrary.Models.ViewModels.Stock;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Pages.Stock.RMIssuance
{
    public partial class RMIssuance : ComponentBase
    {
        [Inject] private Services.Stock.IRMIssuanceService RMIssuanceService { get; set; }
        [Inject] private Services.IAuditService AuditService { get; set; }
        [Inject] private Services.INotificationService NotificationService { get; set; }
        [Inject] private Services.IReportNavigationService ReportNavigation { get; set; }
        [Inject] private NavigationManager NavigationManager { get; set; }

        // State
        private bool ShowPicture { get; set; }
        private bool IsEmployee { get; set; } = true; // Toggle state
        private bool PrintWhenSaved { get; set; } = false;
        private bool IsSaving { get; set; } = false;

        private RMIssuanceSaveRequest Request { get; set; } = new() { DT = DateTime.Today };

        // Lookups
        private List<EmployeeLookupModel> AllEmployees = new();
        private List<MakerLookupModel> AllMakers = new();
        private List<DataAccessLibrary.Models.ViewModels.Stock.RMLookupModel> AllMaterials = new();
        private List<RMLocationModel> AvailableLocations = new();
        private List<RMHistoryRowModel> IssuanceHistory = new();

        // Selections
        private EmployeeLookupModel? SelectedEmployee;
        private MakerLookupModel? _selectedMaker;
        private MakerLookupModel? SelectedMaker
        {
            get => _selectedMaker;
            set
            {
                _selectedMaker = value;
                SelectedProductionIssuance = null;
                _ = LoadHistoryAsync();
            }
        }
        private EmployeeLookupModel? AuthorizedBy;
        
        private IssuanceReceiptLookupModel? _selectedProductionIssuance;
        private IssuanceReceiptLookupModel? SelectedProductionIssuance
        {
            get => _selectedProductionIssuance;
            set
            {
                _selectedProductionIssuance = value;
                Request.VI_RefID = value?.EntryID ?? 0;
                SelectedMaterial = null; // Clear material as the allowed list has changed
            }
        }

        private DataAccessLibrary.Models.ViewModels.Stock.RMLookupModel? _selectedMaterial;
        private DataAccessLibrary.Models.ViewModels.Stock.RMLookupModel? SelectedMaterial 
        { 
            get => _selectedMaterial; 
            set 
            {
                _selectedMaterial = value;
                _ = OnMaterialSelected();
            }
        }
        
        private RMLocationModel? SelectedLocation;
        private double QtyToIssue;
        private string CurrentUnit = "Qty";
        private double CurrentPrice = 0;
        private double TotalQtyInStock = 0;

        [SupplyParameterFromQuery(Name = "catalogType")]
        public int CatalogType { get; set; } = 0;

        private int _loadedCatalogType = -1;

        protected override async Task OnInitializedAsync()
        {
            try
            {
                _loadedCatalogType = CatalogType;
                var empTask = RMIssuanceService.GetEmployeesAsync();
                var makerTask = RMIssuanceService.GetMakersAsync();
                var matTask = RMIssuanceService.GetMaterialsAsync(CatalogType);

                await Task.WhenAll(empTask, makerTask, matTask);

                AllEmployees = empTask.Result.ToList();
                AllMakers = makerTask.Result.ToList();
                AllMaterials = matTask.Result.ToList();

                Request.UserName = AuditService.GetCurrentUserName();
                Request.MachineName = AuditService.GetClientIpAddress();
                Request.ItemCatalogType = CatalogType;
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Load Error", ex.Message);
            }
        }

        protected override async Task OnParametersSetAsync()
        {
            if (_loadedCatalogType != -1 && _loadedCatalogType != CatalogType)
            {
                _loadedCatalogType = CatalogType;
                Request.ItemCatalogType = CatalogType;
                SelectedMaterial = null;
                AllMaterials = (await RMIssuanceService.GetMaterialsAsync(CatalogType)).ToList();
            }
        }

        // -------------------------------------------------------------------------------------
        // Typeahead Searches
        // -------------------------------------------------------------------------------------
        private Task<IEnumerable<EmployeeLookupModel>> SearchEmployees(string searchText)
        {
            var results = string.IsNullOrWhiteSpace(searchText) 
                ? AllEmployees 
                : AllEmployees.Where(x => x.Display.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList();
            return Task.FromResult<IEnumerable<EmployeeLookupModel>>(results);
        }

        private Task<IEnumerable<MakerLookupModel>> SearchMakers(string searchText)
        {
            var results = string.IsNullOrWhiteSpace(searchText) 
                ? AllMakers 
                : AllMakers.Where(x => x.VenderName.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList();
            return Task.FromResult<IEnumerable<MakerLookupModel>>(results);
        }

        private async Task<IEnumerable<DataAccessLibrary.Models.ViewModels.Stock.RMLookupModel>> SearchMaterials(string searchText)
        {
            List<DataAccessLibrary.Models.ViewModels.Stock.RMLookupModel> source = AllMaterials;
            if (SelectedProductionIssuance != null)
            {
                source = (await RMIssuanceService.GetMaterialsByIssuanceAsync(SelectedProductionIssuance.EntryID)).ToList();
            }

            if (string.IsNullOrWhiteSpace(searchText))
                return source.Take(50);

            return source.Where(m => 
                (m.RMName != null && m.RMName.Contains(searchText, StringComparison.OrdinalIgnoreCase)) || 
                (m.RMID1 != null && m.RMID1.Contains(searchText, StringComparison.OrdinalIgnoreCase)))
                .Take(50);
        }

        private async Task<IEnumerable<IssuanceReceiptLookupModel>> SearchProductionIssuances(string searchText)
        {
            if (SelectedMaker == null) return Array.Empty<IssuanceReceiptLookupModel>();
            var issuances = await RMIssuanceService.GetProductionIssuancesAsync(SelectedMaker.VendID);
            
            if (string.IsNullOrWhiteSpace(searchText)) return issuances.Take(50);
            
            return issuances.Where(i => i.Display.Contains(searchText, StringComparison.OrdinalIgnoreCase)).Take(50);
        }

        private Task<IEnumerable<RMLocationModel>> SearchLocations(string searchText)
        {
            var results = string.IsNullOrWhiteSpace(searchText) 
                ? AvailableLocations 
                : AvailableLocations.Where(x => x.Display.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList();
            return Task.FromResult<IEnumerable<RMLocationModel>>(results);
        }

        // -------------------------------------------------------------------------------------
        // Actions
        // -------------------------------------------------------------------------------------
        private async Task OnMaterialSelected()
        {
            SelectedLocation = null;
            AvailableLocations.Clear();
            QtyToIssue = 0;
            CurrentUnit = "Qty";
            CurrentPrice = 0;
            TotalQtyInStock = 0;

            if (SelectedMaterial != null)
            {
                try
                {
                    var details = await RMIssuanceService.GetRMDetailsAsync(SelectedMaterial.RMID);
                    if (details != null)
                    {
                        CurrentUnit = details.Unit;
                        CurrentPrice = details.Rate ?? 0;
                        double queuedForMaterial = Request.Rows
                            .Where(r => r.RMID == SelectedMaterial.RMID)
                            .Sum(r => r.Qty);
                        TotalQtyInStock = Math.Max(0, Math.Round((details.QtyInStock ?? 0) - queuedForMaterial, 4));
                    }

                    var locs = (await RMIssuanceService.GetMaterialLocationsAsync(SelectedMaterial.RMID)).ToList();
                    var adjustedLocs = new List<RMLocationModel>();
                    foreach (var loc in locs)
                    {
                        string locBatch = loc.BatchNo ?? "";
                        string locLot = loc.LotNo ?? "";
                        double queuedOnLoc = Request.Rows
                            .Where(r => r.RMID == SelectedMaterial.RMID
                                     && r.Shelf_RefID == loc.Shelf_RefID
                                     && string.Equals(r.BatchNo ?? "", locBatch, StringComparison.OrdinalIgnoreCase)
                                     && string.Equals(r.LotNo ?? "", locLot, StringComparison.OrdinalIgnoreCase))
                            .Sum(r => r.Qty);

                        double remaining = Math.Round(loc.ShelfQty - queuedOnLoc, 4);
                        if (remaining > 0.0001)
                        {
                            loc.ShelfQty = remaining;
                            loc.Display = string.IsNullOrWhiteSpace(locBatch)
                                ? $"{loc.Store} ({loc.ShelfQty})"
                                : $"Batch:{locBatch} Lot:{locLot} {loc.Store} ({loc.ShelfQty})";
                            adjustedLocs.Add(loc);
                        }
                    }
                    AvailableLocations = adjustedLocs;
                }
                catch (Exception ex)
                {
                    NotificationService.ShowError("Error", $"Failed to load material details: {ex.Message}");
                }
            }
            StateHasChanged();
        }

        private void HandleQtyKeyUp(KeyboardEventArgs e)
        {
            if (e.Key == "Enter" && SelectedLocation != null && QtyToIssue > 0)
            {
                AddItem();
            }
        }

        private void AddItem()
        {
            if (SelectedMaterial == null || SelectedLocation == null || QtyToIssue <= 0) return;

            if (QtyToIssue > SelectedLocation.ShelfQty + 0.0001)
            {
                NotificationService.ShowWarning("Insufficient Stock", $"Cannot issue {QtyToIssue}. Only {SelectedLocation.ShelfQty} available in this location.");
                return;
            }

            var newRow = new RMIssuanceDetailRow
            {
                RMID = SelectedMaterial.RMID,
                RMID1 = SelectedMaterial.RMID1,
                RMName = SelectedMaterial.RMName,
                RMSize = SelectedMaterial.RMSize,
                SizeUnit = SelectedMaterial.SizeUnit,
                Unit = CurrentUnit,
                Store = SelectedLocation.Store,
                Location = SelectedLocation.Display,
                Shelf_RefID = SelectedLocation.Shelf_RefID,
                Qty = QtyToIssue,
                Rate = CurrentPrice,
                BatchNo = SelectedLocation.BatchNo ?? "",
                LotNo = SelectedLocation.LotNo ?? "",
                TotalQtyInStock = TotalQtyInStock
            };

            Request.Rows.Add(newRow);

            // Deduct locally from total and location so user can't double-issue beyond capacity
            SelectedLocation.ShelfQty = Math.Max(0, Math.Round(SelectedLocation.ShelfQty - QtyToIssue, 4));
            TotalQtyInStock = Math.Max(0, Math.Round(TotalQtyInStock - QtyToIssue, 4));

            // Reset selection for next item
            SelectedMaterial = null; // triggers OnMaterialSelected reset
            
            _ = LoadHistoryAsync(); // Fire-and-forget history load
        }

        private void RemoveItem(RMIssuanceDetailRow row)
        {
            Request.Rows.Remove(row);
            if (SelectedMaterial != null && SelectedMaterial.RMID == row.RMID)
            {
                _ = OnMaterialSelected();
            }
        }

        private async Task LoadHistoryAsync()
        {
            if (IsEmployee && SelectedEmployee != null)
            {
                IssuanceHistory = (await RMIssuanceService.GetIssuanceHistoryAsync(false, SelectedEmployee.EmpID, DateTime.Today.AddMonths(-2), DateTime.Today)).ToList();
            }
            else if (!IsEmployee && SelectedMaker != null)
            {
                IssuanceHistory = (await RMIssuanceService.GetIssuanceHistoryAsync(true, SelectedMaker.VendID.ToString(), DateTime.Today.AddMonths(-2), DateTime.Today)).ToList();
            }
            else
            {
                IssuanceHistory.Clear();
            }
            StateHasChanged();
        }

        private void Close()
        {
            NavigationManager.NavigateTo(CatalogType == 1 ? "/parts" : "/stock");
        }

        private async Task SaveAsync(bool saveAndNew)
        {
            if (IsSaving) return;

            if (!Request.Rows.Any())
            {
                NotificationService.ShowWarning("Validation", "No items added to issue.");
                return;
            }

            if (IsEmployee)
            {
                if (SelectedEmployee == null)
                {
                    NotificationService.ShowWarning("Validation", "Please select an Employee.");
                    return;
                }
                Request.IssdToEmpID = SelectedEmployee.Display;
                Request.MakerVendID = 0;
                Request.Vendor_AccNo = "";
                Request.Entry_Type = 0;
                Request.Vendor_PO_No = "";
                Request.FCO_OrderNo = "";
            }
            else
            {
                if (SelectedMaker == null)
                {
                    NotificationService.ShowWarning("Validation", "Please select a Vendor.");
                    return;
                }
                Request.MakerVendID = SelectedMaker.VendID;
                Request.Vendor_AccNo = SelectedMaker.AccNo ?? SelectedMaker.VendID1 ?? "";
                Request.IssdToEmpID = "";
                Request.Entry_Type = 0;
                Request.Vendor_PO_No = "";
                Request.FCO_OrderNo = "";
            }

            if (AuthorizedBy == null)
            {
                NotificationService.ShowWarning("Validation", "Please select Authorized By.");
                return;
            }
            Request.AuthorizedByEmpID = AuthorizedBy.Display;
            Request.ItemCatalogType = CatalogType;

            IsSaving = true;
            StateHasChanged();

            try
            {
                string newIssNo = await RMIssuanceService.SaveIssuanceTransactionAsync(Request);

                NotificationService.ShowSuccess("Saved", $"Issuance Note #{newIssNo} saved successfully.");

                if (PrintWhenSaved)
                {
                    await ReportNavigation.PrintReportAsync(new Services.ReportRequest
                    {
                        ReportName = "IssuanceNote.rpt",
                        SelectionFormula = $"{{IssItemsSimple.IssNo}}='{newIssNo}'"
                    });
                }

                if (saveAndNew)
                {
                    // Reset
                    Request = new RMIssuanceSaveRequest { DT = DateTime.Today, UserName = Request.UserName, MachineName = Request.MachineName };
                    SelectedEmployee = null;
                    SelectedMaker = null;
                    SelectedProductionIssuance = null;
                    AuthorizedBy = null;
                    IssuanceHistory.Clear();
                }
                else
                {
                    Close();
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Save Failed", ex.Message);
            }
            finally
            {
                IsSaving = false;
                StateHasChanged();
            }
        }
    }
}
