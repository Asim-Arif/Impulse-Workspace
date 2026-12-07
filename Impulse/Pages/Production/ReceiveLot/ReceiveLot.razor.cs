using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.AspNetCore.Http;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services.Production;
using Impulse.Services;

namespace Impulse.Pages.Production.ReceiveLot
{
    public partial class ReceiveLot
    {
        [Inject]
        public IReceiveLotService ReceiveLotService { get; set; } = default!;

        [Inject]
        public IMakerPOService MakerPOService { get; set; } = default!;

        [Inject]
        public NavigationManager NavigationManager { get; set; } = default!;

        [Inject]
        public Radzen.NotificationService NotificationService { get; set; } = default!;

        [Inject]
        public IReportNavigationService ReportNavigationService { get; set; } = default!;

        [Inject]
        public AuthenticationStateProvider AuthenticationStateProvider { get; set; } = default!;

        [Inject]
        public IHttpContextAccessor HttpContextAccessor { get; set; } = default!;

        [Inject]
        public Impulse.Services.Setup.ISystemFieldConfigurationService FieldConfigService { get; set; } = default!;

        public bool RequireFactoryWorker { get; set; } = true;
        public bool RequireCheckedBy { get; set; } = true;
        public bool RequireCountedBy { get; set; } = true;

        public string SearchLotNo { get; set; } = string.Empty;
        public string MillCertNo { get; set; } = string.Empty;

        public LotSearchResultModel? LotHeader { get; set; }
        public List<MasterPOLineItemModel> Lines { get; set; } = new List<MasterPOLineItemModel>();

        public List<EmployeeLookupModel> AllEmployees { get; set; } = new List<EmployeeLookupModel>();
        public List<EmployeeLookupModel> AvailableEmployees { get; set; } = new List<EmployeeLookupModel>();
        public EmployeeLookupModel? SelectedWorker { get; set; }
        public List<EmployeeLookupModel> SelectedWorkers { get; set; } = new List<EmployeeLookupModel>();

        public EmployeeLookupModel? SelectedCheckedBy { get; set; }

        public bool PrintSlip { get; set; } = false;
        public bool IsSearching { get; set; } = false;
        public bool IsSaving { get; set; } = false;

        public bool ShowImagePreviewModal { get; set; } = false;
        public string PreviewImageBase64 { get; set; } = string.Empty;
        public string PreviewItemCode { get; set; } = string.Empty;

        public void OpenImagePreview(string imageBase64, string itemCode)
        {
            PreviewImageBase64 = imageBase64;
            PreviewItemCode = itemCode;
            ShowImagePreviewModal = true;
        }

        public void CloseImagePreview()
        {
            ShowImagePreviewModal = false;
            PreviewImageBase64 = string.Empty;
            PreviewItemCode = string.Empty;
        }

        public decimal TotalIssuedQty => Lines.Sum(l => l.IssQty);
        public decimal TotalPrevRcvdQty => Lines.Sum(l => l.PrevRcvdQty);
        public decimal TotalPendingQty => Lines.Sum(l => l.PendingQty);
        public decimal TotalReceivingQty => Lines.Sum(l => l.ReceivingQty);
        public decimal TotalReceivingWeight => Lines.Sum(l => l.ReceivingWeight ?? 0m);
        public decimal TotalReceivingValue => Lines.Sum(l => l.ReceivingQty * l.Rate);

        protected override async Task OnInitializedAsync()
        {
            AllEmployees = await MakerPOService.GetEmployeesAsync();
            AvailableEmployees = new List<EmployeeLookupModel>(AllEmployees);

            try
            {
                RequireFactoryWorker = await FieldConfigService.IsFieldRequiredAsync("Production", "LotReceiving", "FactoryWorker", defaultIfMissing: true);
                RequireCheckedBy = await FieldConfigService.IsFieldRequiredAsync("Production", "LotReceiving", "CheckedBy", defaultIfMissing: true);
                RequireCountedBy = await FieldConfigService.IsFieldRequiredAsync("Production", "LotReceiving", "CountedBy", defaultIfMissing: true);
            }
            catch
            {
                RequireFactoryWorker = true;
                RequireCheckedBy = true;
                RequireCountedBy = true;
            }
        }

        public async Task HandleSearchKeyUp(KeyboardEventArgs e)
        {
            if (e.Key == "Enter")
            {
                await SearchLotAsync();
            }
        }

        public async Task SearchLotAsync()
        {
            if (string.IsNullOrWhiteSpace(SearchLotNo))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Input Required",
                    Detail = "Please enter a valid Lot Number.",
                    Duration = 4000
                });
                return;
            }

            IsSearching = true;
            SelectedWorkers.Clear();
            SelectedWorker = null;
            try
            {
                var searchResult = await ReceiveLotService.SearchLotAsync(SearchLotNo.Trim());
                if (searchResult == null)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Warning,
                        Summary = "Lot Not Found",
                        Detail = $"No issued Lot found with Lot No: {SearchLotNo}",
                        Duration = 5000
                    });
                    LotHeader = null;
                    Lines.Clear();
                    return;
                }

                if (!searchResult.Authorized)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Error,
                        Summary = "Order Not Authorized",
                        Detail = $"Lot [{searchResult.LotNo}] has not been authorized yet.",
                        Duration = 5000
                    });
                    LotHeader = null;
                    Lines.Clear();
                    return;
                }

                if (searchResult.IsIssuancePendingDeletion)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Error,
                        Summary = "Issuance Locked",
                        Detail = $"Lot [{searchResult.LotNo}] issuance is currently awaiting Director deletion approval. Receiving is locked.",
                        Duration = 6000
                    });
                    LotHeader = null;
                    Lines.Clear();
                    return;
                }

                if (searchResult.AlreadyReceived)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Warning,
                        Summary = "Already Received",
                        Detail = $"Lot No [{searchResult.LotNo}] has already been received at this process step.",
                        Duration = 5000
                    });
                    LotHeader = null;
                    Lines.Clear();
                    return;
                }

                LotHeader = searchResult;
                Lines = await ReceiveLotService.GetLotLinesAsync(LotHeader.LotNo, LotHeader.EntryID);

                // Auto-fill ReceivingQty to PendingQty by default
                foreach (var line in Lines)
                {
                    line.ReceivingQty = Math.Max(0, line.PendingQty);
                }

                AvailableEmployees = new List<EmployeeLookupModel>(AllEmployees);

                // Auto-fetch factory worker from lot issuance if selected
                SelectedWorkers.Clear();
                SelectedWorker = null;

                if (!string.IsNullOrWhiteSpace(LotHeader.IssEmpID))
                {
                    var issuedWorker = AllEmployees.FirstOrDefault(e =>
                        string.Equals(e.EmpID?.Trim(), LotHeader.IssEmpID.Trim(), StringComparison.OrdinalIgnoreCase));

                    if (issuedWorker != null)
                    {
                        SelectedWorkers.Add(issuedWorker);
                    }
                    else
                    {
                        var fallbackWorker = new EmployeeLookupModel
                        {
                            EmpID = LotHeader.IssEmpID.Trim(),
                            Name = !string.IsNullOrWhiteSpace(LotHeader.IssEmpName) ? LotHeader.IssEmpName : LotHeader.IssEmpID.Trim(),
                            Designation = LotHeader.IssEmpDesignation ?? ""
                        };
                        SelectedWorkers.Add(fallbackWorker);
                        if (!AllEmployees.Any(e => string.Equals(e.EmpID?.Trim(), fallbackWorker.EmpID, StringComparison.OrdinalIgnoreCase)))
                        {
                            AllEmployees.Add(fallbackWorker);
                            AvailableEmployees.Add(fallbackWorker);
                        }
                    }
                }

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Lot Loaded",
                    Detail = $"Lot [{LotHeader.LotNo}] loaded for Process: {LotHeader.ProcessName}, Vendor: {LotHeader.VendorName}",
                    Duration = 4000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error Searching Lot",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsSearching = false;
            }
        }

        public Task<IEnumerable<EmployeeLookupModel>> SearchEmployees(string searchText)
        {
            if (AvailableEmployees == null || !AvailableEmployees.Any())
                return Task.FromResult(Enumerable.Empty<EmployeeLookupModel>());

            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<EmployeeLookupModel>>(AvailableEmployees);

            return Task.FromResult<IEnumerable<EmployeeLookupModel>>(
                AvailableEmployees.Where(e => (e.Name != null && e.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                                           || (e.EmpID != null && e.EmpID.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                                           || (e.Designation != null && e.Designation.Contains(searchText, StringComparison.OrdinalIgnoreCase))));
        }

        public Task<IEnumerable<EmployeeLookupModel>> SearchCheckedByEmployees(string searchText)
        {
            if (AllEmployees == null || !AllEmployees.Any())
                return Task.FromResult(Enumerable.Empty<EmployeeLookupModel>());

            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<EmployeeLookupModel>>(AllEmployees);

            return Task.FromResult<IEnumerable<EmployeeLookupModel>>(
                AllEmployees.Where(e => (e.Name != null && e.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                                     || (e.EmpID != null && e.EmpID.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                                     || (e.Designation != null && e.Designation.Contains(searchText, StringComparison.OrdinalIgnoreCase))));
        }

        public void AddWorker()
        {
            if (SelectedWorker != null && !SelectedWorkers.Any(w => w.EmpID == SelectedWorker.EmpID))
            {
                SelectedWorkers.Add(SelectedWorker);
                SelectedWorker = null;
            }
        }

        public void RemoveWorker(EmployeeLookupModel emp)
        {
            SelectedWorkers.Remove(emp);
        }

        public void ClearForm()
        {
            SearchLotNo = string.Empty;
            MillCertNo = string.Empty;
            LotHeader = null;
            Lines.Clear();
            SelectedWorkers.Clear();
            SelectedWorker = null;
            SelectedCheckedBy = null;
        }

        public async Task SaveReceiving()
        {
            if (IsSaving) return;

            if (LotHeader == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation Error",
                    Detail = "No Lot loaded.",
                    Duration = 4000
                });
                return;
            }

            if (RequireFactoryWorker && LotHeader.IsFactoryMaker && !SelectedWorkers.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Workers Required",
                    Detail = "Please select at least 1 in-house factory worker for this lot receiving.",
                    Duration = 4000
                });
                return;
            }

            if (RequireCheckedBy && SelectedCheckedBy == null)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Checked by Required",
                    Detail = "Please select 'Checked by' before saving the entry.",
                    Duration = 4000
                });
                return;
            }

            var activeReceivingLines = Lines.Where(l => l.ReceivingQty > 0).ToList();
            if (!activeReceivingLines.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Invalid Quantities",
                    Detail = "Please enter receiving quantity greater than zero for at least one item line.",
                    Duration = 4000
                });
                return;
            }

            if (RequireCountedBy)
            {
                foreach (var line in activeReceivingLines)
                {
                    if (line.SelectedCountedBy == null && string.IsNullOrWhiteSpace(line.CountedBy))
                    {
                        NotificationService.Notify(new Radzen.NotificationMessage
                        {
                            Severity = Radzen.NotificationSeverity.Warning,
                            Summary = "Counted By Required",
                            Detail = $"Please select 'Counted By' employee for item [{line.ItemCode}].",
                            Duration = 4000
                        });
                        return;
                    }
                }
            }

            foreach (var line in activeReceivingLines)
            {
                if (line.ReceivingQty > line.PendingQty)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Warning,
                        Summary = "Quantity Exceeds Pending Limit",
                        Detail = $"Item [{line.ItemCode}] receiving quantity ({line.ReceivingQty:N0}) exceeds pending quantity ({line.PendingQty:N0}).",
                        Duration = 5000
                    });
                    return;
                }
            }

            IsSaving = true;
            try
            {
                var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                string userName = authState?.User?.Identity?.Name ?? "System";
                int userId = 1;

                var httpContext = HttpContextAccessor.HttpContext;
                string machineName = "127.0.0.1";
                if (httpContext != null)
                {
                    string? ip = httpContext.Request.Headers["X-Forwarded-For"].FirstOrDefault();
                    if (string.IsNullOrEmpty(ip))
                    {
                        ip = httpContext.Connection.RemoteIpAddress?.ToString();
                    }
                    if (!string.IsNullOrEmpty(ip))
                    {
                        machineName = ip;
                    }
                    else
                    {
                        machineName = Environment.MachineName;
                    }
                }

                var headerPayload = new CreatePOReceivingHeaderModel
                {
                    IssuanceRefID = LotHeader.EntryID,
                    VendID = LotHeader.VendID,
                    ProcessID = LotHeader.ProcessID,
                    DT = DateTime.Today,
                    MillCertNo = MillCertNo,
                    CheckedByEmpID = SelectedCheckedBy?.EmpID ?? "",
                    FactoryEmpIDs = SelectedWorkers.Select(w => w.EmpID).ToList()
                };

                var linePayloads = activeReceivingLines.Select(l => new CreatePOReceivingLineModel
                {
                    VendIssdDetailEntryID = l.VendIssdDetailEntryID,
                    ItemCode = l.ItemCode,
                    OrderNo = l.OrderNo,
                    Rate = l.Rate,
                    RcvdQty = l.ReceivingQty,
                    RcvdWeight = l.ReceivingWeight,
                    CountedBy = l.SelectedCountedBy?.Name ?? (!string.IsNullOrWhiteSpace(l.CountedBy) ? l.CountedBy : (SelectedCheckedBy?.Name ?? "")),
                    Insp_EmpID = l.SelectedCountedBy?.EmpID ?? (!string.IsNullOrWhiteSpace(l.Insp_EmpID) ? l.Insp_EmpID : (SelectedCheckedBy?.EmpID ?? "")),
                    LotNo = string.IsNullOrWhiteSpace(l.LotNo) ? LotHeader.LotNo : l.LotNo,
                    ReWorkLot = l.ReWorkLot,
                    RepairType = l.RepairType,
                    ProcessID = l.ReturnProcessID > 0 ? l.ReturnProcessID : LotHeader.ProcessID
                }).ToList();

                long rcvHeaderId = await ReceiveLotService.SaveLotReceivingAsync(headerPayload, linePayloads, userName, userId, machineName);

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Lot Receiving Saved",
                    Detail = $"Receiving posted successfully for Lot [{LotHeader.LotNo}]. Entry ID: {rcvHeaderId}",
                    Duration = 5000
                });

                long issuanceEntryId = LotHeader.EntryID;
                bool authRequired = LotHeader.AuthRequired;

                if (PrintSlip)
                {
                    await ReportNavigationService.PrintReportAsync(new ReportRequest
                    {
                        ReportName = "IssSlipWithRcving.rpt",
                        SelectionFormula = $"{{VendIssued.EntryID}}={issuanceEntryId}"
                    });
                }

                ClearForm();

                if (authRequired)
                {
                    NavigationManager.NavigateTo($"/production/authorize-received?refId={rcvHeaderId}");
                    return;
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Save Failed",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }
    }
}
