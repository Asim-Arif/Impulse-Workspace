using Azure.Identity;
using BlazorBootstrap;
using BlazorContextMenu;
using DataAccessLibrary;
using DataAccessLibrary.DAC.Accounts;
using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models;
using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels;
using Impulse.Components.Common;
using Impulse.Services;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.CodeAnalysis.CSharp.Syntax;
using Microsoft.EntityFrameworkCore.Infrastructure.Internal;
using Microsoft.EntityFrameworkCore.Metadata.Internal;
using Microsoft.JSInterop;
using Microsoft.VisualBasic;
using Radzen;
using Radzen.Blazor.Markdown;
using System.Collections.ObjectModel;
using System.Security.AccessControl;
using System.Threading.Tasks;
using OpenXmlMenu = DocumentFormat.OpenXml.Office2010.CustomUI;

namespace Impulse.Pages.Accounts
{
    public partial class TransactionRegister : ComponentBase
    {
        private bool IsLoading=true;
        [Inject]
        private IVouchersDataAccess IVouchersDataAccess { get; set; }
        [Inject]
        private IDBHelper IDBHelper { get; set; }
        [Inject]
        protected IAccountReportingAccess AccountReportingAccess { get; set; }
        [Inject]
        private Impulse.Services.IReportNavigationService ReportNavigationService { get; set; } = null!;
        [Inject]
        private Impulse.Services.INotificationService NotificationService { get; set; } = null!;
        [Inject]
        private SecurityService SecurityService { get; set; } = default!;
        [Inject]
        private Impulse.Services.WorkflowTasks.IWorkflowTaskEngine WorkflowTaskEngine { get; set; } = default!;
        [Inject]
        private Impulse.Services.IChqBookDetail ChqBookService { get; set; } = default!;
        private List<GenericDropDownModel> Accounts = new List<GenericDropDownModel>();
        private List<AccountsReportingModel> AccountsList = new List<AccountsReportingModel>();
        private AccountsReportingModel CurrentAccount = new AccountsReportingModel();
        private AccountsReportingModel CurrentVoucher = new AccountsReportingModel();
        private List<AccountsReportingModel> LedgerDatafromDB { get; set; } = new List<AccountsReportingModel>();
        private List<AccountsReportingModel> LedgerDatafromDB_temp { get; set; } = new List<AccountsReportingModel>();
        private DateTime DtFrom { get; set; } = DateTime.Now;
        private DateTime DtTo { get; set; } = DateTime.Now;
        private HashSet<string> MakerBillVouchers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private HashSet<string> VendorBillVouchers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool IsMakerBillVisible = false;
        private bool IsVendorBillVisible = false;

        private string? StrVoucherType = null;

        private bool IsJournal = true;
        private bool IsBPV = true;
        private bool IsCPV = true;
        private bool IsCRV = true;
        private bool IsBRV = true;
        private string userName;
        private bool IsApprovalRequiredForDelete = false;
        private string VoucherDeleteApproverRole = "Director";
        [Parameter] public string? p_VchrNo { get; set; }
        private string? pVoucherNo;
        protected override async Task OnInitializedAsync()
        {
            IsLoading = true;
            try
            {
                IsLoading = true;
                Accounts = await IVouchersDataAccess.GetValuesForDropDown("Accounts", "AccNo", "AccTitle", " WHERE Parent=0 ORDER BY AccNo");
                string maxDateString = await IDBHelper.getSingleStringValue("MAX(VDate)", "Vouchers");

                CurrentAccount.DTFrom = DateTime.Parse(maxDateString); //new DateTime(DateTime.Now.Year, 7, 1);
                CurrentAccount.DTTo = DateTime.Parse(maxDateString);

                var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                var user = authState.User;
                userName = user.Identity.Name;

                AccountsList = Accounts
                    .Select(a => new AccountsReportingModel
                    {
                        AccNo = a.DropDownValue_ID,
                        AccTitle = a.DropDownValue_Description 
                    })
                    .ToList();
                IsLoading = false;
                //Console.WriteLine($"Voucher parameter: {p_VchrNo}");
                if (!string.IsNullOrEmpty(p_VchrNo))
                {
                    IsLoading = true;
                    pVoucherNo = p_VchrNo;

                    string VchrDT = await IDBHelper.getSingleStringValue("MAX(VDate)", "Vouchers", $"WHERE VchrNo='{@pVoucherNo}'");

                    CurrentAccount.DTFrom = DateTime.Parse(VchrDT);
                    CurrentAccount.DTTo = DateTime.Parse(VchrDT);

                    RefreshLedger();
                    await JS.InvokeVoidAsync("scrollToVoucher", p_VchrNo);
                }

            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error fetching Data: {ex.Message}");
            }
            finally
            {
                IsLoading = false;
            }
        }
        private void GoToIndexPage()
        {
            Navigation.NavigateTo("/", true);
        }

        private IEnumerable<IGrouping<string, AccountsReportingModel>> LedgerGroups;
        public string VoucherType { get; set; }
        private async Task RefreshLedger()
        {
            IsLoading = true;
            try
            {
                var strcond = "";
                var conditions = new List<string>();

                if (IsBPV) conditions.Add("LEFT(VchrNo, 3) = 'BPV'");
                if (IsCPV) conditions.Add("LEFT(VchrNo, 3) = 'CPV'");
                if (IsCRV) conditions.Add("LEFT(VchrNo, 3) = 'CRV'");
                if (IsBRV) conditions.Add("LEFT(VchrNo, 3) = 'BRV'");
                if (IsJournal) conditions.Add("LEFT(VchrNo, 3) NOT IN ('BPV', 'CPV', 'CRV', 'BRV')");

                if (IsJournal && IsBPV && IsCPV && IsCRV && IsBRV)
                {
                    // All types selected - no additional voucher filter needed
                    strcond = "";
                }
                else if (conditions.Any())
                {
                    strcond = $" AND ({string.Join(" OR ", conditions)})";
                }
                else
                {
                    strcond = " AND 1 = 0";
                }

                LedgerDatafromDB.Clear();
                LedgerGroups = null;

                var LedgerDataFromDb = await AccountReportingAccess.GetTransactionData(CurrentAccount.DTFrom,CurrentAccount.DTTo, strcond);
                LedgerDatafromDB = LedgerDataFromDb.ToList();
                LedgerGroups = LedgerDatafromDB.GroupBy(x => x.VoucherType);
                await LoadPostedBillsForVouchers();

                StateHasChanged();

            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error fetching Data: {ex.Message}");
            }
            finally
            {
                IsLoading = false;
                StateHasChanged();
            }
        }
        private AccountsReportingModel SelectedVoucher;
        private bool ShowModal = false;
        private bool IsEdit = false;
        private AttachmentModal? attachmentModalRef;
        string lastVoucher = null;

        private void OpenVoucherAttachments(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            if (account != null && !string.IsNullOrWhiteSpace(account.VchrNo))
            {
                attachmentModalRef?.Open(
                    entityType: "Voucher",
                    entityId: account.VchrNo,
                    displayName: $"Voucher #{account.VchrNo}"
                );
            }
        }
        private async Task EditSelectedVoucher(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            SelectedVoucher = account;
            var LedgerDataFromDb = await AccountReportingAccess.GetVoucherData(SelectedVoucher.VchrNo);
            LedgerDatafromDB_temp = LedgerDataFromDb.ToList();

            if (SelectedVoucher != null)
            {
                CurrentAccount = new AccountsReportingModel
                {
                    AccNo = SelectedVoucher.AccNo,
                    AccTitle = SelectedVoucher.AccTitle,
                    Debit = SelectedVoucher.Debit,
                    Credit = SelectedVoucher.Credit,
                    VchrNo = SelectedVoucher.VchrNo,
                    VDate = SelectedVoucher.VDate,
                    Description = SelectedVoucher.Description,
                    GeneratedBy = SelectedVoucher.GeneratedBy,
                    MachineName = SelectedVoucher.MachineName,
                    UserName = userName,
                };

                ShowModal = true;
                IsEdit = true;
            }
        }

        private async Task DeleteSelectedVoucher(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;

            CurrentVoucher = account;

            if (CurrentVoucher != null)
            {
                var LedgerDataFromDb = await AccountReportingAccess.GetVoucherData(CurrentVoucher.VchrNo);
                LedgerDatafromDB_temp = LedgerDataFromDb.ToList();

                SelectedVoucher = new AccountsReportingModel
                {
                    AccNo = account.AccNo,
                    AccTitle = account.AccTitle,
                    Debit = account.Debit,
                    Credit = account.Credit,
                    VchrNo = account.VchrNo,
                    VDate = account.VDate,
                    Description = account.Description,
                    GeneratedBy = account.GeneratedBy,
                    MachineName = account.MachineName,
                    UserName = userName
                };

                var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                IsApprovalRequiredForDelete = await WorkflowTaskEngine.IsApprovalRequiredAsync("VoucherDeletion", userName, authState.User);
                if (IsApprovalRequiredForDelete)
                {
                    var wfConfig = await WorkflowTaskEngine.GetWorkflowConfigAsync("VoucherDeletion");
                    VoucherDeleteApproverRole = !string.IsNullOrWhiteSpace(wfConfig?.ApproverRole) ? wfConfig.ApproverRole : "Director";
                }

                ShowModal = true;
                IsEdit = true;
            }
        }


        private async Task DeleteVoucher()
        {
            if (IsEdit == false || CurrentVoucher == null || SelectedVoucher == null)
                return;
            try
            {
                if (string.IsNullOrWhiteSpace(SelectedVoucher.DeleteReason))
                {
                    NotificationService.ShowWarning("Reason Required", "Please enter the reason for voucher deletion.");
                    return;
                }

                // Verify Password via Global Security Service
                bool isAuthorized = await SecurityService.VerifyActionAsync("DeleteVoucher");

                if (!isAuthorized)
                {
                    NotificationService.ShowError("Unauthorized", "Incorrect password or action cancelled.");
                    return;
                }

                var authState = await AuthenticationStateProvider.GetAuthenticationStateAsync();
                bool requiresApproval = await WorkflowTaskEngine.IsApprovalRequiredAsync("VoucherDeletion", userName, authState.User);

                if (requiresApproval)
                {
                    // Create task for approver role instead of deleting directly
                    await WorkflowTaskEngine.RequestVoucherDeletionAsync(
                        CurrentVoucher.VchrNo,
                        userName,
                        SelectedVoucher.DeleteReason,
                        SelectedVoucher.MachineName);

                    NotificationService.ShowSuccess("Request Submitted", $"Deletion request for Voucher #{CurrentVoucher.VchrNo} has been submitted for approval.");
                }
                else
                {
                    SelectedVoucher.UserName = userName;
                    SelectedVoucher.MachineName = string.IsNullOrWhiteSpace(SelectedVoucher.MachineName) ? Environment.MachineName : SelectedVoucher.MachineName;
                    await AccountReportingAccess.DeleteVoucher(SelectedVoucher, CurrentVoucher.VchrNo, false);

                    NotificationService.ShowSuccess("Voucher Deleted", $"Voucher #{CurrentVoucher.VchrNo} has been deleted successfully.");
                }

                ShowModal = false;
                CurrentVoucher = null;
                HideModal();
                RefreshLedger();
                StateHasChanged();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", $"Failed to submit deletion request: {ex.Message}");
                ShowModal = false;
            }
        }

        private void HideModal()
        {
            SelectedVoucher = null;
            ShowModal = false;
            IsEdit = false;
        }

        private bool bPrintCheque = false;
        private ChqListModel SelectedCheque = new ChqListModel();

        private async Task PrintVoucher(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            if (account != null && !string.IsNullOrEmpty(account.VchrNo))
            {
                try
                {
                    await ReportNavigationService.PrintReportAsync(new ReportRequest
                    {
                        ReportName = "Voucher.rpt",
                        SelectionFormula = $"{{VLedger.VchrNo}}='{account.VchrNo}'"
                    });
                }
                catch (Exception ex)
                {
                    NotificationService.ShowError("Report Error", $"Failed to print voucher: {ex.Message}");
                }
            }
        }

        private async Task ShowPrintChequeModal(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            if (account == null || string.IsNullOrEmpty(account.VchrNo)) return;

            SelectedCheque = new ChqListModel
            {
                AccNo = account.AccNo,
                AccTitle = account.AccTitle,
                ChqNo = account.ChqNo,
                Amount = account.Debit > 0 ? account.Debit : account.Credit,
                chqpayee = !string.IsNullOrEmpty(account.Handed_Over_To) ? account.Handed_Over_To : account.AccTitle,
                chqdesignation = string.Empty,
                chqcompany = "IAA",
                chqprintdate = account.ChqDate != DateTime.MinValue ? account.ChqDate : (account.VDate != DateTime.MinValue ? account.VDate : DateTime.Today),
                DeleteDescription = account.VchrNo
            };

            try
            {
                string csnoStr = await IDBHelper.getSingleStringValue("SNo", "VChqLedger", $"WHERE VchrNo='{account.VchrNo}'");
                if (double.TryParse(csnoStr, out double csno))
                {
                    SelectedCheque.CSNo = csno;
                }
            }
            catch { }

            bPrintCheque = true;
            StateHasChanged();
        }

        private void HidePrintCheque()
        {
            bPrintCheque = false;
            StateHasChanged();
        }

        private async Task PrintChequeConfirm()
        {
            try
            {
                if (SelectedCheque.CSNo > 0)
                {
                    SelectedCheque.UserName = userName ?? "System";
                    SelectedCheque.MachineName = Environment.MachineName;
                    await ChqBookService.ChangeChqStatus(SelectedCheque, SelectedCheque.ChqNo, SelectedCheque.CSNo, 2, 0);
                }

                string rptName = "";
                if (SelectedCheque.CSNo > 0)
                {
                    rptName = await IDBHelper.getSingleStringValue("ChqFormat", "VChqLedger", $"WHERE SNo={SelectedCheque.CSNo}");
                }

                if (string.IsNullOrWhiteSpace(rptName))
                {
                    rptName = "rptChq.rpt";
                }
                else
                {
                    rptName = rptName.Replace(".rpt", "", StringComparison.OrdinalIgnoreCase) + ".rpt";
                }

                string selectionFormula;
                if (SelectedCheque.CSNo > 0)
                {
                    selectionFormula = $"{{VChqLedger.SNo}}={SelectedCheque.CSNo}";
                }
                else
                {
                    selectionFormula = $"{{VLedger.VchrNo}}='{SelectedCheque.DeleteDescription}'";
                }

                static string EscCrystal(string? val) => (val ?? string.Empty).Replace("'", "''");
                string designation = SelectedCheque.chqdesignation == "-" ? "" : (SelectedCheque.chqdesignation ?? "");
                string company = SelectedCheque.chqcompany == "-" ? "" : (SelectedCheque.chqcompany ?? "");
                DateTime printDt = SelectedCheque.chqprintdate != DateTime.MinValue ? SelectedCheque.chqprintdate : DateTime.Today;

                await ReportNavigationService.PrintReportAsync(new ReportRequest
                {
                    ReportName = rptName,
                    SelectionFormula = selectionFormula,
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "Pay", $"'{EscCrystal(SelectedCheque.chqpayee)}'" },
                        { "Designation", $"'{EscCrystal(designation)}'" },
                        { "Company", $"'{EscCrystal(company)}'" },
                        { "PrintDT", $"#{printDt:yyyy-MM-dd}#" }
                    }
                });

                bPrintCheque = false;
                StateHasChanged();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Report Error", $"Failed to print cheque: {ex.Message}");
            }
        }

        private async Task PrintTransactionRegisterReport()
        {
            try
            {
                var crFilters = new List<string>();
                if (IsBPV) crFilters.Add("left({VLedger.VchrNo}, 3) = 'BPV' or left({VLedger.VchrNo}, 2) = 'BP'");
                if (IsCPV) crFilters.Add("left({VLedger.VchrNo}, 3) = 'CPV' or left({VLedger.VchrNo}, 2) = 'CP'");
                if (IsCRV) crFilters.Add("left({VLedger.VchrNo}, 3) = 'CRV' or left({VLedger.VchrNo}, 2) = 'CR'");
                if (IsBRV) crFilters.Add("left({VLedger.VchrNo}, 3) = 'BRV' or left({VLedger.VchrNo}, 2) = 'BR'");
                if (IsJournal) crFilters.Add("not (left({VLedger.VchrNo}, 3) in ['BPV', 'CPV', 'CRV', 'BRV'] or left({VLedger.VchrNo}, 2) in ['BP', 'CP', 'CR', 'BR'])");

                string typeFilter = "";
                if (IsJournal && IsBPV && IsCPV && IsCRV && IsBRV)
                {
                    typeFilter = ""; // All selected, no filter needed
                }
                else if (crFilters.Any())
                {
                    typeFilter = $" AND ({string.Join(" or ", crFilters)})";
                }
                else
                {
                    typeFilter = " AND 1=0";
                }
                string sel = $"{{VLedger.VDate}} >= #{CurrentAccount.DTFrom:yyyy-MM-dd}# AND {{VLedger.VDate}} <= #{CurrentAccount.DTTo:yyyy-MM-dd}#{typeFilter}";

                var request = new ReportRequest
                {
                    ReportName = "TransRpt1.rpt",
                    SelectionFormula = sel,
                    FormulaValues = new Dictionary<string, object>
                    {
                        { "Company", $"'IAA'" },
                        { "FromTo", $"'From {CurrentAccount.DTFrom:dd-MMM-yyyy} To {CurrentAccount.DTTo:dd-MMM-yyyy}'" }
                    }
                };

                await ReportNavigationService.PrintReportAsync(request);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Report Error", $"Failed to print register: {ex.Message}");
            }
        }

        private async Task LoadPostedBillsForVouchers()
        {
            try
            {
                MakerBillVouchers.Clear();
                VendorBillVouchers.Clear();

                var vchrs = LedgerDatafromDB
                    .Select(x => x.VchrNo)
                    .Where(v => !string.IsNullOrWhiteSpace(v))
                    .Distinct()
                    .ToList();

                if (!vchrs.Any()) return;

                for (int i = 0; i < vchrs.Count; i += 1000)
                {
                    var chunk = vchrs.Skip(i).Take(1000).ToList();
                    var makerList = await IDBHelper.getListasync<string>(
                        "SELECT DISTINCT VchrNo FROM MakerPostedBills WHERE VchrNo IN @chunk",
                        new { chunk });
                    if (makerList != null)
                    {
                        foreach (var v in makerList)
                        {
                            if (!string.IsNullOrEmpty(v)) MakerBillVouchers.Add(v);
                        }
                    }

                    var vendorList = await IDBHelper.getListasync<string>(
                        "SELECT DISTINCT VchrNo FROM VenderPostedBills WHERE VchrNo IN @chunk",
                        new { chunk });
                    if (vendorList != null)
                    {
                        foreach (var v in vendorList)
                        {
                            if (!string.IsNullOrEmpty(v)) VendorBillVouchers.Add(v);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading posted bills: {ex.Message}");
            }
        }

        private async Task OnRowMouseUp(MouseEventArgs e, string? vchrNo)
        {
            if (string.IsNullOrEmpty(vchrNo)) return;
            await CheckBillsForVoucher(vchrNo);
            StateHasChanged();
        }

        private async Task OnContextMenuAppearing(MenuAppearingEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            if (account != null && !string.IsNullOrEmpty(account.VchrNo))
            {
                await CheckBillsForVoucher(account.VchrNo);
            }
            else
            {
                IsMakerBillVisible = false;
                IsVendorBillVisible = false;
            }
            StateHasChanged();
        }

        private async Task CheckBillsForVoucher(string vchrNo)
        {
            if (string.IsNullOrEmpty(vchrNo))
            {
                IsMakerBillVisible = false;
                IsVendorBillVisible = false;
                return;
            }

            try
            {
                if (MakerBillVouchers.Contains(vchrNo))
                {
                    IsMakerBillVisible = true;
                }
                else
                {
                    string makerVchr = await IDBHelper.getSingleStringValue("VchrNo", "MakerPostedBills", $"WHERE VchrNo='{vchrNo}'");
                    IsMakerBillVisible = !string.IsNullOrEmpty(makerVchr);
                    if (IsMakerBillVisible) MakerBillVouchers.Add(vchrNo);
                }

                if (VendorBillVouchers.Contains(vchrNo))
                {
                    IsVendorBillVisible = true;
                }
                else
                {
                    string vendorVchr = await IDBHelper.getSingleStringValue("VchrNo", "VenderPostedBills", $"WHERE VchrNo='{vchrNo}'");
                    IsVendorBillVisible = !string.IsNullOrEmpty(vendorVchr);
                    if (IsVendorBillVisible) VendorBillVouchers.Add(vchrNo);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error checking bills for voucher {vchrNo}: {ex.Message}");
            }
        }

        private async Task PrintMakerBill(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            if (account != null && !string.IsNullOrEmpty(account.VchrNo))
            {
                try
                {
                    await ReportNavigationService.PrintReportAsync(new ReportRequest
                    {
                        ReportName = "MakerPostedBillsRcvWise.rpt",
                        SelectionFormula = $"{{MakerPostedBills.VchrNo}} = '{account.VchrNo}'"
                    });
                }
                catch (Exception ex)
                {
                    NotificationService.ShowError("Report Error", $"Failed to print Maker Bill: {ex.Message}");
                }
            }
        }

        private async Task PrintVendorBill(ItemClickEventArgs e)
        {
            var account = e.Data as AccountsReportingModel;
            if (account != null && !string.IsNullOrEmpty(account.VchrNo))
            {
                try
                {
                    await ReportNavigationService.PrintReportAsync(new ReportRequest
                    {
                        ReportName = "VenderPostedBill.rpt",
                        SelectionFormula = $"{{VenderPostedBills.VchrNo}} = '{account.VchrNo}'"
                    });
                }
                catch (Exception ex)
                {
                    NotificationService.ShowError("Report Error", $"Failed to print Vendor Bill: {ex.Message}");
                }
            }
        }
    }
}