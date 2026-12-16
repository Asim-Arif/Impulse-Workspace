using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels;
using Microsoft.AspNetCore.Components;
using Radzen;
using Impulse.Components.Common;
using Impulse.Services;
using Impulse.Services.Common;

namespace Impulse.Pages.Accounts
{
    public partial class OnlinePaymentVoucher : ComponentBase, IDisposable
    {
        //private bool ShowEmployees = false;
        private string strVendorOrEmployee = string.Empty;
        private string strComputerName=string.Empty;
        private string strUserName=string.Empty;
        private VoucherViewModel voucherViewModel = new VoucherViewModel();
        private float fTaxRate=0;
        private float fTaxAmount = 0;
        private string VoucherNo { get; set; }=string.Empty;
        private bool EnableCostCenter = false;
        private string successMessage = string.Empty;
        private bool isError = false;
        private bool showTaxModal = false;
        private bool isSaving = false;
        private AttachmentModal? attachmentModalRef;
        private int attachmentCount = 0;
        private DateTime selectedDate = DateTime.Today;
        private string strBankBalance { get; set; } = "";

        private List<GenericDropDownModel> Employees = new List<GenericDropDownModel>();
        private List<GenericDropDownModel> Vendors = new List<GenericDropDownModel>();

        private List<GenericDropDownModel> paymentTypes = new List<GenericDropDownModel>();
        private List<GenericDropDownModel> ChequeTypes = new List<GenericDropDownModel>();
        private List<BankAccountInfo> bankAccounts = new List<BankAccountInfo>();
        private List<ChartOfAccountsModel> Accounts = new List<ChartOfAccountsModel>();
        private List<GenericDropDownModel> CostCenters = new List<GenericDropDownModel>();
        private List<GenericDropDownModel> TaxHeadTypes = new List<GenericDropDownModel>();

        private GenericDropDownModel? SelectedPaymentMethod = null;
        private GenericDropDownModel? SelectedEmployeeVendor = null;
        private BankAccountInfo? SelectedBankAccount = null;
        private ChartOfAccountsModel? SelectedAccount = null;
        private GenericDropDownModel? SelectedChequeType = null;
        private GenericDropDownModel? SelectedCostCenter = null;

        private VoucherLineItemViewModel newVoucherLine = new VoucherLineItemViewModel();
        private string validationMessage = string.Empty;
        private bool IsPrintWhenSaved = true;

        private Timer? _timer; // Declare the Timer object
        // Implement IDisposable to ensure the timer is cleaned up
        public void Dispose()
        {
            _timer?.Dispose();
        }
        protected override async Task OnInitializedAsync()
        {
            await InitializeData();

            strComputerName= _auditService.GetClientIpAddress();
            strUserName= _auditService.GetCurrentUserName();

            paymentTypes = await _voucherService.GetOnlineVoucherPaymentModes();
            if (paymentTypes != null && paymentTypes.Any()) //Select Default 
            {
                SelectedPaymentMethod = paymentTypes.FirstOrDefault(p => p.DropDownValue_Description == "Corporate Cheque") ?? paymentTypes.First();
            }
            Accounts = await _voucherService.GetTransactionalAccounts();

            bankAccounts = await _voucherService.GetBankAccounts();
            ChequeTypes = await _voucherService.GetValuesForDropDown("EnumValues", "EnumValue", "EnumDescription", " WHERE EnumName='BPV_Cheque_Type' ORDER BY EnumValue");
            CostCenters = await _voucherService.GetValuesForDropDown("CostCenters", "EntryID", "CostCenter", " ORDER BY CostCenter");

            Employees = await _voucherService.GetValuesForDropDown("Employees",  "EmpID", "EmpID +' { ' + Name +' '+ Designation +' ' + ISNULL(BankAccNo,'') +'} '", " ORDER BY EmpID");
            Vendors = await _voucherService.GetValuesForDropDown("Venders", "VendID", "AccTitle +' { ' + ISNULL(BankAccNo,'') +'} '", " ORDER BY AccTitle");

        }
        // This method handles the timer expiration
        private void HideSuccessMessage(object state)
        {
            // Use InvokeAsync to ensure the UI update runs on Blazor's synchronization context
            InvokeAsync(() =>
            {
                successMessage = string.Empty;
                StateHasChanged();
            });
            _timer?.Dispose();
        }

        [Inject]
        private IVoucherService _voucherService { get; set; } = null!;
        [Inject]
        private IAuditService _auditService { get; set; } = null!;

        [Inject]
        private IDBHelperService _idbHelperService { get; set; } = null!;

        [Inject]
        private INotificationService NotificationServiceManager { get; set; } = null!;

        [Inject]
        private IReportNavigationService ReportNavigationService { get; set; } = null!;

        [Inject]
        private Impulse.Services.WorkflowTasks.IWorkflowTaskEngine WorkflowTaskEngine { get; set; } = default!;

        [Inject]
        private Microsoft.AspNetCore.Components.Authorization.AuthenticationStateProvider VoucherAuthStateProvider { get; set; } = default!;

        [Inject]
        private IEntityAttachmentService AttachmentService { get; set; } = default!;

        [Parameter]
        public int p_bankId { get; set; }


        private async Task GetNextVoucherNo(DateTime selectedDate)
        {
            voucherViewModel.VchrNo = await _voucherService.GetNextVchrNo(selectedDate,"BPV");
            await LoadAttachmentCountAsync();
        }

        private async Task OnDTChanged(ChangeEventArgs e)
        {
            await GetNextVoucherNo(voucherViewModel.DT);
        }

        private async Task InitializeData()
        {
            isSaving = false;
            strVendorOrEmployee = "Vendor";
            // Initialize ChequeDetails if it's currently null
            if (voucherViewModel.ChequeDetails == null)
            {
                voucherViewModel.ChequeDetails = new ChequeViewModel();
            }
            //voucherViewModel.BillDate = DateTime.Now;
            voucherViewModel.TaxRate = 15;
            voucherViewModel.DT = DateTime.Today;
            voucherViewModel.ChequeDetails.ChequeDate = DateTime.Today;
            voucherViewModel.ChequeDetails.ChequeNo = string.Empty;
            voucherViewModel.ChequeDetails.Amount = 0;
            strBankBalance = string.Empty;
            voucherViewModel.LineItems.Clear();
            SelectedCostCenter = null;
            SelectedBankAccount = null;
            voucherViewModel.ChequeDetails.Description=string.Empty;
            voucherViewModel.Notes = string.Empty;
            voucherViewModel.ChequeDetails.Payee=string.Empty;
            
            // Later i'll change amount & get from GD            
            await GetNextVoucherNo(voucherViewModel.DT);                        
        }

        //private List<VoucherLineItemViewModel> VoucherLineList = new List<VoucherLineItemViewModel>();
        
        
        
        private async Task AddEntry()
        {

            if (SelectedAccount == null)
            {
                //validationMessage = "Please Select Account";
                NotificationServiceManager.ShowError("Please select Account No.", "You need to select account from the drop-down.");
                return;
            }
            if (EnableCostCenter && SelectedCostCenter == null)
            {
                NotificationServiceManager.ShowError("Please select Cost Center", "You need to select cost center from the drop-down.");
                return;
            }
            if (EnableCostCenter == false) 
            {
                
            }
            if (string.IsNullOrEmpty(newVoucherLine.Description)) 
            {
                NotificationServiceManager.ShowError("Error", "Please enter Description.");
                return;
            }
            if (newVoucherLine.Debit == 0 && newVoucherLine.Credit == 0) 
            {
                NotificationServiceManager.ShowError("Error", "Debit and Credit cannot both be zero.");
                return;
            }
            if (newVoucherLine.Debit != 0 && newVoucherLine.Credit != 0)
            {
                NotificationServiceManager.ShowError("Error", "Only one field (Debit or Credit) can have a value.");
                return;
            }
            if (newVoucherLine.Debit < 0 || newVoucherLine.Credit < 0)
            {
                NotificationServiceManager.ShowError("Error", "You can't have negative value in field (Debit or Credit).");
                return;
            }
            /*VoucherLineList.Add(new VoucherLineItemViewModel
            {
                AccNo = newVoucherLine.AccNo,
                AccTitle= newVoucherLine.AccTitle,
                Description=newVoucherLine.Description,
                CS_RefID=newVoucherLine.CS_RefID,
                CS_Description=newVoucherLine.CS_Description,
                Debit=newVoucherLine.Debit,
                Credit= newVoucherLine.Credit

            });*/


            var lineToAdd = new VoucherLineItemViewModel
            {
                AccNo = SelectedAccount.AccNo,
                AccTitle = SelectedAccount.AccTitle,
                Description = newVoucherLine.Description,
                CS_RefID = int.Parse(SelectedCostCenter?.DropDownValue_ID ?? "0"),
                CS_Description = SelectedCostCenter?.DropDownValue_Description ?? "",
                Debit = newVoucherLine.Debit,
                Credit = newVoucherLine.Credit
            };

            voucherViewModel.LineItems.Add(lineToAdd);

            //Update Cheque Amount
            voucherViewModel.ChequeDetails.Amount = voucherViewModel.TotalDebit - voucherViewModel.TotalCredit;

            // Clear form inputs
            newVoucherLine.Description = string.Empty;
            newVoucherLine.Debit = 0;
            newVoucherLine.Credit = 0;

            // flight no should not b blank after adding entry into list
            //SelectedFlightNo.FlightNo = string.Empty;
            //SelectedAccount.AccTitle = string.Empty;
            SelectedAccount = null;
            if (SelectedCostCenter != null)
                SelectedCostCenter = null;

            // Clear the validation message
            validationMessage = string.Empty;

        }

        private void RemoveVoucherLine(VoucherLineItemViewModel VLIVM)
        {
            voucherViewModel.LineItems.Remove(VLIVM);
            voucherViewModel.ChequeDetails.Amount = voucherViewModel.TotalDebit - voucherViewModel.TotalCredit;
            //VoucherLineList.Remove(VLIVM);
        }

        
        // NOW DATE DATA INTO DATABSE 
        
        
        private async Task SaveVoucher()
        {
            if (isSaving)
                return;

            VoucherLineItemViewModel systemLine = null;
            try
            {
                isSaving = true;
                // Ensure cipList has items
                if (voucherViewModel.LineItems == null || !voucherViewModel.LineItems.Any())
                {
                    NotificationServiceManager.ShowWarning("Error", "No items added. Please add items before saving.");
                    return;
                }
                if (voucherViewModel.ChequeDetails == null)
                {
                    NotificationServiceManager.ShowWarning("Error","No Cheque Details Found.");
                    return;
                }
                if (SelectedBankAccount == null)
                {
                    NotificationServiceManager.ShowWarning("Error", "Please select Bank Account.");
                    return;                    
                }
                if (string.IsNullOrEmpty(voucherViewModel.ChequeDetails?.ChequeNo))
                {
                    NotificationServiceManager.ShowWarning("Error", "Please enter Cheque No.");
                    return;                    
                }
                if (string.IsNullOrEmpty(voucherViewModel.ChequeDetails.chequeType)) 
                {
                    NotificationServiceManager.ShowWarning("Error", "Please select Cheque Type.");
                    return;
                }
                if (SelectedPaymentMethod==null)
                {
                    NotificationServiceManager.ShowWarning("Error", "Please select Payment Type.");
                    return;
                }
                if (string.IsNullOrEmpty(voucherViewModel.ChequeDetails.Payee))
                {
                    NotificationServiceManager.ShowWarning("Error", "Please enter Payee.");
                    return;
                }
                if (string.IsNullOrEmpty(voucherViewModel.ChequeDetails.Description))
                {
                    NotificationServiceManager.ShowWarning("Error", "Please enter Bank Narration.");
                    return;
                }
                if (string.IsNullOrEmpty(voucherViewModel.Notes))
                {
                    NotificationServiceManager.ShowWarning("Error", "Please enter Notes.");
                    return;
                }
                decimal dTotalDebit = 0;
                decimal dTotalCredit = 0;

                dTotalDebit=voucherViewModel.TotalDebit;
                dTotalCredit=voucherViewModel.TotalCredit+voucherViewModel.ChequeDetails.Amount;
                if (dTotalDebit != dTotalCredit) 
                {
                    NotificationServiceManager.ShowWarning("Error", "Can't post transaction when Debit and Credit are not equal.");
                    return;
                }
                //We need to add Bank Account Transaction details as Credit to our voucher line.
                systemLine = new VoucherLineItemViewModel
                {
                    AccNo = SelectedBankAccount.AccNo,
                    AccTitle = SelectedBankAccount.AccTitle,
                    Description = voucherViewModel.ChequeDetails.Description,
                    CS_RefID = 0,//int.Parse(SelectedCostCenter?.DropDownValue_ID ?? "0"),
                    CS_Description = "",//SelectedCostCenter?.DropDownValue_Description ?? "",
                    Debit = 0,
                    Credit = voucherViewModel.ChequeDetails.Amount,
                    IsSystemLine=true
                };
                voucherViewModel.LineItems.Add(systemLine);

                voucherViewModel.ChequeDetails.Posted = true;
                voucherViewModel.ChequeDetails.Payment = true;
                voucherViewModel.ChequeDetails.Bounced = false;
                voucherViewModel.ChequeDetails.ChqIsDue = false;
                voucherViewModel.ChequeDetails.ClearanceDT = null;

                voucherViewModel.ChequeDetails.ChqPrintingDone = false;


                voucherViewModel.Payee = voucherViewModel.ChequeDetails.Payee;                

                int iVendID = 0;
                string strEmpID = string.Empty;
                int iOnlineVchrType = 0;
                if (SelectedPaymentMethod.DropDownValue_ID == "0")  //Corporate Cheque
                {
                    iOnlineVchrType = 2;
                    iVendID = 0;
                }
                else
                {
                    iOnlineVchrType = 1;
                    if (SelectedEmployeeVendor!=null)
                    iVendID = int.Parse(SelectedEmployeeVendor.DropDownValue_ID);
                }
                if (ShowEmployees) 
                {
                    if (SelectedEmployeeVendor != null)
                    {
                        strEmpID = SelectedEmployeeVendor.DropDownValue_ID;
                    }                        
                    iVendID = 0;
                }
                voucherViewModel.Online_Vchr = true;
                voucherViewModel.Online_Vchr_Type = iOnlineVchrType;
                voucherViewModel.VendID = iVendID;
                voucherViewModel.EmpID = strEmpID;
                voucherViewModel.PaymentToEmp = ShowEmployees ? 1 : 0;
                
                var authState = await VoucherAuthStateProvider.GetAuthenticationStateAsync();
                string curUser = authState?.User?.Identity?.Name ?? voucherViewModel.UserName ?? "System";
                if (await WorkflowTaskEngine.IsApprovalRequiredAsync("VoucherCreation", curUser, authState?.User))
                {
                    int reqId = await WorkflowTaskEngine.RequestVoucherCreationAsync(voucherViewModel, "OPV", curUser);
                    isError = false;
                    NotificationServiceManager.ShowInformation("Submitted for Approval", $"Online Payment Voucher submitted for approval (#REQ-{reqId}).");
                    await ResetForm();
                    isSaving = false;
                    return;
                }

                string strReturnVchrNo = await VoucherService.SaveVoucherAsync(voucherViewModel);

                isError = false;
                //successMessage = "Data Saved Successfully!";
                NotificationServiceManager.ShowSuccess("Saved", "Transaction saved successfully.");

                if (IsPrintWhenSaved)
                {
                    ReportNavigationService.PrintVoucher(strReturnVchrNo);
                }
                //StateHasChanged();
                // Auto-hide the message after 10 seconds
                //await Task.Delay(3000);
                //_timer?.Dispose();
                // 2. Initialize a new timer that calls HideSuccessMessage after 3000ms (3 seconds)
                // Note: The timer starts immediately.
                //_timer = new Timer(
                //    callback: HideSuccessMessage,
                //    state: null,
                //    dueTime: 30000, // Wait 3000 milliseconds before first call
                //    period: Timeout.Infinite // Do not repeat
                //);

                //successMessage = string.Empty;
                //StateHasChanged(); // Update UI

                await ResetForm();
                
                //VoucherLineList.Clear();
                isSaving = false;
            }
            catch (Exception ex)
            {
                isError = true;
                //successMessage = $"{ex.Message}";
                /*_timer = new Timer(
                    callback: HideSuccessMessage,
                    state: null,
                    dueTime: 10000, // Maybe keep error messages visible longer (e.g., 10 seconds)
                    period: Timeout.Infinite
                );*/
                NotificationServiceManager.ShowError("Error", $"{ex.Message}");
                if (systemLine != null)
                {
                    voucherViewModel.LineItems.Remove(systemLine);
                }
                isSaving = false;
            }
            finally
            {
                isSaving = false;
            }
        }

        // RESET FORM AFTER SAVE DATA INTO DATABASE
        private async Task ResetForm()
        {
            await InitializeData();
            StateHasChanged();
        }

        private void GoToIndexPage()
        {
            Navigation.NavigateTo("/Banks", true);
        }

        private void OpenAttachmentModal()
        {
            if (string.IsNullOrWhiteSpace(voucherViewModel.VchrNo)) return;

            attachmentModalRef?.Open(
                entityType: "Voucher",
                entityId: voucherViewModel.VchrNo,
                displayName: $"Online Payment Voucher #{voucherViewModel.VchrNo}"
            );
        }

        private void OnAttachmentCountChanged(int count)
        {
            attachmentCount = count;
            StateHasChanged();
        }

        private async Task LoadAttachmentCountAsync()
        {
            if (!string.IsNullOrWhiteSpace(voucherViewModel.VchrNo))
            {
                try
                {
                    attachmentCount = await AttachmentService.GetCountAsync("Voucher", voucherViewModel.VchrNo);
                }
                catch
                {
                    attachmentCount = 0;
                }
            }
            else
            {
                attachmentCount = 0;
            }
        }
        
        
        private async Task<IEnumerable<BankAccountInfo>> SearchBankAccounts(string searchText)
        {
            return await Task.FromResult(bankAccounts.Where(x => x.AccTitle.ToLower().Contains(searchText.ToLower())).ToList());
        }
        private async Task SelectedResultChanged_BankAccounts(BankAccountInfo? selectedBankAccount)
        {
            SelectedBankAccount = selectedBankAccount;

            if (selectedBankAccount != null)
            {
                // Call the service and receive the bundled ChequeInfo object
                ChequeInfo info = await VoucherService.GetNewChequeNumbersByBankAccount(selectedBankAccount.AccNo);

                // Update the VoucherViewModel fields directly
                if (info != null)
                {
                    voucherViewModel.ChequeDetails.ChqBookNo = info.ChqBookNo;
                    voucherViewModel.ChequeDetails.ChequeNo = info.ChqNo;
                }
                

                voucherViewModel.ChequeDetails.BankID = selectedBankAccount.BankID;
                voucherViewModel.ChequeDetails.BankAccNo = selectedBankAccount.AccNo;
                voucherViewModel.ChequeDetails.CDate = voucherViewModel.DT;

                decimal balance = await VoucherService.GetBalance(selectedBankAccount.AccNo, voucherViewModel.DT);
                strBankBalance = balance.ToString("N2");
                StateHasChanged();
            }
        }
        private async Task<IEnumerable<GenericDropDownModel>> SearchChequeTypes(string searchText)
        {
            return await Task.FromResult(ChequeTypes.Where(x => x.DropDownValue_Description.ToLower().Contains(searchText.ToLower())).ToList());
        }
        private void SelectedResultChanged_ChequeTypes(GenericDropDownModel? selectedChequeType)
        {
            SelectedChequeType = selectedChequeType;
            voucherViewModel.ChequeDetails.chequeType = selectedChequeType.DropDownValue_Description;
        }
        private async Task<IEnumerable<GenericDropDownModel>> GetBPVPaymentTypes(string searchText)
        {
            //return await Task.FromResult(paymentTypes.Where(x => x.DropDownValue_Description.ToLower().Contains(searchText.ToLower())).ToList());
            return await Task.FromResult(
                paymentTypes
                    .Where(x => x.DropDownValue_Description
                        .Contains(searchText,StringComparison.OrdinalIgnoreCase))
                    .ToList());
        }
        private void SelectedResultChanged_BPVPaymentType(GenericDropDownModel? selectedPaymentMethod)
        {            
            SelectedPaymentMethod = selectedPaymentMethod;
            //newCIP.CardNo = SelectedCardNo.CardNo;
        }
        private void SelectedResultChanged_EmployeeVendor(GenericDropDownModel? selectedEmployeeVendor)
        {            
            SelectedEmployeeVendor = selectedEmployeeVendor;
            //newCIP.CardNo = SelectedCardNo.CardNo;
        }
        private async Task<IEnumerable<GenericDropDownModel>> GetEmployeesVendors(string searchText)
        {
            if (ShowEmployees)
            {
                return await Task.FromResult(
                Employees
                    .Where(x => x.DropDownValue_Description
                        .Contains(searchText, StringComparison.OrdinalIgnoreCase))
                    .ToList());
            }
            else 
            {
                return await Task.FromResult(
                Vendors
                    .Where(x => x.DropDownValue_Description
                        .Contains(searchText, StringComparison.OrdinalIgnoreCase))
                    .ToList());
            }
            
        }
        private async Task<IEnumerable<ChartOfAccountsModel>> GetTransactionAccounts(string searchText)
        {
            return await Task.FromResult(Accounts.Where(x => x.AccTitle.ToLower().Contains(searchText.ToLower())).ToList());
        }


        private void SelectedResultChanged_Account(ChartOfAccountsModel? selectedAccount)
        {
            SelectedAccount = selectedAccount;
            if (SelectedAccount != null && SelectedAccount.AccTitle != null)
            {
                newVoucherLine.AccTitle = SelectedAccount.AccTitle;
                newVoucherLine.AccNo = SelectedAccount.AccNo;
            }
            int iAccType = 0;
            iAccType = int.Parse(SelectedAccount.AccNo.Substring(0, 2));
            if (iAccType >= 31)
                EnableCostCenter = true;
            else
                EnableCostCenter = false;
            //newCIP.CardNo = SelectedCardNo.CardNo;
        }
        private async Task<IEnumerable<GenericDropDownModel>> SearchCostCenter(string searchText)
        {
            return await Task.FromResult(CostCenters.Where(x => x.DropDownValue_Description.ToLower().Contains(searchText.ToLower())).ToList());
        }
        private void SelectedResultChanged_CostCenter(GenericDropDownModel? selectedCostCenter)
        {
            SelectedCostCenter = selectedCostCenter;
        }
        
        private string GetAlertClass()
        {
            // Use the isError flag to return the appropriate Bootstrap class
            return isError ? "alert alert-danger" : "alert alert-success";
        }

        private string GetAlertTitle()
        {
            // Provide a different title based on the outcome
            return isError ? "Error!" : "Success!";
        }
        private bool _showEmployees;
        public bool ShowEmployees
        {
            get => _showEmployees;
            set
            {
                if (_showEmployees != value)
                {
                    _showEmployees = value;
                    HandleTypeChange(); // Call your logic here
                }
            }
        }

        private void HandleTypeChange()
        {
            // 1. Update the label we discussed earlier
            //strVendorOrEmployee = _showEmployees ? "Employee" : "Vendor";

            // 2. CRITICAL: Clear the selected account so you don't save 
            // a Vendor ID into an Employee slot by mistake.
            SelectedEmployeeVendor = null;

            // 3. Force UI refresh
            StateHasChanged();
        }
    }
}
