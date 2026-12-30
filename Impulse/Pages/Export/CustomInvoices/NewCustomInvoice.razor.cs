using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Components.Export.NewCustomInvoiceTabs;
using Impulse.Services.Export;
using Impulse.Utilities;
using Microsoft.AspNetCore.Components;
using Microsoft.JSInterop;
using Radzen;

namespace Impulse.Pages.Export.CustomInvoices
{
    public partial class NewCustomInvoice
    {
        [Parameter] public string? CustomInvoiceNo { get; set; }
        [SupplyParameterFromQuery(Name = "invoiceNo")] public string? QueryInvoiceNo { get; set; }
        [SupplyParameterFromQuery(Name = "returnUrl")] public string? ReturnUrl { get; set; }

        private string? EffectiveInvoiceNo => !string.IsNullOrEmpty(QueryInvoiceNo) ? QueryInvoiceNo : CustomInvoiceNo;

        [Inject] private ICustomInvoiceService InvoiceService { get; set; } = default!;
        [Inject] private NotificationService NotificationService { get; set; } = default!;
        [Inject] private DialogService DialogService { get; set; } = default!;
        [Inject] private IJSRuntime JSRuntime { get; set; } = default!;
        [Inject] private Impulse.Services.Common.IEntityAttachmentService AttachmentService { get; set; } = default!;

        // ── Main Model ─────────────────────────────────────────────────────
        public CustomInvoiceViewModel Invoice { get; set; } = new();
        
        // ── State ──────────────────────────────────────────────────────────
        private bool IsEditMode => !string.IsNullOrEmpty(EffectiveInvoiceNo);
        private bool IsLoading = false;
        private int ActiveTab = 0; // Starts at 0: Invoice Items
        private int AttachmentCount = 0;

        // ── Tab refs ──────────────────────────────────────────────────────
        private OtherInfoTab? OtherInfoTabRef;

        // ── Lookups ────────────────────────────────────────────────────────
        private List<GenericDropDownModel> Companies = new();
        private List<CustomerLookupModel> AllCustomers = new();
        private CustomerLookupModel? SelectedCustomer;
        private List<string> Countries = new();
        private List<GenericDropDownModel> TradeTermsList = new();
        private List<GenericDropDownModel> PaymentTermsList = new();
        private List<GenericDropDownModel> ShippingMethods = new();
        
        private List<AgentLookupModel> ShippingAgents = new();
        private List<AgentLookupModel> InsuranceAgents = new();
        private List<CustomerBankModel> CustomerBanks = new();
        private List<CompanyBankAccountModel> CompanyBankAccounts = new();
        private List<ShippingAddressPresetModel> ShippingAddressPresets = new();
        private List<InvoiceToPresetModel> InvoiceToPresets = new();

        protected override async Task OnInitializedAsync()
        {
            IsLoading = true;
            try
            {
                await LoadInitialLookups();

                if (IsEditMode)
                {
                    await LoadCustomInvoice();
                }
                else
                {
                    Invoice.CompanyRefID = int.TryParse(Companies.FirstOrDefault()?.DropDownValue_ID, out int compId) ? compId : 1;
                    await OnCompanyChanged();
                    await OnDateChanged();
                }
            }
            catch (Exception ex)
            {
                ShowError("Error loading page: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        private async Task LoadInitialLookups()
        {
            Companies = await InvoiceService.GetCompaniesAsync();
            AllCustomers = await InvoiceService.GetCustomersAsync();
            TradeTermsList = await InvoiceService.GetTradeTermsAsync();
            PaymentTermsList = await InvoiceService.GetPaymentTermsAsync();
            ShippingMethods = await InvoiceService.GetShippingMethodsAsync();
            ShippingAgents = await InvoiceService.GetShippingAgentsAsync();
            InsuranceAgents = await InvoiceService.GetInsuranceAgentsAsync();
        }

        private async Task<IEnumerable<CustomerLookupModel>> SearchCustomers(string searchText)
        {
            await Task.Delay(1); // Yield
            if (string.IsNullOrWhiteSpace(searchText))
                return AllCustomers;
            return AllCustomers.Where(c => c.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase));
        }

        private async Task LoadCustomInvoice()
        {
            var data = await InvoiceService.GetCustomInvoiceAsync(EffectiveInvoiceNo!);
            if (data == null)
            {
                ShowError("Invoice not found.");
                await GoBack();
                return;
            }
            Invoice = data;
            
            SelectedCustomer = AllCustomers.FirstOrDefault(c => c.CustCode == Invoice.CustCode);
            if (SelectedCustomer != null)
            {
                Countries = await InvoiceService.GetCountriesForCustomerAsync(SelectedCustomer.CustCode);
            }
            await LoadDependentLookups();
            CalculateTotals();

            // Restore port selections (must be after rendering)
            await Task.Yield(); // allow Blazor to render
            if (OtherInfoTabRef != null)
            {
                OtherInfoTabRef.SetDisChargeCountryList(Countries);
                await OtherInfoTabRef.RestorePortSelectionsAsync();
            }

            if (!string.IsNullOrEmpty(Invoice.CustomInvoiceNo))
            {
                AttachmentCount = await AttachmentService.GetCountAsync("Invoice", Invoice.CustomInvoiceNo, Invoice.CustCode);
            }
        }

        private void OnAttachmentCountChanged(int count)
        {
            AttachmentCount = count;
            StateHasChanged();
        }

        private async Task OnCompanyChanged()
        {
            CompanyBankAccounts = await InvoiceService.GetCompanyBankAccountsAsync(Invoice.CompanyRefID);
            
            // Recalculate invoice number if new mode
            if (!IsEditMode)
            {
                await OnDateChanged();
            }
        }

        private async Task OnDateChanged()
        {
            // Legacy OrderDT_Change: only auto-generate invoice # when creating a new invoice
            if (IsEditMode) return;

            Invoice.CustomInvoiceNo = await InvoiceService.GetNextCustomInvoiceNumberAsync("IAA", Invoice.DT);
        }

        private async Task OnCustomerChanged(CustomerLookupModel? customer)
        {
            SelectedCustomer = customer;
            if (SelectedCustomer == null)
            {
                Invoice.CustCode = string.Empty;
                Invoice.Country = string.Empty;
                Countries.Clear();
                return;
            }

            Invoice.CustCode = SelectedCustomer.CustCode;
            Countries = await InvoiceService.GetCountriesForCustomerAsync(Invoice.CustCode);
            OtherInfoTabRef?.SetDisChargeCountryList(Countries);
            
            if (Countries.Count == 1)
            {
                Invoice.Country = Countries.First();
                await OnCountryChanged();
            }
        }

        private async Task OnCountryChanged()
        {
            if (string.IsNullOrEmpty(Invoice.CustCode) || string.IsNullOrEmpty(Invoice.Country)) return;
            
            Invoice.Currency = await InvoiceService.GetCurrencyForCustomerAsync(Invoice.CustCode, Invoice.Country);
            await LoadDependentLookups();
            
            // Update the discharge country list in OtherInfoTab
            OtherInfoTabRef?.SetDisChargeCountryList(Countries);
            
            if (!IsEditMode)
            {
                // Auto-fill addresses if we have exactly 1
                if (ShippingAddressPresets.Count == 1) Invoice.ComAgainst = ShippingAddressPresets[0].ShippingAddress;
                if (InvoiceToPresets.Count == 1) Invoice.InvoiceTo = InvoiceToPresets[0].InvoiceTo;
                
                // Fetch advance payments
                Invoice.AdvancePayments = await InvoiceService.GetAdvancePaymentsAsync(Invoice.CustCode);
            }
        }


        private async Task LoadDependentLookups()
        {
            CustomerBanks = await InvoiceService.GetCustomerBanksAsync(Invoice.CustCode, Invoice.Country);
            ShippingAddressPresets = await InvoiceService.GetShippingAddressPresetsAsync(Invoice.CustCode, Invoice.Country);
            InvoiceToPresets = await InvoiceService.GetInvoiceToPresetsAsync(Invoice.CustCode, Invoice.Country);
            await OnCompanyChanged(); // Ensure company banks are loaded
        }

        private void OnTotalsChanged()
        {
            CalculateTotals();
            StateHasChanged();
        }

        private async Task HandleAddItems((List<CustomPListModel> Items, string ProformaNo) data)
        {
            var selectedItems = data.Items;
            var proformaNo = data.ProformaNo;

            if (Invoice.LineItems.Count == 0 && !string.IsNullOrEmpty(proformaNo))
            {
                // Auto-populate headers from Proforma if this is the first items being added
                var proformaHeader = await InvoiceService.GetProformaHeaderAsync(proformaNo);
                if (proformaHeader != null)
                {
                    Invoice.TradeTerms = proformaHeader.TradeTerms ?? Invoice.TradeTerms;
                    Invoice.PartialShipment = proformaHeader.PartialShipment ?? Invoice.PartialShipment;
                    Invoice.TransShipment = proformaHeader.TransShipment ?? Invoice.TransShipment;
                    Invoice.PaymentTerms = proformaHeader.PaymentTerms ?? Invoice.PaymentTerms;
                    Invoice.Packaging = proformaHeader.Packaging ?? Invoice.Packaging;
                    Invoice.ShippingMode = proformaHeader.ShippingMode ?? Invoice.ShippingMode;
                    Invoice.CustomDT = proformaHeader.CustomDT ?? Invoice.CustomDT;
                    Invoice.InvoiceOf = proformaHeader.InvoiceOf ?? Invoice.InvoiceOf;
                    Invoice.ShippingAgentID = proformaHeader.ShippingAgentID ?? Invoice.ShippingAgentID;
                    Invoice.OurBankID = proformaHeader.OurBankID ?? Invoice.OurBankID;
                    Invoice.LoadPortID = proformaHeader.LoadPortID ?? Invoice.LoadPortID;
                    Invoice.DisPortID = proformaHeader.DisPortID ?? Invoice.DisPortID;
                    Invoice.Consignee = proformaHeader.Consignee ?? Invoice.Consignee;
                    Invoice.ComNotify = proformaHeader.ComNotify ?? Invoice.ComNotify;
                    Invoice.ComConsignee = proformaHeader.ComConsignee ?? Invoice.ComConsignee;
                    Invoice.ComPayTerms = proformaHeader.ComPayTerms ?? Invoice.ComPayTerms;
                }

                var otherCharges = await InvoiceService.GetProformaOtherChargesAsync(proformaNo);
                if (otherCharges != null && otherCharges.Any() && Invoice.OtherCharges.Count == 0)
                {
                    bool? confirmAdd = await DialogService.Confirm(
                        $"Proforma {proformaNo} has {otherCharges.Count} Other Charge(s). Do you want to add them to this invoice?",
                        "Proforma Other Charges",
                        new ConfirmOptions { OkButtonText = "Yes, Add", CancelButtonText = "No" });

                    if (confirmAdd == true)
                    {
                        int nextSno = 1;
                        foreach (var charge in otherCharges.OrderBy(c => c.SNo))
                        {
                            Invoice.OtherCharges.Add(new CustomInvoiceOtherChargeModel
                            {
                                EntryID = 0,
                                SNo = nextSno++,
                                ChargesDetail = charge.ChargesDetail,
                                ChargesAmt = charge.ChargesAmt,
                                Custom = true
                            });
                        }
                    }
                }
            }

            foreach (var item in selectedItems)
            {
                int totalQtyForThisEntry = Math.Max(1, (item.CartonTo - item.CartonFrom) + 1) * item.Qty;
                int proformaRefId = item.ProformaRefID > 0 ? item.ProformaRefID : item.OrderItemID;
                item.ProformaRefID = proformaRefId;
                
                // Add to InvoiceItems
                var existingItem = Invoice.LineItems.FirstOrDefault(x => x.RefID == proformaRefId);
                if (existingItem != null)
                {
                    existingItem.Qty += totalQtyForThisEntry;
                }
                else
                {
                    Invoice.LineItems.Add(new CustomInvoiceItemModel
                    {
                        RefID = proformaRefId,
                        ProformaInvoice = item.ProformaInvoice,
                        OrderNo = item.OrderNo,
                        ItemCode = item.ItemCode,
                        Description = item.Description,
                        Qty = totalQtyForThisEntry,
                        Price = item.Price,
                        CustomPrice = item.CustomPrice
                    });
                }

                // Add to Packing List
                item.ID = 0; // mark as new
                item.OrderItemID = 0; // resolved to CustomInvoiceItems.EntryID on save
                Invoice.PackingListItems.Add(item);
            }
            CalculateTotals();
            // Removed ActiveTab = 1 so the user stays on the Proforma Items tab to continue entering data
        }

        private void CalculateTotals()
        {
            Invoice.TotalAmount = Invoice.LineItems.Sum(x => x.Amount);
            Invoice.GrandTotal = Invoice.TotalAmount + Invoice.OtherCharges.Sum(x => x.ChargesAmt);
            Invoice.AmountInWords = NumberToWordsConverter.Convert((decimal)Invoice.GrandTotal, Invoice.Currency);
        }

        private async Task SaveAndStay() => await SaveInvoice(false);
        private async Task SaveAndClose() => await SaveInvoice(true);
        
        private async Task SaveAndNew()
        {
            if (await SaveInvoice(false))
            {
                var query = !string.IsNullOrWhiteSpace(ReturnUrl) ? $"?returnUrl={Uri.EscapeDataString(ReturnUrl)}" : string.Empty;
                NavManager.NavigateTo($"/export/custominvoices/new-custominvoice{query}", forceLoad: true);
            }
        }

        private async Task<bool> SaveInvoice(bool closeAfterSave)
        {
            if (IsLoading) return false;

            if (string.IsNullOrWhiteSpace(Invoice.CustomInvoiceNo))
            {
                ShowError("Invoice No is required.");
                return false;
            }
            if (string.IsNullOrWhiteSpace(Invoice.CustCode))
            {
                ShowError("Customer is required.");
                return false;
            }
            if (!Invoice.LineItems.Any())
            {
                ShowError("At least one item is required.");
                return false;
            }

            IsLoading = true;
            try
            {
                // Append zero-qty line items to DeletedLineItemIds without overwriting already-removed IDs
                foreach (var zeroItem in Invoice.LineItems.Where(x => x.Qty <= 0 && x.EntryID > 0))
                {
                    if (!Invoice.DeletedLineItemIds.Contains(zeroItem.EntryID))
                        Invoice.DeletedLineItemIds.Add(zeroItem.EntryID);
                }
                Invoice.LineItems.RemoveAll(x => x.Qty <= 0); // Cleanup

                bool success = await InvoiceService.SaveCustomInvoiceAsync(Invoice);
                if (success)
                {
                    Invoice.DeletedLineItemIds.Clear();
                    Invoice.DeletedPackingListIds.Clear();
                    Invoice.DeletedOtherChargeIds.Clear();
                    ShowSuccess("Saved successfully.");
                    if (closeAfterSave)
                        await GoBack();
                    else if (!IsEditMode)
                    {
                        var invNo = Uri.EscapeDataString(Invoice.CustomInvoiceNo);
                        var query = !string.IsNullOrWhiteSpace(ReturnUrl) ? $"&returnUrl={Uri.EscapeDataString(ReturnUrl)}" : string.Empty;
                        NavManager.NavigateTo($"/export/custominvoices/new-custominvoice?invoiceNo={invNo}{query}");
                    }
                    return true;
                }
                return false;
            }
            catch (Exception ex)
            {
                ShowError("Failed to save: " + ex.Message);
                return false;
            }
            finally
            {
                IsLoading = false;
            }
        }

        private async Task DeleteInvoice()
        {
            if (!IsEditMode) return;
            IsLoading = true;
            try
            {
                if (await InvoiceService.DeleteCustomInvoiceAsync(Invoice.CustomInvoiceNo))
                {
                    ShowSuccess("Deleted successfully.");
                    await GoBack();
                }
            }
            catch (Exception ex)
            {
                ShowError("Failed to delete: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        private async Task GoBack()
        {
            if (!string.IsNullOrWhiteSpace(ReturnUrl))
            {
                NavManager.NavigateTo(ReturnUrl);
            }
            else
            {
                await JSRuntime.InvokeVoidAsync("history.back");
            }
        }

        private void ShowSuccess(string msg) => NotificationService.Notify(NotificationSeverity.Success, "Success", msg, 3000);
        private void ShowError(string msg) => NotificationService.Notify(NotificationSeverity.Error, "Error", msg, 6000);
    }
}
