using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.Configuration;
using DataAccessLibrary.Models.ViewModels;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Services.Export;
using Impulse.Services;

namespace Impulse.Pages.Export.Orders
{
    public partial class NewCustomerOrder : ComponentBase
    {
        [Parameter]
        public string? OrderNo { get; set; }

        [Inject]
        public ICustomerOrderService CustomerOrderService { get; set; } = default!;

        [Inject]
        public IDBHelperService DBHelperService { get; set; } = default!;

        [Inject]
        public NavigationManager NavigationManager { get; set; } = default!;

        [Inject]
        public Radzen.NotificationService NotificationService { get; set; } = default!;

        [Inject]
        public Impulse.Services.WorkflowTasks.IWorkflowTaskEngine WorkflowTaskEngine { get; set; } = default!;

        [Inject]
        public Microsoft.AspNetCore.Components.Authorization.AuthenticationStateProvider AuthStateProvider { get; set; } = default!;

        [Inject]
        public Impulse.Services.Common.IEntityAttachmentService AttachmentService { get; set; } = default!;

        [Inject]
        public Microsoft.Extensions.Configuration.IConfiguration Configuration { get; set; } = default!;

        // bound model
        public CustomerOrderViewModel Order { get; set; } = new();

        // list of deleted line items tracking
        public List<int> DeletedItemIds { get; set; } = new();

        // layout state
        public string ActiveTab { get; set; } = "ArticleDetail";
        public bool IsSaving { get; set; } = false;
        public bool IsUsedInProforma { get; set; } = false;
        public bool IsAutoProformaEnabled { get; set; } = false;
        public bool IsManualInternalRefEnabled { get; set; } = false;
        private bool _isInternalRefManuallyEdited = false;
        public int AttachmentCount { get; set; } = 0;
        public bool IsAiPoModalOpen { get; set; } = false;

        // lookup lists
        public List<CompanyLookupModel> Companies { get; set; } = new();
        public List<CustomerLookupModel> Customers { get; set; } = new();
        public List<string> Countries { get; set; } = new();
        public List<GenericDropDownModel> TradeTermsList { get; set; } = new();
        public List<GenericDropDownModel> PaymentTermsList { get; set; } = new();
        public List<GenericDropDownModel> ShippingMethods { get; set; } = new();
        public List<GenericDropDownModel> Qualities { get; set; } = new();
        public List<GenericDropDownModel> FinishingQualities { get; set; } = new();
        public List<CustomerOrderItemViewModel> CatalogItems { get; set; } = new();
        public List<string> QuotationsList { get; set; } = new();

        // Helpers for typeahead selectors
        public CompanyLookupModel? SelectedCompany { get; set; }
        public CustomerLookupModel? SelectedCustomer { get; set; }
        public CustomerOrderItemViewModel? EditingItem { get; set; } = null;

        // Line-Item Add inputs
        public CustomerOrderItemViewModel NewItemInput { get; set; } = new();
        public CustomerOrderItemViewModel? SelectedCatalogItem { get; set; }
        public string SelectedQuotationNo { get; set; } = string.Empty;

        // Excel Import Lists
        public List<CustomerOrderItemViewModel> ExcelNICompany { get; set; } = new();
        public List<CustomerOrderItemViewModel> ExcelNICustomer { get; set; } = new();
        public List<CustomerOrderItemViewModel> ExcelOK { get; set; } = new();

        protected override async Task OnInitializedAsync()
        {
            await LoadLookups();
            IsAutoProformaEnabled = await CustomerOrderService.IsAutoProformaEnabledAsync();
            IsManualInternalRefEnabled = await CustomerOrderService.IsManualInternalRefEnabledAsync();

            if (!string.IsNullOrEmpty(OrderNo))
            {
                var ord = await CustomerOrderService.GetOrderAsync(OrderNo);
                if (ord != null)
                {
                    Order = ord;
                    SelectedCompany = Companies.FirstOrDefault(c => c.EntryID == Order.CompanyRefID);
                    SelectedCustomer = Customers.FirstOrDefault(c => c.CustCode == Order.CustCode);
                    if (SelectedCustomer != null)
                    {
                        Countries = await CustomerOrderService.GetCountriesForCustomerAsync(SelectedCustomer.CustCode);
                        await HandleCustomerCountryChanged(isEdit: true);
                    }

                    if (!string.IsNullOrEmpty(Order.OrderNo))
                    {
                        AttachmentCount = await AttachmentService.GetCountAsync("Order", Order.OrderNo, Order.CustCode);
                        IsUsedInProforma = await CustomerOrderService.IsOrderUsedInProformaAsync(Order.OrderNo);
                    }
                }
                else
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Error,
                        Summary = "Error",
                        Detail = "Order not found.",
                        Duration = 4000
                    });
                }
            }
            else
            {
                // Default values
                Order.DT = DateTime.Today;
                Order.DeliveryDT = DateTime.Today.AddMonths(2);
                Order.OrderRevisionDT = DateTime.Today;
                Order.OrderRevisionNo = 0;
                if (SelectedCompany != null)
                {
                    Order.CompanyRefID = SelectedCompany.EntryID;
                }
                await RefreshInternalRef();
            }
        }

        public void OnInternalRefInput(ChangeEventArgs e)
        {
            if (!IsManualInternalRefEnabled) return;
            Order.InternalRefNo = e.Value?.ToString() ?? string.Empty;
            _isInternalRefManuallyEdited = true;
        }

        private async Task RefreshInternalRef()
        {
            if (_isInternalRefManuallyEdited) return;

            try
            {
                int companyId = SelectedCompany?.EntryID ?? 1;
                string prevRef = Order.InternalRefNo;
                Order.InternalRefNo = await CustomerOrderService.GetNextInternalRefNoAsync(companyId, Order.DT);
                if (string.IsNullOrEmpty(OrderNo) && (string.IsNullOrEmpty(Order.OrderNo) || Order.OrderNo == prevRef))
                {
                    Order.OrderNo = Order.InternalRefNo;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to generate Internal Ref: {ex.Message}");
            }
        }

        public async Task OnOrderDateChanged(ChangeEventArgs e)
        {
            if (DateTime.TryParse(e.Value?.ToString(), out var dt))
            {
                Order.DT = dt;
                Order.DeliveryDT = dt.AddMonths(2);
                if (string.IsNullOrEmpty(OrderNo))
                {
                    await RefreshInternalRef();
                }
            }
        }

        private async Task LoadLookups()
        {
            try
            {
                var rawCompanies = await CustomerOrderService.GetCompaniesAsync();
                Companies = rawCompanies.Select(c => new CompanyLookupModel 
                { 
                    EntryID = int.TryParse(c.DropDownValue_ID, out int val) ? val : 1, 
                    CompanyName = c.DropDownValue_Description 
                }).ToList();

                Customers = await CustomerOrderService.GetCustomersAsync();
                TradeTermsList = await CustomerOrderService.GetTradeTermsAsync();
                PaymentTermsList = await CustomerOrderService.GetPaymentTermsAsync();
                ShippingMethods = await CustomerOrderService.GetShippingMethodsAsync();
                Qualities = await CustomerOrderService.GetQualitiesAsync();
                FinishingQualities = await CustomerOrderService.GetFinishingQualitiesAsync();

                if (Companies.Any())
                {
                    SelectedCompany = Companies.First();
                    Order.CompanyRefID = SelectedCompany.EntryID;
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Failed to load lookup configurations: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        public async Task<IEnumerable<CompanyLookupModel>> SearchCompanies(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText)) return Companies;
            return await Task.FromResult(Companies.Where(c => c.CompanyName.Contains(searchText, StringComparison.OrdinalIgnoreCase)).ToList());
        }

        public async Task OnCompanySelected(CompanyLookupModel? company)
        {
            SelectedCompany = company;
            Order.CompanyRefID = company?.EntryID ?? 0;
            if (company != null)
            {
                await RefreshInternalRef();
            }
        }

        public async Task<IEnumerable<CustomerLookupModel>> SearchCustomers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText)) return Customers;
            return await Task.FromResult(Customers.Where(c => 
                (!string.IsNullOrEmpty(c.CustCode) && c.CustCode.Contains(searchText, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrEmpty(c.Name) && c.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))
            ).ToList());
        }

        public async Task OnCustomerSelected(CustomerLookupModel? customer)
        {
            SelectedCustomer = customer;
            if (customer != null)
            {
                Order.CustCode = customer.CustCode;
                Countries = await CustomerOrderService.GetCountriesForCustomerAsync(customer.CustCode);
                if (Countries.Any())
                {
                    Order.Country = Countries.First();
                    await HandleCustomerCountryChanged();
                }
            }
            else
            {
                Order.CustCode = string.Empty;
                Countries.Clear();
                Order.Country = string.Empty;
                CatalogItems.Clear();
                QuotationsList.Clear();
            }
        }

        public async Task OnAiPoAppliedAsync(AiPoImportApplyPayload payload)
        {
            if (payload == null) return;

            if (payload.Customer != null)
            {
                await OnCustomerSelected(payload.Customer);
                if (!string.IsNullOrWhiteSpace(payload.Country) && Countries.Any())
                {
                    var matchedCountry = Countries.FirstOrDefault(c => string.Equals(c, payload.Country.Trim(), StringComparison.OrdinalIgnoreCase));
                    if (matchedCountry != null && !string.Equals(Order.Country, matchedCountry, StringComparison.OrdinalIgnoreCase))
                    {
                        Order.Country = matchedCountry;
                        await HandleCustomerCountryChanged();
                    }
                }
            }

            if (!string.IsNullOrWhiteSpace(payload.OrderNo))
            {
                Order.OrderNo = payload.OrderNo.Trim();
            }

            if (payload.OrderDate.HasValue)
            {
                Order.DT = payload.OrderDate.Value;
                if (string.IsNullOrEmpty(OrderNo))
                {
                    await RefreshInternalRef();
                    // Keep the buyer's PO number as OrderNo
                    if (!string.IsNullOrWhiteSpace(payload.OrderNo))
                    {
                        Order.OrderNo = payload.OrderNo.Trim();
                    }
                }
            }

            if (payload.DeliveryDate.HasValue)
            {
                Order.DeliveryDT = payload.DeliveryDate.Value;
            }

            if (!string.IsNullOrWhiteSpace(payload.Currency))
            {
                Order.Currency = payload.Currency.Trim();
            }

            if (!string.IsNullOrWhiteSpace(payload.TradeTerms))
            {
                var tt = TradeTermsList.FirstOrDefault(t =>
                    t.DropDownValue_Description.Contains(payload.TradeTerms.Trim(), StringComparison.OrdinalIgnoreCase) ||
                    payload.TradeTerms.Trim().Contains(t.DropDownValue_Description, StringComparison.OrdinalIgnoreCase));
                Order.TradeTerms = tt?.DropDownValue_Description ?? payload.TradeTerms.Trim();
            }

            if (!string.IsNullOrWhiteSpace(payload.PaymentTerms))
            {
                var pt = PaymentTermsList.FirstOrDefault(p =>
                    p.DropDownValue_Description.Contains(payload.PaymentTerms.Trim(), StringComparison.OrdinalIgnoreCase) ||
                    payload.PaymentTerms.Trim().Contains(p.DropDownValue_Description, StringComparison.OrdinalIgnoreCase));
                Order.PaymentTerms = pt?.DropDownValue_Description ?? payload.PaymentTerms.Trim();
            }

            if (!string.IsNullOrWhiteSpace(payload.ShippingMode))
            {
                var sm = ShippingMethods.FirstOrDefault(s =>
                    s.DropDownValue_Description.Contains(payload.ShippingMode.Trim(), StringComparison.OrdinalIgnoreCase) ||
                    payload.ShippingMode.Trim().Contains(s.DropDownValue_Description, StringComparison.OrdinalIgnoreCase));
                Order.ShippingMode = sm?.DropDownValue_Description ?? payload.ShippingMode.Trim();
            }

            if (payload.ReplaceExistingItems)
            {
                foreach (var existing in Order.OrderItems.Where(x => x.ID > 0))
                {
                    DeletedItemIds.Add(existing.ID);
                }
                Order.OrderItems.Clear();
            }

            int nextSort = Order.OrderItems.Any() ? Order.OrderItems.Max(x => x.SortNo) + 1 : 1;
            foreach (var item in payload.Items)
            {
                item.OrderNo = Order.OrderNo;
                item.SortNo = nextSort++;
                Order.OrderItems.Add(item);
            }

            ActiveTab = "ArticleDetail";
            NotificationService.Notify(new Radzen.NotificationMessage
            {
                Severity = Radzen.NotificationSeverity.Success,
                Summary = "PO Applied",
                Detail = $"Loaded {payload.Items.Count} item(s) from Purchase Order. Please review and click Save.",
                Duration = 4500
            });
            StateHasChanged();
        }

        public async Task OnCountryChanged(string country)
        {
            Order.Country = country;
            await HandleCustomerCountryChanged();
        }

        public async Task OnCountryChangedArgs(ChangeEventArgs e)
        {
            await OnCountryChanged(e.Value?.ToString() ?? string.Empty);
        }

        private async Task HandleCustomerCountryChanged(bool isEdit = false)
        {
            if (!string.IsNullOrEmpty(Order.CustCode) && !string.IsNullOrEmpty(Order.Country))
            {
                Order.Currency = await CustomerOrderService.GetCurrencyForCustomerAsync(Order.CustCode, Order.Country);

                var defaults = await CustomerOrderService.GetCustomerDefaultsAsync(Order.CustCode, Order.Country);
                if (defaults != null && !isEdit)
                {
                    Order.PaymentTerms = defaults.PaymentTerms;
                    Order.TradeTerms = defaults.TradeTerms;
                    Order.StampDT = defaults.Stamps;
                    Order.OrderRcvdVia = defaults.RcvdVia;
                }

                CatalogItems = await CustomerOrderService.GetCustomerCatalogItemsAsync(Order.CustCode, Order.Country);
                QuotationsList = await CustomerOrderService.GetQuotationNumbersAsync(Order.CustCode, Order.Country);
            }
        }

        // ------------------------------------------------------------------ //
        //  Grid / Line Item Actions
        // ------------------------------------------------------------------ //

        public async Task OnCatalogItemChanged(CustomerOrderItemViewModel? catItem)
        {
            SelectedCatalogItem = catItem;
            if (catItem != null)
            {
                NewItemInput.ItemCode = catItem.ItemCode;
                NewItemInput.CompItemCode = catItem.CompItemCode;
                NewItemInput.Description = catItem.Description;
                NewItemInput.Unit = catItem.Unit;
                NewItemInput.Price = catItem.Price;
                NewItemInput.Weight = catItem.Weight;
            }
            else
            {
                NewItemInput.ItemCode = string.Empty;
                NewItemInput.CompItemCode = string.Empty;
                NewItemInput.Description = string.Empty;
                NewItemInput.Price = 0;
                NewItemInput.Weight = 0;
            }
            await Task.CompletedTask;
        }

        public async Task OnFinishingTypeChanged(int index)
        {
            NewItemInput.Item_Finishing_Type = index;
            if (SelectedCatalogItem != null && index > 0)
            {
                string field = index == 1 ? "Temper_Rate" : "First_Inspection_Rate";
                decimal customRate = await CustomerOrderService.GetItemCustomRateAsync(Order.CustCode, Order.Country, SelectedCatalogItem.CompItemCode, field);
                NewItemInput.Price = customRate;
            }
            else if (SelectedCatalogItem != null)
            {
                NewItemInput.Price = SelectedCatalogItem.Price;
            }
        }

        public void SelectForEdit(CustomerOrderItemViewModel item)
        {
            EditingItem = item;

            // Copy values to input fields
            NewItemInput.ItemCode = item.ItemCode;
            NewItemInput.CompItemCode = item.CompItemCode;
            NewItemInput.Description = item.Description;
            NewItemInput.Unit = item.Unit;
            NewItemInput.Price = item.Price;
            NewItemInput.Qty = item.Qty;
            NewItemInput.Quality = item.Quality;
            NewItemInput.Stamps = item.Stamps;
            NewItemInput.Remarks = item.Remarks;
            NewItemInput.Weight = item.Weight;
            NewItemInput.Item_Finishing_Type = item.Item_Finishing_Type;
            NewItemInput.IW_OrderNo = item.IW_OrderNo;
            NewItemInput.IW_BatchNo = item.IW_BatchNo;
            NewItemInput.DeliveryDT = item.DeliveryDT;

            // Set catalog item selection
            SelectedCatalogItem = CatalogItems.FirstOrDefault(c => c.CompItemCode == item.CompItemCode);
        }

        public void CancelEdit()
        {
            EditingItem = null;
            NewItemInput = new();
            SelectedCatalogItem = null;
        }

        public void AddLineItem()
        {
            if (string.IsNullOrEmpty(NewItemInput.CompItemCode))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Select an item to add.",
                    Duration = 4000
                });
                return;
            }

            if (NewItemInput.Qty <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Quantity must be greater than zero.",
                    Duration = 4000
                });
                return;
            }

            if (EditingItem != null)
            {
                // Update existing item values
                EditingItem.ItemCode = NewItemInput.ItemCode;
                EditingItem.CompItemCode = NewItemInput.CompItemCode;
                EditingItem.Description = NewItemInput.Description;
                EditingItem.Price = NewItemInput.Price;
                EditingItem.Qty = NewItemInput.Qty;
                EditingItem.InvQty = NewItemInput.Qty;
                EditingItem.CustomPrice = NewItemInput.Price;
                EditingItem.Unit = NewItemInput.Unit;
                EditingItem.Quality = NewItemInput.Quality;
                EditingItem.Stamps = NewItemInput.Stamps;
                EditingItem.Remarks = NewItemInput.Remarks;
                EditingItem.Weight = NewItemInput.Weight;
                EditingItem.Item_Finishing_Type = NewItemInput.Item_Finishing_Type;
                EditingItem.Item_Finishing_Type_Text = NewItemInput.Item_Finishing_Type == 1 ? "Temper Inspection" : (NewItemInput.Item_Finishing_Type == 2 ? "First Inspection" : "Finished");
                EditingItem.IW_OrderNo = NewItemInput.IW_OrderNo;
                EditingItem.IW_BatchNo = NewItemInput.IW_BatchNo;
                EditingItem.DeliveryDT = NewItemInput.DeliveryDT;

                EditingItem = null;
            }
            else
            {
                // Validate duplicate line item against composite key (OrderNo, CompItemCode, DeliveryDT, Stamps, Quality, Remarks, Item_Finishing_Type)
                var duplicate = Order.OrderItems.FirstOrDefault(i =>
                    string.Equals(i.CompItemCode, NewItemInput.CompItemCode, StringComparison.OrdinalIgnoreCase) &&
                    i.DeliveryDT.Date == NewItemInput.DeliveryDT.Date &&
                    string.Equals(i.Stamps ?? "", NewItemInput.Stamps ?? "", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(i.Quality ?? "", NewItemInput.Quality ?? "", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(i.Remarks ?? "", NewItemInput.Remarks ?? "", StringComparison.OrdinalIgnoreCase) &&
                    i.Item_Finishing_Type == NewItemInput.Item_Finishing_Type);

                if (duplicate != null)
                {
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Warning,
                        Summary = "Duplicate Item Line",
                        Detail = $"Item '{NewItemInput.CompItemCode}' with matching delivery date, stamps, quality, and remarks already exists on row #{duplicate.SortNo}. Please update row #{duplicate.SortNo} or specify different delivery dates/remarks.",
                        Duration = 6000
                    });
                    return;
                }

                // Create and add new item
                var line = new CustomerOrderItemViewModel
                {
                    ItemCode = NewItemInput.ItemCode,
                    CompItemCode = NewItemInput.CompItemCode,
                    Description = NewItemInput.Description,
                    Price = NewItemInput.Price,
                    Qty = NewItemInput.Qty,
                    InvQty = NewItemInput.Qty,
                    CustomPrice = NewItemInput.Price,
                    Unit = NewItemInput.Unit,
                    Quality = NewItemInput.Quality,
                    Stamps = NewItemInput.Stamps,
                    Remarks = NewItemInput.Remarks,
                    Weight = NewItemInput.Weight,
                    Item_Finishing_Type = NewItemInput.Item_Finishing_Type,
                    Item_Finishing_Type_Text = NewItemInput.Item_Finishing_Type == 1 ? "Temper Inspection" : (NewItemInput.Item_Finishing_Type == 2 ? "First Inspection" : "Finished"),
                    IW_OrderNo = NewItemInput.IW_OrderNo,
                    IW_BatchNo = NewItemInput.IW_BatchNo,
                    DeliveryDT = NewItemInput.DeliveryDT,
                    SortNo = Order.OrderItems.Count + 1
                };
                Order.OrderItems.Add(line);
            }

            // Reset inputs (preserve DeliveryDT so user doesn't have to re-select it for each line)
            var keptDeliveryDt = NewItemInput.DeliveryDT;
            NewItemInput = new() { DeliveryDT = keptDeliveryDt };
            SelectedCatalogItem = null;
        }

        public void RemoveLineItem(CustomerOrderItemViewModel item)
        {
            Order.OrderItems.Remove(item);
            if (item.ID > 0)
            {
                DeletedItemIds.Add(item.ID);
            }
            // Recalculate SortNo
            for (int i = 0; i < Order.OrderItems.Count; i++)
            {
                Order.OrderItems[i].SortNo = i + 1;
            }
        }

        public async Task LoadQuotation()
        {
            if (string.IsNullOrEmpty(SelectedQuotationNo)) return;
            try
            {
                var qItems = await CustomerOrderService.GetQuotationItemsAsync(SelectedQuotationNo);
                foreach (var qi in qItems)
                {
                    qi.SortNo = Order.OrderItems.Count + 1;
                    Order.OrderItems.Add(qi);
                }
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Success,
                    Summary = "Quotation Loaded",
                    Detail = $"{qItems.Count} items appended to order.",
                    Duration = 4000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Failed to load quotation: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        // ------------------------------------------------------------------ //
        //  Excel Import Actions
        // ------------------------------------------------------------------ //

        public async Task ImportExcelMock()
        {
            if (string.IsNullOrEmpty(Order.CustCode))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Select a Customer first.",
                    Duration = 4000
                });
                return;
            }

            try
            {
                await CustomerOrderService.ClearExcelImportTableAsync();

                // Mock Excel Row Insertions representing standard items
                await CustomerOrderService.InsertExcelImportRowAsync("02.790.00", "Periotomes Straight", 50, "Pcs", 3.25m, 0.035m, "SS", "UDMS1");
                await CustomerOrderService.InsertExcelImportRowAsync("99.999.99", "Unknown Item Missing Company Catalog", 20, "Pcs", 1.50m, 0.020m, "SS", "UDMS1");

                await CustomerOrderService.ProcessExcelImportAsync(Order.CustCode, Order.Country);

                ExcelNICompany = await CustomerOrderService.GetExcelImportErrorsAsync(true);
                ExcelNICustomer = await CustomerOrderService.GetExcelImportErrorsAsync(false);
                ExcelOK = await CustomerOrderService.GetExcelImportOkAsync(Order.CustCode, Order.Country);

                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Info,
                    Summary = "Excel Processed",
                    Detail = "Excel sheet loaded with validations.",
                    Duration = 4000
                });
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Failed to process excel: {ex.Message}",
                    Duration = 4000
                });
            }
        }

        public void AppendExcelOkItems()
        {
            if (!ExcelOK.Any()) return;
            foreach (var item in ExcelOK)
            {
                item.SortNo = Order.OrderItems.Count + 1;
                Order.OrderItems.Add(item);
            }
            ExcelOK.Clear();
            NotificationService.Notify(new Radzen.NotificationMessage
            {
                Severity = Radzen.NotificationSeverity.Success,
                Summary = "Items Added",
                Detail = "Validated excel rows appended to line items.",
                Duration = 4000
            });
        }

        // ------------------------------------------------------------------ //
        //  Save Operations
        // ------------------------------------------------------------------ //

        public async Task SaveOrderAndClose()
        {
            if (IsSaving) return;

            if (SelectedCompany != null)
            {
                Order.CompanyRefID = SelectedCompany.EntryID;
            }

            if (Order.CompanyRefID <= 0)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Please select a valid Company.",
                    Duration = 4000
                });
                return;
            }

            if (string.IsNullOrEmpty(Order.OrderNo))
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "Order No is required.",
                    Duration = 4000
                });
                return;
            }

            if (!Order.OrderItems.Any())
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Warning,
                    Summary = "Validation",
                    Detail = "At least one item line must be added.",
                    Duration = 4000
                });
                return;
            }

            IsSaving = true;
            try
            {
                bool success = await CustomerOrderService.SaveOrderAsync(Order, DeletedItemIds);
                if (success)
                {
                    await TriggerDirectorAuthorizationTaskAsync(Order.OrderNo);
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Saved",
                        Detail = "Customer Order saved successfully and Director task created.",
                        Duration = 4000
                    });
                    Cancel();
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Save failed: {ex.Message}",
                    Duration = 4000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }

        public async Task SaveOrderAndStay()
        {
            if (IsSaving) return;

            if (SelectedCompany != null)
            {
                Order.CompanyRefID = SelectedCompany.EntryID;
            }
            if (Order.CompanyRefID <= 0 || string.IsNullOrEmpty(Order.OrderNo)) return;
            IsSaving = true;
            try
            {
                bool success = await CustomerOrderService.SaveOrderAsync(Order, DeletedItemIds);
                if (success)
                {
                    await TriggerDirectorAuthorizationTaskAsync(Order.OrderNo);
                    DeletedItemIds.Clear();
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Saved",
                        Detail = "Order saved and Director task created.",
                        Duration = 3000
                    });
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Save failed: {ex.Message}",
                    Duration = 4000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }

        public async Task SaveOrderAndNew()
        {
            if (IsSaving) return;

            if (SelectedCompany != null)
            {
                Order.CompanyRefID = SelectedCompany.EntryID;
            }
            if (Order.CompanyRefID <= 0 || string.IsNullOrEmpty(Order.OrderNo)) return;
            IsSaving = true;
            try
            {
                bool success = await CustomerOrderService.SaveOrderAsync(Order, DeletedItemIds);
                if (success)
                {
                    await TriggerDirectorAuthorizationTaskAsync(Order.OrderNo);
                    NotificationService.Notify(new Radzen.NotificationMessage
                    {
                        Severity = Radzen.NotificationSeverity.Success,
                        Summary = "Saved",
                        Detail = "Order saved and Director task created. Clearing form.",
                        Duration = 3000
                    });
                    Order = new()
                    {
                        DT = DateTime.Today,
                        DeliveryDT = DateTime.Today.AddMonths(2)
                    };
                    if (Companies.Any())
                    {
                        SelectedCompany = Companies.First();
                        Order.CompanyRefID = SelectedCompany.EntryID;
                    }
                    DeletedItemIds.Clear();
                    SelectedCustomer = null;
                    IsUsedInProforma = false;
                    _isInternalRefManuallyEdited = false;
                    await RefreshInternalRef();
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new Radzen.NotificationMessage
                {
                    Severity = Radzen.NotificationSeverity.Error,
                    Summary = "Error",
                    Detail = $"Save failed: {ex.Message}",
                    Duration = 4000
                });
            }
            finally
            {
                IsSaving = false;
            }
        }

        public void Cancel()
        {
            NavigationManager.NavigateTo("/export");
        }

        public void ChangeTab(string tabName)
        {
            ActiveTab = tabName;
        }

        private void OnAttachmentCountChanged(int count)
        {
            AttachmentCount = count;
            StateHasChanged();
        }

        public void AddRevision()
        {
            Order.OrderRevisionNo++;
            Order.OrderRevisionDT = DateTime.Today;
        }

        private async Task TriggerDirectorAuthorizationTaskAsync(string orderNo)
        {
            try
            {
                var auth = await AuthStateProvider.GetAuthenticationStateAsync();
                var userName = auth.User.Identity?.Name ?? "User";
                var totalQty = Order.OrderItems.Sum(i => i.Qty);

                var pendingItems = Order.OrderItems.Where(i => !i.Authorized || i.Qty != i.AuthorizedQty).ToList();
                if (!pendingItems.Any()) return; // All items already authorized

                bool isPartialUpdate = Order.OrderItems.Any(i => i.Authorized && i.Qty == i.AuthorizedQty);
                bool showOrderNo = Configuration.GetSection("AppSettings").GetValue<bool>("ShowOrderNoInProductionOrderList", false);
                string displayOrderNo = (!showOrderNo && !string.IsNullOrWhiteSpace(Order.InternalRefNo))
                    ? Order.InternalRefNo.Trim()
                    : orderNo;

                string title = isPartialUpdate
                    ? $"Authorize New / Modified Articles for Order #{displayOrderNo}"
                    : $"Authorize Customer Order #{displayOrderNo}";

                string desc = isPartialUpdate
                    ? $"Order #{displayOrderNo} edited. {pendingItems.Count} article(s) require Director authorization (Total Order Qty: {totalQty:N0})."
                    : $"New Customer Order #{displayOrderNo} for {Order.CustCode} ({Order.OrderItems.Count} articles, Total Qty: {totalQty:N0}). Authorization required before production processing.";

                await WorkflowTaskEngine.CreateRoleTaskAsync(new Impulse.Services.WorkflowTasks.WorkflowTaskCreateRequest
                {
                    SourceEntityType = "CustomerOrder",
                    SourceEntityRefId = orderNo,
                    TargetRole = "Director",
                    Title = title,
                    Description = desc,
                    ActionUrl = $"/export/customer-order-list?orderNo={Uri.EscapeDataString(orderNo)}",
                    Priority = 2,
                    DueDate = DateTime.Today.AddDays(1),
                    CreatedBy = userName
                });
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Workflow task creation error: {ex.Message}");
            }
        }
    }
}
