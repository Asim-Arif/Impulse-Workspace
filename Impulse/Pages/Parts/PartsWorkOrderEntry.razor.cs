using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Parts
{
    public partial class PartsWorkOrderEntry : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private NavigationManager NavigationManager { get; set; } = default!;

        [SupplyParameterFromQuery(Name = "id")]
        public int? WorkOrderId { get; set; }

        [SupplyParameterFromQuery(Name = "custCode")]
        public string? QueryCustCode { get; set; }

        [SupplyParameterFromQuery(Name = "orderNo")]
        public string? QueryOrderNo { get; set; }

        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }

        protected PartsWorkOrderDto Model { get; set; } = new();
        protected List<string> Customers { get; set; } = new();
        protected List<string> CustomerOrders { get; set; } = new();
        protected List<PartsLookupItem> MainItemsWithBom { get; set; } = new();
        protected List<PartsOrderItemForWoDto> OrderItemsForPicker { get; set; } = new();
        protected Dictionary<int, List<PartsVariableGroupItemDto>> VariableGroupOptions { get; set; } = new();

        protected PartsLookupItem? SelectedManualMainItem { get; set; }
        protected int ManualMainQty { get; set; } = 1;

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;

            IsLoading = true;
            try
            {
                var custTask = PartsService.GetCustomersLookupAsync();
                var mainTask = PartsService.GetMainItemsWithBomLookupAsync();
                var vgTask = PartsService.GetVariableGroupsAsync();
                await Task.WhenAll(custTask, mainTask, vgTask);

                Customers = custTask.Result;
                MainItemsWithBom = mainTask.Result;
                VariableGroupOptions = vgTask.Result.ToDictionary(g => g.EntryID, g => g.Items);

                if (WorkOrderId.HasValue && WorkOrderId.Value > 0)
                {
                    var existing = await PartsService.GetWorkOrderByIdAsync(WorkOrderId.Value);
                    if (existing != null)
                    {
                        Model = existing;
                        if (!string.IsNullOrWhiteSpace(Model.CustCode))
                            CustomerOrders = await PartsService.GetOrdersByCustomerAsync(Model.CustCode);
                        if (!string.IsNullOrWhiteSpace(Model.OrderNo))
                            OrderItemsForPicker = await PartsService.GetOrderItemsForWorkOrderAsync(Model.OrderNo);
                    }
                }
                else
                {
                    if (!string.IsNullOrWhiteSpace(QueryCustCode))
                    {
                        Model.CustCode = QueryCustCode;
                        CustomerOrders = await PartsService.GetOrdersByCustomerAsync(Model.CustCode);
                    }
                    if (!string.IsNullOrWhiteSpace(QueryOrderNo))
                    {
                        Model.OrderNo = QueryOrderNo;
                        OrderItemsForPicker = await PartsService.GetOrderItemsForWorkOrderAsync(Model.OrderNo);
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Load Error", ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected Task<IEnumerable<string>> SearchCustomers(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<string>>(Customers);
            return Task.FromResult(Customers.Where(c => c.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<string>> SearchOrders(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<string>>(CustomerOrders);
            return Task.FromResult(CustomerOrders.Where(o => o.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsLookupItem>> SearchMainItems(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return Task.FromResult<IEnumerable<PartsLookupItem>>(MainItemsWithBom);
            return Task.FromResult(MainItemsWithBom.Where(m =>
                m.Code.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                m.Name.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected async Task OnCustomerChangedAsync(string? cust)
        {
            Model.CustCode = cust ?? string.Empty;
            Model.OrderNo = string.Empty;
            OrderItemsForPicker.Clear();
            CustomerOrders = string.IsNullOrWhiteSpace(Model.CustCode)
                ? new List<string>()
                : await PartsService.GetOrdersByCustomerAsync(Model.CustCode);
        }

        protected async Task OnOrderChangedAsync(string? orderNo)
        {
            Model.OrderNo = orderNo ?? string.Empty;
            OrderItemsForPicker = string.IsNullOrWhiteSpace(Model.OrderNo)
                ? new List<PartsOrderItemForWoDto>()
                : await PartsService.GetOrderItemsForWorkOrderAsync(Model.OrderNo);
        }

        protected void OnManualMainItemSelected(PartsLookupItem? item) => SelectedManualMainItem = item;

        protected async Task AddOrderItemToWorkOrderAsync(PartsOrderItemForWoDto oi)
        {
            int qty = oi.SuggestedQty > 0 ? oi.SuggestedQty : oi.OrderQty;
            await AddMainItemInternalAsync(oi.ItemID_Main, oi.ItemName, qty, oi.FOI_RefID);
        }

        protected async Task AddAllPendingOrderItemsAsync()
        {
            int added = 0;
            foreach (var oi in OrderItemsForPicker.Where(x => x.BomPartCount > 0 && x.SuggestedQty > 0))
            {
                if (!Model.Items.Any(i => string.Equals(i.ItemID_Main, oi.ItemID_Main, StringComparison.OrdinalIgnoreCase)))
                {
                    await AddMainItemInternalAsync(oi.ItemID_Main, oi.ItemName, oi.SuggestedQty, oi.FOI_RefID);
                    added++;
                }
            }
            if (added > 0)
                NotificationService.ShowSuccess("BOM Exploded", $"Added {added} main item(s) with exploded parts.");
            else
                NotificationService.ShowInformation("Info", "No additional pending items with Parts BOM found.");
        }

        protected async Task AddManualMainItemAsync()
        {
            if (SelectedManualMainItem == null)
            {
                NotificationService.ShowWarning("Validation", "Please select a Main Item.");
                return;
            }
            await AddMainItemInternalAsync(SelectedManualMainItem.Code, SelectedManualMainItem.Name, ManualMainQty <= 0 ? 1 : ManualMainQty, 0);
            SelectedManualMainItem = null;
            ManualMainQty = 1;
        }

        private async Task AddMainItemInternalAsync(string mainItemId, string mainItemName, int qty, int foiRefId)
        {
            if (Model.Items.Any(i => string.Equals(i.ItemID_Main, mainItemId, StringComparison.OrdinalIgnoreCase)))
            {
                NotificationService.ShowWarning("Duplicate", $"Main Item '{mainItemId}' is already in this Work Order.");
                return;
            }

            var explodedParts = await PartsService.ExplodeMainItemBomAsync(mainItemId, qty);
            if (!explodedParts.Any())
            {
                NotificationService.ShowWarning("No Parts BOM", $"Main Item '{mainItemId}' has no parts defined in Items_Parts_Details.");
                return;
            }

            Model.Items.Add(new PartsWorkOrderItemDto
            {
                FOI_RefID = foiRefId,
                ItemID_Main = mainItemId,
                MainItemName = mainItemName,
                Production_Qty = qty,
                Parts = explodedParts
            });
        }

        protected void OnMainItemQtyChanged(PartsWorkOrderItemDto item, ChangeEventArgs e)
        {
            if (int.TryParse(e.Value?.ToString(), out int newQty) && newQty > 0)
            {
                item.Production_Qty = newQty;
                foreach (var p in item.Parts)
                {
                    p.Production_Qty = newQty * (p.BomQtyPerUnit <= 0 ? 1 : p.BomQtyPerUnit);
                }
            }
        }

        protected void OnVariablePartPicked(PartsWorkOrderItemPartDto part, ChangeEventArgs e)
        {
            string pickedId = e.Value?.ToString() ?? string.Empty;
            part.ItemID_Part = pickedId;
            if (VariableGroupOptions.TryGetValue(part.PVG_RefID, out var opts))
            {
                var found = opts.FirstOrDefault(o => string.Equals(o.ItemID, pickedId, StringComparison.OrdinalIgnoreCase));
                if (found != null) part.PartName = found.ItemName;
            }
        }

        protected void RemoveMainItem(PartsWorkOrderItemDto item) => Model.Items.Remove(item);

        protected async Task SaveAsync()
        {
            if (IsSaving) return;

            if (string.IsNullOrWhiteSpace(Model.CustCode))
            {
                NotificationService.ShowWarning("Validation", "Customer is required.");
                return;
            }
            if (string.IsNullOrWhiteSpace(Model.OrderNo))
            {
                NotificationService.ShowWarning("Validation", "Order No is required.");
                return;
            }
            if (!Model.Items.Any() || !Model.Items.Any(i => i.Parts.Any()))
            {
                NotificationService.ShowWarning("Validation", "Add at least one Main Item with exploded Parts before saving.");
                return;
            }

            IsSaving = true;
            try
            {
                int savedId = await PartsService.SaveWorkOrderAsync(Model);
                NotificationService.ShowSuccess("Saved", $"Parts Work Order #{savedId} saved successfully.");
                GoBack();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Save Error", ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected void GoBack()
        {
            NavigationManager.NavigateTo(!string.IsNullOrWhiteSpace(ReturnUrl) ? ReturnUrl : "/parts/work-orders");
        }
    }
}
