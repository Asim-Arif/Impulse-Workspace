using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Services;
using Impulse.Services.Export;
using Microsoft.AspNetCore.Components;

namespace Impulse.Components.Export
{
    public partial class CustomerOrdersSelectionModal : ComponentBase
    {
        [Inject] private ICustomerOrderService CustomerOrderService { get; set; } = null!;
        [Inject] private INotificationService NotificationService { get; set; } = null!;
        [Inject] private IDBHelperService DbHelper { get; set; } = null!;

        [Parameter] public bool ShowOrderNo { get; set; } = true;

        private sealed class SelectableCustomerOrder
        {
            public string CustCode { get; set; } = string.Empty;
            public string Country { get; set; } = string.Empty;
            public string OrderNo { get; set; } = string.Empty;
            public string InternalRefNo { get; set; } = string.Empty;
        }

        private bool IsVisible { get; set; }
        private bool IsLoadingOrders { get; set; }
        private bool HideCustomerName { get; set; }
        private string OrderSearchText { get; set; } = string.Empty;

        private List<CustomerLookupModel> Customers { get; set; } = new();
        private CustomerLookupModel? CustomerPickerValue { get; set; }
        private List<CustomerLookupModel> SelectedCustomers { get; set; } = new();

        private List<SelectableCustomerOrder> Orders { get; set; } = new();
        private HashSet<string> SelectedOrderNos { get; set; } = new(StringComparer.OrdinalIgnoreCase);

        private TaskCompletionSource<string?>? _tcs;

        private IEnumerable<SelectableCustomerOrder> FilteredOrders =>
            string.IsNullOrWhiteSpace(OrderSearchText)
                ? Orders
                : Orders.Where(o =>
                    o.CustCode.Contains(OrderSearchText, StringComparison.OrdinalIgnoreCase) ||
                    (ShowOrderNo && o.OrderNo.Contains(OrderSearchText, StringComparison.OrdinalIgnoreCase)) ||
                    o.InternalRefNo.Contains(OrderSearchText, StringComparison.OrdinalIgnoreCase));

        private bool IsCustomerSelected(string? custCode) =>
            !string.IsNullOrWhiteSpace(custCode) &&
            SelectedCustomers.Any(c => c.CustCode.Equals(custCode, StringComparison.OrdinalIgnoreCase));

        public async Task<string?> ShowAsync(CustomerLookupModel? preselectedCustomer = null, string? preselectedCountry = null)
        {
            IsVisible = true;
            OrderSearchText = string.Empty;
            CustomerPickerValue = null;
            SelectedCustomers.Clear();
            SelectedOrderNos.Clear();
            Orders.Clear();
            _tcs = new TaskCompletionSource<string?>();

            try
            {
                string? hideVal = await DbHelper.getGeneralDataValueAsync("HideCustomerName");
                HideCustomerName = string.Equals(hideVal?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(hideVal?.Trim(), "1", StringComparison.Ordinal);
            }
            catch
            {
                HideCustomerName = false;
            }

            if (!Customers.Any())
            {
                Customers = await CustomerOrderService.GetCustomersAsync();
            }

            if (preselectedCustomer != null && !string.IsNullOrWhiteSpace(preselectedCustomer.CustCode) && preselectedCustomer.CustCode != "0")
            {
                var match = Customers.FirstOrDefault(c => c.CustCode.Equals(preselectedCustomer.CustCode, StringComparison.OrdinalIgnoreCase))
                    ?? preselectedCustomer;
                await AddCustomerAndLoadOrdersAsync(match, preselectedCountry);
            }

            StateHasChanged();
            return await _tcs.Task;
        }

        private Task<IEnumerable<CustomerLookupModel>> SearchCustomers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<CustomerLookupModel>>(Customers);

            return Task.FromResult<IEnumerable<CustomerLookupModel>>(
                Customers.Where(c =>
                    c.CustCode.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                    (!HideCustomerName && c.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))).ToList());
        }

        private async Task OnCustomerPickedAsync(CustomerLookupModel? customer)
        {
            CustomerPickerValue = null;
            if (customer == null || string.IsNullOrWhiteSpace(customer.CustCode) || customer.CustCode == "0")
                return;

            await AddCustomerAndLoadOrdersAsync(customer, preferredCountry: null);
        }

        private async Task AddCustomerAndLoadOrdersAsync(CustomerLookupModel customer, string? preferredCountry)
        {
            if (IsCustomerSelected(customer.CustCode))
                return;

            SelectedCustomers.Add(customer);
            IsLoadingOrders = true;
            StateHasChanged();

            try
            {
                var countries = await CustomerOrderService.GetCountriesForCustomerAsync(customer.CustCode);
                IEnumerable<string> targetCountries = countries;

                if (!string.IsNullOrWhiteSpace(preferredCountry) &&
                    preferredCountry != "<All Countries>" &&
                    countries.Contains(preferredCountry, StringComparer.OrdinalIgnoreCase))
                {
                    targetCountries = countries.Where(c => c.Equals(preferredCountry, StringComparison.OrdinalIgnoreCase));
                }

                var existingOrderNos = Orders.Select(o => o.OrderNo).ToHashSet(StringComparer.OrdinalIgnoreCase);

                foreach (var country in targetCountries)
                {
                    var custOrders = await CustomerOrderService.GetUnshippedOrdersForCustomerAsync(customer.CustCode, country);
                    foreach (var ord in custOrders)
                    {
                        if (!string.IsNullOrWhiteSpace(ord.OrderNo) && existingOrderNos.Add(ord.OrderNo))
                        {
                            Orders.Add(new SelectableCustomerOrder
                            {
                                CustCode = customer.CustCode,
                                Country = country,
                                OrderNo = ord.OrderNo,
                                InternalRefNo = ord.InternalRefNo ?? string.Empty
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", $"Failed to load unshipped orders for {customer.CustCode}: {ex.Message}");
            }
            finally
            {
                IsLoadingOrders = false;
                StateHasChanged();
            }
        }

        private void RemoveCustomer(string custCode)
        {
            SelectedCustomers.RemoveAll(c => c.CustCode.Equals(custCode, StringComparison.OrdinalIgnoreCase));
            var removedOrderNos = Orders
                .Where(o => o.CustCode.Equals(custCode, StringComparison.OrdinalIgnoreCase))
                .Select(o => o.OrderNo)
                .ToList();

            Orders.RemoveAll(o => o.CustCode.Equals(custCode, StringComparison.OrdinalIgnoreCase));
            foreach (var ordNo in removedOrderNos)
            {
                SelectedOrderNos.Remove(ordNo);
            }
        }

        private void ClearCustomers()
        {
            SelectedCustomers.Clear();
            Orders.Clear();
            SelectedOrderNos.Clear();
            CustomerPickerValue = null;
        }

        private void ToggleOrder(string orderNo, bool isChecked)
        {
            if (isChecked)
                SelectedOrderNos.Add(orderNo);
            else
                SelectedOrderNos.Remove(orderNo);
        }

        private void ToggleSelectAllFiltered(ChangeEventArgs e)
        {
            bool isChecked = e.Value is bool b && b;
            foreach (var ord in FilteredOrders)
            {
                if (isChecked)
                    SelectedOrderNos.Add(ord.OrderNo);
                else
                    SelectedOrderNos.Remove(ord.OrderNo);
            }
        }

        private void SelectAll()
        {
            foreach (var ord in FilteredOrders)
            {
                SelectedOrderNos.Add(ord.OrderNo);
            }
        }

        private void ClearAll()
        {
            SelectedOrderNos.Clear();
        }

        private void Confirm()
        {
            if (!SelectedCustomers.Any())
            {
                NotificationService.ShowWarning("Customer Required", "Please select at least one customer.");
                return;
            }

            if (!SelectedOrderNos.Any())
            {
                NotificationService.ShowWarning("Orders Required", "Please select at least one order.");
                return;
            }

            string ordersCsv = string.Join(",", SelectedOrderNos.Select(o => $"'{o.Replace("'", "''")}'"));
            IsVisible = false;
            _tcs?.TrySetResult(ordersCsv);
        }

        private void Cancel()
        {
            IsVisible = false;
            _tcs?.TrySetResult(null);
        }
    }
}
