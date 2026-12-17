using Dapper;
using Microsoft.AspNetCore.Components;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using ExportModels = DataAccessLibrary.Models.ViewModels.Export;

namespace Impulse.Components.Production
{
    public class OrderValuationFilterSelection
    {
        public DateTime DateFrom { get; set; }
        public DateTime DateTo { get; set; }
        public string CustCode { get; set; } = string.Empty;
        public string OrderNo { get; set; } = string.Empty;
        public string ItemCode { get; set; } = string.Empty;
        public string Status { get; set; } = "ALL";
        public string LotNo { get; set; } = string.Empty;
    }

    public class OrderValuationOrderOption
    {
        public string OrderNo { get; set; } = string.Empty;
        public string InternalRefNo { get; set; } = string.Empty;
        public string CustCode { get; set; } = string.Empty;
    }

    public class OrderValuationItemOption
    {
        public string ItemID { get; set; } = string.Empty;
        public string CustItemCode { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
    }

    public partial class OrderValuationFilterModal : ComponentBase
    {
        [Parameter] public string Title { get; set; } = "Order Status Valuation";
        [Parameter] public bool IsOpen { get; set; } = false;
        [Parameter] public EventCallback<bool> IsOpenChanged { get; set; }
        [Parameter] public bool ShowLotFilter { get; set; } = false;
        [Parameter] public string StatusMode { get; set; } = "Shipped"; // "Shipped" | "Packed" | "Lotwise"
        [Parameter] public EventCallback<OrderValuationFilterSelection> OnSubmit { get; set; }

        private bool IsProcessing = false;
        private bool IsLoadingOrders = false;
        private bool IsLoadingItems = false;
        private bool HideCustomerName = false;
        private bool _initializedLookups = false;

        private static readonly ExportModels.CustomerLookupModel AllCustomersItem = new() { CustCode = "", Name = "<All Customers>" };
        private static readonly OrderValuationOrderOption AllOrdersItem = new() { OrderNo = "", InternalRefNo = "<All Orders>" };
        private static readonly OrderValuationItemOption AllItemsItem = new() { ItemID = "", ItemName = "<All Articles>" };

        private List<ExportModels.CustomerLookupModel> Customers = new();
        private ExportModels.CustomerLookupModel SelectedCustomer { get; set; } = AllCustomersItem;

        private List<OrderValuationOrderOption> Orders = new() { AllOrdersItem };
        private OrderValuationOrderOption SelectedOrder { get; set; } = AllOrdersItem;

        private List<OrderValuationItemOption> Items = new() { AllItemsItem };
        private OrderValuationItemOption SelectedItem { get; set; } = AllItemsItem;

        private DateTime DateFrom { get; set; } = DateTime.Today.AddMonths(-3);
        private DateTime DateTo { get; set; } = DateTime.Today;
        private string SelectedStatus { get; set; } = "ALL";
        private string LotNo { get; set; } = string.Empty;

        private List<(string Value, string Label)> StatusOptions => StatusMode switch
        {
            "Packed" => new()
            {
                ("ALL", "<All Statuses>"),
                ("PACKED", "Packed"),
                ("PARTIAL", "Partial"),
                ("UNPACKED", "Un-Packed")
            },
            "Lotwise" => new()
            {
                ("ALL", "<All Statuses>"),
                ("PACKED", "Packed"),
                ("PARTIAL", "Partial"),
                ("WIP", "WIP")
            },
            _ => new()
            {
                ("ALL", "<All Statuses>"),
                ("SHIPPED", "Shipped"),
                ("PARTIAL", "Partial"),
                ("UNSHIPPED", "Un-Shipped")
            }
        };

        protected override async Task OnParametersSetAsync()
        {
            if (IsOpen && !_initializedLookups)
            {
                _initializedLookups = true;
                await LoadHideCustomerFlagAsync();
                await LoadCustomersAsync();
                await LoadOrdersAndItemsAsync();
            }

            if (!StatusOptions.Any(o => o.Value == SelectedStatus))
            {
                SelectedStatus = "ALL";
            }
        }

        private async Task LoadHideCustomerFlagAsync()
        {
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
        }

        private async Task LoadCustomersAsync()
        {
            try
            {
                var list = await CustomerOrderService.GetCustomersAsync();
                Customers = new List<ExportModels.CustomerLookupModel> { AllCustomersItem };
                if (list != null)
                {
                    Customers.AddRange(list.OrderBy(c => c.CustCode));
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading customers: {ex.Message}");
            }
        }

        private async Task LoadOrdersAndItemsAsync()
        {
            await LoadOrdersAsync();
            await LoadItemsAsync();
        }

        private async Task LoadOrdersAsync()
        {
            IsLoadingOrders = true;
            StateHasChanged();
            try
            {
                var connStr = Configuration.GetConnectionString("DefaultConnection");
                using var db = new SqlConnection(connStr);

                string custCode = SelectedCustomer?.CustCode ?? string.Empty;
                const string sql = @"
                    SELECT
                        OrderNo,
                        ISNULL(InternalRefNo, '') AS InternalRefNo,
                        ISNULL(CustCode, '') AS CustCode
                    FROM dbo.FCustomerOrders
                    WHERE CAST(DT AS DATE) BETWEEN @DTFrom AND @DTTo
                      AND (@CustCode = '' OR CustCode = @CustCode)
                    ORDER BY DT DESC, OrderNo DESC;";

                var list = (await db.QueryAsync<OrderValuationOrderOption>(sql, new
                {
                    DTFrom = DateFrom.Date,
                    DTTo = DateTo.Date,
                    CustCode = custCode
                })).ToList();

                Orders = new List<OrderValuationOrderOption> { AllOrdersItem };
                Orders.AddRange(list);

                if (!string.IsNullOrEmpty(SelectedOrder?.OrderNo) &&
                    !Orders.Any(o => o.OrderNo.Equals(SelectedOrder.OrderNo, StringComparison.OrdinalIgnoreCase)))
                {
                    SelectedOrder = AllOrdersItem;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading orders: {ex.Message}");
                Orders = new List<OrderValuationOrderOption> { AllOrdersItem };
                SelectedOrder = AllOrdersItem;
            }
            finally
            {
                IsLoadingOrders = false;
                StateHasChanged();
            }
        }

        private async Task LoadItemsAsync()
        {
            IsLoadingItems = true;
            StateHasChanged();
            try
            {
                var connStr = Configuration.GetConnectionString("DefaultConnection");
                using var db = new SqlConnection(connStr);

                string custCode = SelectedCustomer?.CustCode ?? string.Empty;
                string orderNo = SelectedOrder?.OrderNo ?? string.Empty;

                const string sql = @"
                    SELECT DISTINCT
                        oi.CompItemCode AS ItemID,
                        ISNULL(oi.ItemCode, '') AS CustItemCode,
                        ISNULL(i.ItemName, '') AS ItemName
                    FROM dbo.FOrderItems oi
                    INNER JOIN dbo.FCustomerOrders o ON o.OrderNo = oi.OrderNo
                    INNER JOIN dbo.Items i ON i.ItemID = oi.CompItemCode
                    WHERE (
                            (@OrderNo <> '' AND oi.OrderNo = @OrderNo)
                            OR (@OrderNo = '' AND CAST(o.DT AS DATE) BETWEEN @DTFrom AND @DTTo AND (@CustCode = '' OR o.CustCode = @CustCode))
                          )
                    ORDER BY oi.CompItemCode;";

                var list = (await db.QueryAsync<OrderValuationItemOption>(sql, new
                {
                    DTFrom = DateFrom.Date,
                    DTTo = DateTo.Date,
                    CustCode = custCode,
                    OrderNo = orderNo
                })).ToList();

                Items = new List<OrderValuationItemOption> { AllItemsItem };
                Items.AddRange(list);

                if (!string.IsNullOrEmpty(SelectedItem?.ItemID) &&
                    !Items.Any(i => i.ItemID.Equals(SelectedItem.ItemID, StringComparison.OrdinalIgnoreCase)))
                {
                    SelectedItem = AllItemsItem;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading items: {ex.Message}");
                Items = new List<OrderValuationItemOption> { AllItemsItem };
                SelectedItem = AllItemsItem;
            }
            finally
            {
                IsLoadingItems = false;
                StateHasChanged();
            }
        }

        private Task<IEnumerable<ExportModels.CustomerLookupModel>> SearchCustomers(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<ExportModels.CustomerLookupModel>>(Customers);

            var filtered = Customers.Where(c =>
                (c.CustCode != null && c.CustCode.Contains(searchText, StringComparison.OrdinalIgnoreCase)) ||
                (!HideCustomerName && c.Name != null && c.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))
            ).ToList();

            return Task.FromResult<IEnumerable<ExportModels.CustomerLookupModel>>(filtered);
        }

        private Task<IEnumerable<OrderValuationOrderOption>> SearchOrders(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<OrderValuationOrderOption>>(Orders);

            var filtered = Orders.Where(o =>
                string.IsNullOrEmpty(o.OrderNo) ||
                (!string.IsNullOrWhiteSpace(o.InternalRefNo) && o.InternalRefNo.Contains(searchText, StringComparison.OrdinalIgnoreCase)) ||
                (!HideCustomerName && o.OrderNo.Contains(searchText, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrWhiteSpace(o.CustCode) && o.CustCode.Contains(searchText, StringComparison.OrdinalIgnoreCase))
            ).ToList();

            return Task.FromResult<IEnumerable<OrderValuationOrderOption>>(filtered);
        }

        private Task<IEnumerable<OrderValuationItemOption>> SearchItems(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<OrderValuationItemOption>>(Items);

            var filtered = Items.Where(i =>
                string.IsNullOrEmpty(i.ItemID) ||
                i.ItemID.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                (!string.IsNullOrWhiteSpace(i.CustItemCode) && i.CustItemCode.Contains(searchText, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrWhiteSpace(i.ItemName) && i.ItemName.Contains(searchText, StringComparison.OrdinalIgnoreCase))
            ).ToList();

            return Task.FromResult<IEnumerable<OrderValuationItemOption>>(filtered);
        }

        private async Task OnCustomerChanged(ExportModels.CustomerLookupModel? cust)
        {
            SelectedCustomer = cust ?? AllCustomersItem;
            SelectedOrder = AllOrdersItem;
            SelectedItem = AllItemsItem;
            await LoadOrdersAndItemsAsync();
        }

        private async Task OnOrderChanged(OrderValuationOrderOption? order)
        {
            SelectedOrder = order ?? AllOrdersItem;
            SelectedItem = AllItemsItem;
            await LoadItemsAsync();
        }

        private void OnItemChanged(OrderValuationItemOption? item)
        {
            SelectedItem = item ?? AllItemsItem;
        }

        private async Task OnDateFromChanged(ChangeEventArgs e)
        {
            if (DateTime.TryParse(e?.Value?.ToString(), out var parsed))
            {
                DateFrom = parsed.Date;
                await LoadOrdersAndItemsAsync();
            }
        }

        private async Task OnDateToChanged(ChangeEventArgs e)
        {
            if (DateTime.TryParse(e?.Value?.ToString(), out var parsed))
            {
                DateTo = parsed.Date;
                await LoadOrdersAndItemsAsync();
            }
        }

        private string FormatCustomer(ExportModels.CustomerLookupModel? c)
        {
            if (c == null || string.IsNullOrWhiteSpace(c.CustCode)) return "<All Customers>";
            if (HideCustomerName) return c.CustCode;
            return string.IsNullOrWhiteSpace(c.Name) || c.Name.Equals(c.CustCode, StringComparison.OrdinalIgnoreCase)
                ? c.CustCode
                : $"[{c.CustCode}] {c.Name}";
        }

        private string FormatOrder(OrderValuationOrderOption? o)
        {
            if (o == null || string.IsNullOrEmpty(o.OrderNo)) return "<All Orders>";
            if (HideCustomerName)
            {
                return !string.IsNullOrWhiteSpace(o.InternalRefNo)
                    ? o.InternalRefNo
                    : (!string.IsNullOrWhiteSpace(o.CustCode) ? $"[{o.CustCode}]" : o.OrderNo);
            }

            return !string.IsNullOrWhiteSpace(o.InternalRefNo) && !o.InternalRefNo.Equals(o.OrderNo, StringComparison.OrdinalIgnoreCase)
                ? $"{o.OrderNo} ({o.InternalRefNo})"
                : o.OrderNo;
        }

        private static string FormatItem(OrderValuationItemOption? i)
        {
            if (i == null || string.IsNullOrEmpty(i.ItemID)) return "<All Articles>";
            return string.IsNullOrWhiteSpace(i.ItemName)
                ? i.ItemID
                : $"[{i.ItemID}] {i.ItemName}";
        }

        private async Task SubmitAsync()
        {
            IsProcessing = true;
            try
            {
                await OnSubmit.InvokeAsync(new OrderValuationFilterSelection
                {
                    DateFrom = DateFrom,
                    DateTo = DateTo,
                    CustCode = SelectedCustomer?.CustCode ?? string.Empty,
                    OrderNo = SelectedOrder?.OrderNo ?? string.Empty,
                    ItemCode = SelectedItem?.ItemID ?? string.Empty,
                    Status = SelectedStatus ?? "ALL",
                    LotNo = ShowLotFilter ? (LotNo?.Trim() ?? string.Empty) : string.Empty
                });
            }
            finally
            {
                IsProcessing = false;
            }
        }

        private async Task CloseModal()
        {
            IsOpen = false;
            await IsOpenChanged.InvokeAsync(false);
        }
    }
}
