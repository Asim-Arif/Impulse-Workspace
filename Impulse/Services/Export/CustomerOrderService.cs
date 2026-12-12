using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Export;
using DataAccessLibrary.Models.ViewModels;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Services.Setup;

namespace Impulse.Services.Export
{
    public class CustomerOrderService : ICustomerOrderService
    {
        private readonly ICustomerOrderDataAccess _dac;
        private readonly IAuditLogService _auditLog;

        public CustomerOrderService(ICustomerOrderDataAccess dac, IAuditLogService auditLog)
        {
            _dac = dac;
            _auditLog = auditLog;
        }

        public async Task<List<GenericDropDownModel>> GetCompaniesAsync() => await _dac.GetCompaniesAsync();
        public async Task<List<CustomerLookupModel>> GetCustomersAsync() => await _dac.GetCustomersAsync();
        public async Task<List<GenericDropDownModel>> GetTradeTermsAsync() => await _dac.GetTradeTermsAsync();
        public async Task<List<GenericDropDownModel>> GetPaymentTermsAsync() => await _dac.GetPaymentTermsAsync();
        public async Task<List<GenericDropDownModel>> GetShippingMethodsAsync() => await _dac.GetShippingMethodsAsync();
        public async Task<List<GenericDropDownModel>> GetQualitiesAsync() => await _dac.GetQualitiesAsync();
        public async Task<List<GenericDropDownModel>> GetFinishingQualitiesAsync() => await _dac.GetFinishingQualitiesAsync();
        public async Task<List<string>> GetCountriesForCustomerAsync(string custCode) => await _dac.GetCountriesForCustomerAsync(custCode);
        public async Task<string> GetCurrencyForCustomerAsync(string custCode, string country) => await _dac.GetCurrencyForCustomerAsync(custCode, country);
        public async Task<ForeignCustomerViewModel?> GetCustomerDefaultsAsync(string custCode, string country) => await _dac.GetCustomerDefaultsAsync(custCode, country);

        public async Task<List<CustomerOrderItemViewModel>> GetCustomerCatalogItemsAsync(string custCode, string country) => await _dac.GetCustomerCatalogItemsAsync(custCode, country);
        public async Task<decimal> GetItemCustomRateAsync(string custCode, string country, string compItemId, string finishingField) => await _dac.GetItemCustomRateAsync(custCode, country, compItemId, finishingField);
        public async Task<decimal> GetItemWeightAsync(string itemId) => await _dac.GetItemWeightAsync(itemId);

        public async Task<List<string>> GetQuotationNumbersAsync(string custCode, string country) => await _dac.GetQuotationNumbersAsync(custCode, country);
        public async Task<List<CustomerOrderItemViewModel>> GetQuotationItemsAsync(string quotationNo) => await _dac.GetQuotationItemsAsync(quotationNo);

        public async Task<CustomerOrderViewModel?> GetOrderAsync(string orderNo) => await _dac.GetOrderAsync(orderNo);
        public async Task<bool> SaveOrderAsync(CustomerOrderViewModel order, List<int> deletedItemIds)
        {
            CustomerOrderViewModel? before = null;
            bool isExisting = !string.IsNullOrWhiteSpace(order.OrderNo) && await _dac.IsOrderNoExistsAsync(order.OrderNo);
            if (isExisting)
            {
                before = await _dac.GetOrderAsync(order.OrderNo);
            }

            bool ok = await _dac.SaveOrderAsync(order, deletedItemIds);
            if (ok)
            {
                int itemCount = order.OrderItems?.Count ?? 0;
                int delCount = deletedItemIds?.Count ?? 0;
                if (isExisting)
                {
                    string summary = $"Updated Order '{order.OrderNo}' for {order.CustCode} ({itemCount} item(s)" + (delCount > 0 ? $", {delCount} removed)" : ")");
                    await _auditLog.LogUpdateAsync("Export", "FCustomerOrders", order.OrderNo, before, order, summary);
                }
                else
                {
                    await _auditLog.LogCreateAsync("Export", "FCustomerOrders", order.OrderNo, order, $"Created Order '{order.OrderNo}' for {order.CustCode} ({itemCount} item(s))");
                }
            }
            return ok;
        }
        public async Task<string> GetNextInternalRefNoAsync(int companyId, DateTime? orderDate = null) => await _dac.GetNextInternalRefNoAsync(companyId, orderDate);
        public async Task<bool> IsAutoProformaEnabledAsync() => await _dac.IsAutoProformaEnabledAsync();
        public async Task<bool> IsManualInternalRefEnabledAsync() => await _dac.IsManualInternalRefEnabledAsync();
        public async Task<bool> IsOrderNoExistsAsync(string orderNo) => await _dac.IsOrderNoExistsAsync(orderNo);
        public async Task<bool> IsOrderUsedInProformaAsync(string orderNo) => await _dac.IsOrderUsedInProformaAsync(orderNo);
        public async Task<bool> DeleteCustomerOrderAsync(string orderNo)
        {
            var before = await _dac.GetOrderAsync(orderNo);
            bool ok = await _dac.DeleteCustomerOrderAsync(orderNo);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Export", "FCustomerOrders", orderNo, before, $"Deleted Customer Order '{orderNo}'");
            }
            return ok;
        }

        public async Task<List<CustomerOrderListItemModel>> GetOrderListAsync(DateTime dtFrom, DateTime dtTo, string custCode, string country, int companyRefID, string orderType, int statusFilter, bool filterByDeliveryDT, int viewType) =>
            await _dac.GetOrderListAsync(dtFrom, dtTo, custCode, country, companyRefID, orderType, statusFilter, filterByDeliveryDT, viewType);
        public async Task<List<string>> GetAllCountriesAsync() => await _dac.GetAllCountriesAsync();
        public async Task<bool> UpdateOrderFinalStatusAsync(string orderNo, string custCode, string country, int cancelledStatus, string remarks, string userName, string machineName)
        {
            bool ok = await _dac.UpdateOrderFinalStatusAsync(orderNo, custCode, country, cancelledStatus, remarks, userName, machineName);
            if (ok)
            {
                string action = cancelledStatus == 1 ? "Cancel" : "Update";
                await _auditLog.LogActionAsync("Export", "FCustomerOrders", orderNo, action,
                    $"Updated final status for Order '{orderNo}' (Cancelled={cancelledStatus}, Remarks={remarks})",
                    null,
                    new Dictionary<string, object?> { ["OrderNo"] = orderNo, ["CustCode"] = custCode, ["Country"] = country, ["Cancelled"] = cancelledStatus, ["Remarks"] = remarks });
            }
            return ok;
        }
        public async Task<bool> DeleteOrderFinalStatusAsync(string orderNo) => await _dac.DeleteOrderFinalStatusAsync(orderNo);
        public async Task<List<UnshippedOrderOptionModel>> GetUnshippedOrdersForCustomerAsync(string custCode, string country) =>
            await _dac.GetUnshippedOrdersForCustomerAsync(custCode, country);

        public async Task<bool> ClearExcelImportTableAsync() => await _dac.ClearExcelImportTableAsync();
        public async Task<bool> InsertExcelImportRowAsync(string itemId, string itemName, decimal qty, string unit, decimal rate, decimal weight, string steelType, string udms) =>
            await _dac.InsertExcelImportRowAsync(itemId, itemName, qty, unit, rate, weight, steelType, udms);
        public async Task<bool> ProcessExcelImportAsync(string custCode, string country) => await _dac.ProcessExcelImportAsync(custCode, country);
        public async Task<List<CustomerOrderItemViewModel>> GetExcelImportErrorsAsync(bool compCatalogMissing) => await _dac.GetExcelImportErrorsAsync(compCatalogMissing);
        public async Task<List<CustomerOrderItemViewModel>> GetExcelImportOkAsync(string custCode, string country) => await _dac.GetExcelImportOkAsync(custCode, country);
    }
}
