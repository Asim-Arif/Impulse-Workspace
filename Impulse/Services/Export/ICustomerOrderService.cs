using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels;
using DataAccessLibrary.Models.ViewModels.Export;

namespace Impulse.Services.Export
{
    public interface ICustomerOrderService
    {
        Task<List<GenericDropDownModel>> GetCompaniesAsync();
        Task<List<CustomerLookupModel>> GetCustomersAsync();
        Task<List<GenericDropDownModel>> GetTradeTermsAsync();
        Task<List<GenericDropDownModel>> GetPaymentTermsAsync();
        Task<List<GenericDropDownModel>> GetShippingMethodsAsync();
        Task<List<GenericDropDownModel>> GetQualitiesAsync();
        Task<List<GenericDropDownModel>> GetFinishingQualitiesAsync();
        Task<List<string>> GetCountriesForCustomerAsync(string custCode);
        Task<string> GetCurrencyForCustomerAsync(string custCode, string country);
        Task<ForeignCustomerViewModel?> GetCustomerDefaultsAsync(string custCode, string country);

        Task<List<CustomerOrderItemViewModel>> GetCustomerCatalogItemsAsync(string custCode, string country);
        Task<decimal> GetItemCustomRateAsync(string custCode, string country, string compItemId, string finishingField);
        Task<decimal> GetItemWeightAsync(string itemId);

        Task<List<string>> GetQuotationNumbersAsync(string custCode, string country);
        Task<List<CustomerOrderItemViewModel>> GetQuotationItemsAsync(string quotationNo);

        Task<CustomerOrderViewModel?> GetOrderAsync(string orderNo);
        Task<bool> SaveOrderAsync(CustomerOrderViewModel order, List<int> deletedItemIds);
        Task<string> GetNextInternalRefNoAsync(int companyId, DateTime? orderDate = null);
        Task<bool> IsAutoProformaEnabledAsync();
        Task<bool> IsManualInternalRefEnabledAsync();
        Task<bool> IsOrderNoExistsAsync(string orderNo);
        Task<bool> IsOrderUsedInProformaAsync(string orderNo);
        Task<bool> DeleteCustomerOrderAsync(string orderNo);

        Task<List<CustomerOrderListItemModel>> GetOrderListAsync(DateTime dtFrom, DateTime dtTo, string custCode, string country, int companyRefID, string orderType, int statusFilter, bool filterByDeliveryDT, int viewType);
        Task<List<string>> GetAllCountriesAsync();
        Task<bool> UpdateOrderFinalStatusAsync(string orderNo, string custCode, string country, int cancelledStatus, string remarks, string userName, string machineName);
        Task<bool> DeleteOrderFinalStatusAsync(string orderNo);
        Task<List<UnshippedOrderOptionModel>> GetUnshippedOrdersForCustomerAsync(string custCode, string country);

        Task<bool> ClearExcelImportTableAsync();
        Task<bool> InsertExcelImportRowAsync(string itemId, string itemName, decimal qty, string unit, decimal rate, decimal weight, string steelType, string udms);
        Task<bool> ProcessExcelImportAsync(string custCode, string country);
        Task<List<CustomerOrderItemViewModel>> GetExcelImportErrorsAsync(bool compCatalogMissing);
        Task<List<CustomerOrderItemViewModel>> GetExcelImportOkAsync(string custCode, string country);
    }
}
