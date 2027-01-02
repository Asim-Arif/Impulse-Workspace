using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Services.Setup;

namespace Impulse.Services
{
    public class CustomInvoiceAuthService : ICustomInvoiceAuthService
    {
        private readonly ICustomInvoiceAuthDataAccess _dataAccess;
        private readonly IDBHelperService _dbHelper;
        private readonly IAuditService _auditService;
        private readonly IAuditLogService _auditLog;

        public CustomInvoiceAuthService(
            ICustomInvoiceAuthDataAccess dataAccess,
            IDBHelperService dbHelper,
            IAuditService auditService,
            IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _dbHelper = dbHelper;
            _auditService = auditService;
            _auditLog = auditLog;
        }

        public Task<IEnumerable<CustomerLookupModel>> GetCustomersAsync() => _dataAccess.GetCustomersAsync();

        public Task<IEnumerable<string>> GetCountriesAsync(string? customerCode) => _dataAccess.GetCountriesAsync(customerCode);

        public Task<IEnumerable<ChartOfAccountsModel>> GetSalesAccountsAsync() => _dataAccess.GetSalesAccountsAsync();

        public Task<IEnumerable<CustomInvoiceAuthItemModel>> GetPendingInvoicesAsync(string? customerCode, string? country, DateTime fromDate, DateTime toDate)
            => _dataAccess.GetPendingInvoicesAsync(customerCode, country, fromDate, toDate);

        // Legacy: strExchDiffAccNo = getGeneralDataValue("PRC_ExchDiff_AccNo")
        public async Task<string> GetExchDiffAccNoAsync() => await _dbHelper.getGeneralDataValueAsync("PRC_ExchDiff_AccNo");

        public async Task<int> AuthorizeInvoicesAsync(DateTime voucherDate, string salesAccNo, string exchDiffAccNo, List<CustomInvoiceAuthItemModel> items)
        {
            var request = new CustomInvoiceAuthSaveModel
            {
                VoucherDate = voucherDate,
                SalesAccNo = salesAccNo,
                ExchDiffAccNo = exchDiffAccNo,
                UserName = _auditService.GetCurrentUserName(),
                MachineName = _auditService.GetClientIpAddress(),
                Items = items
            };
            int count = await _dataAccess.AuthorizeInvoicesAsync(request);
            if (count > 0)
            {
                var invoiceNos = items.Select(i => i.CustomInvoice).ToList();
                await _auditLog.LogCreateAsync(
                    "Accounts",
                    "CustomInvoiceAuthorization",
                    string.Join(",", invoiceNos),
                    new { VoucherDate = voucherDate, SalesAccNo = salesAccNo, Count = count, Invoices = invoiceNos },
                    $"Authorized {count} custom invoice(s) on {voucherDate:dd-MMM-yyyy}");
            }
            return count;
        }
    }
}
