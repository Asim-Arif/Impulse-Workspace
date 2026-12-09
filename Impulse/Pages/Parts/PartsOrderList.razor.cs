using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Constants;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Parts
{
    public partial class PartsOrderList : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private NavigationManager NavigationManager { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;

        protected List<string> Customers { get; set; } = new();
        protected List<PartsOrderListRow> Orders { get; set; } = new();

        protected string? SelectedCustomer { get; set; }
        protected string StatusFilter { get; set; } = "Open";
        protected DateTime? FromDate { get; set; } = DateTime.Today.AddMonths(-6);
        protected DateTime? ToDate { get; set; } = DateTime.Today;
        protected string SearchText { get; set; } = string.Empty;

        protected List<PartsOrderListRow> FilteredOrders => string.IsNullOrWhiteSpace(SearchText)
            ? Orders
            : Orders.Where(o =>
                o.OrderNo.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                o.CustCode.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                (!string.IsNullOrEmpty(o.InternalRefNo) && o.InternalRefNo.Contains(SearchText, StringComparison.OrdinalIgnoreCase))).ToList();

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            Customers = await PartsService.GetCustomersLookupAsync();
            await LoadDataAsync();
        }

        protected async Task LoadDataAsync()
        {
            IsLoading = true;
            try
            {
                Orders = await PartsService.GetPartsOrderListAsync(SelectedCustomer, StatusFilter, FromDate, ToDate);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected Task<IEnumerable<string>> SearchCustomers(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return Task.FromResult<IEnumerable<string>>(Customers);
            return Task.FromResult(Customers.Where(c => c.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected async Task OnCustomerChanged(string? cust)
        {
            SelectedCustomer = cust;
            await LoadDataAsync();
        }

        protected async Task OnStatusChanged(ChangeEventArgs e)
        {
            StatusFilter = e.Value?.ToString() ?? "Open";
            await LoadDataAsync();
        }

        protected void CreateWorkOrderForOrder(PartsOrderListRow ord)
        {
            string returnUrl = Uri.EscapeDataString(NavigationManager.Uri);
            NavigationManager.NavigateTo(
                $"/parts/work-orders/entry?custCode={Uri.EscapeDataString(ord.CustCode)}&orderNo={Uri.EscapeDataString(ord.OrderNo)}&returnUrl={returnUrl}");
        }

        protected void ViewOrderWorkOrders(PartsOrderListRow ord)
        {
            NavigationManager.NavigateTo($"/parts/work-orders?orderNo={Uri.EscapeDataString(ord.OrderNo)}");
        }

        protected async Task PrintProductionOrderPartsAsync(PartsOrderListRow ord)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.Production_Order_Report_Parts,
                Parameters = new Dictionary<string, object> { ["@OrderNo"] = ord.OrderNo },
                FormulaValues = new Dictionary<string, object> { ["ProductionOrder"] = true }
            });
        }

        protected async Task PrintCustomerPoItemPartsAsync(PartsOrderListRow ord)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.CustomerPO_ItemParts,
                SelectionFormula = $"{{FCustomerOrders.OrderNo}}='{ord.OrderNo}'"
            });
        }

        protected async Task PrintOrderSfStockAsync(PartsOrderListRow ord)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.Order_Parts_SemiFinishStock,
                SelectionFormula = $"{{FOrderItems.OrderNo}}='{ord.OrderNo}'"
            });
        }

        protected async Task PrintOrderFinishStockAsync(PartsOrderListRow ord)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.Order_Parts_FinishStock,
                SelectionFormula = $"{{FOrderItems.OrderNo}}='{ord.OrderNo}' AND {{VItems_StockReport.InHand}}>0"
            });
        }

        protected async Task PrintOrderWoAsync(PartsOrderListRow ord, string reportName)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = reportName,
                SelectionFormula = $"{{FCustomerOrders.OrderNo}}='{ord.OrderNo}'"
            });
        }

        protected async Task PrintPartsPlanningAsync(bool partWise)
        {
            var from = (FromDate ?? DateTime.Today.AddMonths(-6)).ToString("yyyy,MM,dd");
            var to = (ToDate ?? DateTime.Today).ToString("yyyy,MM,dd");
            string sel = $"{{Parts_Work_Order.DT_Promise}} IN Date({from}) TO Date({to})";
            if (!string.IsNullOrWhiteSpace(SelectedCustomer))
                sel += $" AND {{FCustomerOrders.CustCode}}='{SelectedCustomer}'";

            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = partWise
                    ? ReportNames.Parts.WorkOrderPartsProductionPlanningReport_Partwise
                    : ReportNames.Parts.WorkOrderPartsProductionPlanningReport_Datewise,
                SelectionFormula = sel
            });
        }
    }
}
