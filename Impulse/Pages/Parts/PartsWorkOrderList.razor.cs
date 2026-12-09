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
    public partial class PartsWorkOrderList : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private NavigationManager NavigationManager { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;

        [SupplyParameterFromQuery(Name = "orderNo")]
        public string? QueryOrderNo { get; set; }

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsLoadingDetails { get; set; }

        protected List<string> Customers { get; set; } = new();
        protected List<PartsWorkOrderListRow> WorkOrders { get; set; } = new();
        protected PartsWorkOrderListRow? SelectedWorkOrder { get; set; }
        protected List<PartsWorkOrderItemPartDto> SelectedPartsStatus { get; set; } = new();

        protected string? SelectedCustomer { get; set; }
        protected string? OrderNoFilter { get; set; }
        protected string StatusFilter { get; set; } = "Open";
        protected DateTime? FromDate { get; set; } = DateTime.Today.AddMonths(-6);
        protected DateTime? ToDate { get; set; } = DateTime.Today;

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            if (!string.IsNullOrWhiteSpace(QueryOrderNo))
            {
                OrderNoFilter = QueryOrderNo;
                FromDate = null;
                ToDate = null;
            }
            Customers = await PartsService.GetCustomersLookupAsync();
            await LoadDataAsync();
        }

        protected async Task LoadDataAsync()
        {
            IsLoading = true;
            try
            {
                WorkOrders = await PartsService.GetWorkOrdersAsync(SelectedCustomer, OrderNoFilter, FromDate, ToDate, StatusFilter);
                SelectedWorkOrder = null;
                SelectedPartsStatus.Clear();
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

        protected async Task SelectWorkOrderAsync(PartsWorkOrderListRow wo)
        {
            SelectedWorkOrder = wo;
            IsLoadingDetails = true;
            try
            {
                SelectedPartsStatus = await PartsService.GetWorkOrderPartsStatusAsync(wo.EntryID);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", ex.Message);
            }
            finally
            {
                IsLoadingDetails = false;
            }
        }

        protected void OpenNewWorkOrder()
        {
            string returnUrl = Uri.EscapeDataString(NavigationManager.Uri);
            NavigationManager.NavigateTo($"/parts/work-orders/entry?returnUrl={returnUrl}");
        }

        protected void EditWorkOrder(PartsWorkOrderListRow wo)
        {
            string returnUrl = Uri.EscapeDataString(NavigationManager.Uri);
            NavigationManager.NavigateTo($"/parts/work-orders/entry?id={wo.EntryID}&returnUrl={returnUrl}");
        }

        protected void OpenSfAdjustment(PartsWorkOrderListRow wo)
        {
            NavigationManager.NavigateTo($"/parts/sf-adjustment?orderNo={Uri.EscapeDataString(wo.OrderNo)}");
        }

        protected void OpenFinishAdjustment(PartsWorkOrderListRow wo)
        {
            NavigationManager.NavigateTo($"/parts/finish-adjustment?orderNo={Uri.EscapeDataString(wo.OrderNo)}");
        }

        protected async Task DeleteWorkOrderAsync(PartsWorkOrderListRow wo)
        {
            bool confirmed = await NotificationService.ShowQuestionNotification("Confirm Delete", $"Delete Parts Work Order #{wo.EntryID} ({wo.OrderNo})?");
            if (!confirmed) return;

            var (ok, msg) = await PartsService.DeleteWorkOrderAsync(wo.EntryID);
            if (ok)
            {
                NotificationService.ShowSuccess("Deleted", msg);
                await LoadDataAsync();
            }
            else
            {
                NotificationService.ShowWarning("Cannot Delete", msg);
            }
        }

        // ── Crystal Reports (via IReportNavigationService) ───────────────────

        protected async Task PrintPtcPartsAsync(PartsWorkOrderListRow wo)
        {
            // Mirror legacy frmParts_WorkOrder_List.frm:2029-2030 — passes PWOI_RefID (Work Order Item line ID)
            int pwoiId = await PartsService.GetFirstWorkOrderItemIdAsync(wo.EntryID);
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.PTC_Parts,
                Parameters = new Dictionary<string, object> { ["@WorkOrder_EntryID"] = pwoiId > 0 ? pwoiId : wo.EntryID }
            });
        }

        protected async Task PrintCustomerPoItemPartsWoAsync(PartsWorkOrderListRow wo)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.CustomerPO_ItemParts_WO,
                SelectionFormula = $"{{FOrderItems.OrderNo}}='{wo.OrderNo}'"
            });
        }

        protected async Task PrintWoCustomerPoItemPartsAsync(PartsWorkOrderListRow wo)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.WorkOrderCustomerPO_ItemParts,
                SelectionFormula = $"{{FCustomerOrders.OrderNo}}='{wo.OrderNo}'"
            });
        }

        protected async Task PrintWoMainItemWiseAsync(PartsWorkOrderListRow wo)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.CustomerPO_ItemParts_WO_MainItemWise,
                SelectionFormula = $"{{FOrderItems.OrderNo}}='{wo.OrderNo}'"
            });
        }

        protected async Task PrintWoStatusAsync(PartsWorkOrderListRow wo)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = ReportNames.Parts.CustomerPO_ItemParts_WO_Status,
                SelectionFormula = $"{{FOrderItems.OrderNo}}='{wo.OrderNo}'"
            });
        }

        protected async Task PrintWoPlanningAsync(bool partWise)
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
