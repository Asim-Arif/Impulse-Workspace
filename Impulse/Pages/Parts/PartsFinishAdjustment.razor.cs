using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;

namespace Impulse.Pages.Parts
{
    public partial class PartsFinishAdjustment : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;

        [SupplyParameterFromQuery(Name = "orderNo")]
        public string? QueryOrderNo { get; set; }

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }
        protected string ActiveTab { get; set; } = "open";
        protected string? SearchText { get; set; }

        protected List<PartsMainItemForAdjustmentRow> PendingItems { get; set; } = new();
        protected List<PartsMainItemAdjustmentHistoryRow> History { get; set; } = new();

        protected bool ShowModal { get; set; }
        protected PartsMainItemForAdjustmentRow? TargetItem { get; set; }
        protected int QtyClosed { get; set; }
        protected int QtyStock { get; set; }
        protected DateTime AdjDate { get; set; } = DateTime.Today;

        private string _currentUser = "System";

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUser = auth.User?.Identity?.Name ?? "System";
            if (!string.IsNullOrWhiteSpace(QueryOrderNo))
                SearchText = QueryOrderNo;

            await LoadAllAsync();
        }

        protected async Task LoadAllAsync()
        {
            IsLoading = true;
            try
            {
                PendingItems = await PartsService.GetMainItemsForAdjustmentAsync(SearchText);
                History = await PartsService.GetMainItemAdjustmentHistoryAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to load finish adjustments: " + ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected void OpenAdjustModal(PartsMainItemForAdjustmentRow item)
        {
            TargetItem = item;
            QtyClosed = item.BalanceQty;
            QtyStock = 0;
            AdjDate = DateTime.Today;
            ShowModal = true;
        }

        protected async Task ConfirmAdjustAsync()
        {
            if (TargetItem == null) return;
            IsSaving = true;
            try
            {
                var (ok, msg) = await PartsService.SaveMainItemAdjustmentAsync(
                    TargetItem.EntryID, QtyClosed, QtyStock, AdjDate, _currentUser, Environment.MachineName);
                if (ok)
                {
                    NotificationService.ShowSuccess("Adjustment Saved", msg);
                    ShowModal = false;
                    await LoadAllAsync();
                }
                else NotificationService.ShowWarning("Validation", msg);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", "Failed to save adjustment: " + ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }
    }
}
