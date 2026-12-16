using DataAccessLibrary.Models.ViewModels.Setup;
using Impulse.Services;
using Microsoft.AspNetCore.Components;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace Impulse.Pages.Setup
{
    public partial class ScheduledWhatsAppAlerts : ComponentBase
    {
        private List<ScheduledWhatsAppAlertConfig> Configs { get; set; } = new();
        private List<ScheduledWhatsAppAlertLogEntry> RecentLogs { get; set; } = new();

        private bool IsLoading { get; set; } = false;
        private bool IsSaving { get; set; } = false;
        private string? SendingAlertKey { get; set; }

        private DateTime TestReportDate { get; set; } = DateTime.Today;
        private string SelectedCategory { get; set; } = "All";
        private string BulkRecipients { get; set; } = string.Empty;
        private string BulkEmailRecipients { get; set; } = string.Empty;
        private string CurrentUserName { get; set; } = "System";

        private IEnumerable<ScheduledWhatsAppAlertConfig> FilteredConfigs =>
            SelectedCategory == "All"
                ? Configs
                : Configs.Where(c => string.Equals(c.Category, SelectedCategory, StringComparison.OrdinalIgnoreCase));

        protected override async Task OnInitializedAsync()
        {
            var auth = await AuthenticationStateProvider.GetAuthenticationStateAsync();
            if (auth?.User?.Identity?.IsAuthenticated == true && !string.IsNullOrWhiteSpace(auth.User.Identity.Name))
            {
                CurrentUserName = auth.User.Identity.Name;
            }

            await LoadDataAsync();
        }

        private async Task LoadDataAsync()
        {
            IsLoading = true;
            await InvokeAsync(StateHasChanged);
            try
            {
                Configs = await AlertService.GetAllConfigsAsync();
                RecentLogs = await AlertService.GetRecentLogsAsync(30);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Load Error", ex.Message);
            }
            finally
            {
                IsLoading = false;
                await InvokeAsync(StateHasChanged);
            }
        }

        private async Task SaveSingleAsync(ScheduledWhatsAppAlertConfig cfg)
        {
            IsSaving = true;
            try
            {
                await AlertService.SaveConfigAsync(cfg);
                NotificationService.ShowSuccess("Saved", $"Updated '{cfg.AlertName}'.");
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

        private async Task SaveAllVisibleAsync()
        {
            IsSaving = true;
            try
            {
                int count = 0;
                foreach (var cfg in FilteredConfigs)
                {
                    await AlertService.SaveConfigAsync(cfg);
                    count++;
                }
                NotificationService.ShowSuccess("Saved All", $"Saved {count} scheduled alert(s).");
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

        private async Task ApplyBulkRecipientsAsync()
        {
            if (string.IsNullOrWhiteSpace(BulkRecipients) && string.IsNullOrWhiteSpace(BulkEmailRecipients))
            {
                NotificationService.ShowWarning("Recipients Required", "Enter at least one WhatsApp number or Email address first.");
                return;
            }

            foreach (var cfg in FilteredConfigs)
            {
                if (!string.IsNullOrWhiteSpace(BulkRecipients))
                    cfg.Recipients = BulkRecipients.Trim();
                if (!string.IsNullOrWhiteSpace(BulkEmailRecipients))
                    cfg.EmailRecipients = BulkEmailRecipients.Trim();
            }

            await SaveAllVisibleAsync();
        }

        private async Task SendNowAsync(ScheduledWhatsAppAlertConfig cfg)
        {
            SendingAlertKey = cfg.AlertKey;
            await InvokeAsync(StateHasChanged);

            try
            {
                // Persist any unsaved edits on this row first
                await AlertService.SaveConfigAsync(cfg);

                var result = await AlertService.DispatchAlertAsync(
                    cfg.AlertKey,
                    TestReportDate,
                    triggeredBy: CurrentUserName,
                    ignoreSkipIfEmpty: false);

                if (result.Status == "Sent")
                    NotificationService.ShowSuccess("Alert Sent", $"{cfg.AlertName}: {result.Message}");
                else if (result.Status == "SkippedEmpty")
                    NotificationService.ShowInformation("Skipped (Empty)", $"{cfg.AlertName}: {result.Message}");
                else if (result.Status == "Partial")
                    NotificationService.ShowWarning("Partially Sent", $"{cfg.AlertName}: {result.Message}");
                else
                    NotificationService.ShowError("Send Failed", $"{cfg.AlertName}: {result.Message}");

                await LoadDataAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Send Error", ex.Message);
            }
            finally
            {
                SendingAlertKey = null;
                await InvokeAsync(StateHasChanged);
            }
        }

        private static string GetCategoryBadgeClass(string category) => category switch
        {
            "Accounts" => "bg-success-subtle text-success border border-success-subtle",
            "Production" => "bg-primary-subtle text-primary border border-primary-subtle",
            "Export" => "bg-warning-subtle text-dark border border-warning-subtle",
            "Payroll" => "bg-info-subtle text-info border border-info-subtle",
            _ => "bg-secondary-subtle text-secondary"
        };

        private static string GetStatusBadgeClass(string status) => status switch
        {
            "Sent" => "bg-success",
            "SkippedEmpty" => "bg-secondary",
            "Partial" => "bg-warning text-dark",
            _ => "bg-danger"
        };
    }
}
