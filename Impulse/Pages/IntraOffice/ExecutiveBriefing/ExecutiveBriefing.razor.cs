using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Impulse.Services.IntraOffice;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Radzen;

namespace Impulse.Pages.IntraOffice.ExecutiveBriefing
{
    public partial class ExecutiveBriefing : ComponentBase
    {
        [Inject] private IExecutiveBriefingService BriefingService { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] private Radzen.NotificationService NotificationService { get; set; } = default!;

        protected string ActiveTab { get; set; } = "Pulse";
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; } = false;
        protected bool IsSending { get; set; } = false;

        protected ExecutiveBriefingConfig Config { get; set; } = new();
        protected DateTime? LastSentDate { get; set; }
        protected ExecutiveBriefingSnapshot? Snapshot { get; set; }
        protected string PreviewHtml { get; set; } = string.Empty;

        protected string TestRecipientName { get; set; } = "Director";
        protected string TestPhoneNumber { get; set; } = string.Empty;

        protected string NewRecipientName { get; set; } = string.Empty;
        protected string NewRecipientPhone { get; set; } = string.Empty;

        private string? _currentUserName;

        protected override async Task OnInitializedAsync()
        {
            var auth = await AuthStateProvider.GetAuthenticationStateAsync();
            _currentUserName = auth.User?.Identity?.Name;

            var loaded = await BriefingService.GetConfigAsync();
            Config = loaded.Config;
            LastSentDate = loaded.LastSentDate;

            if (Config.Recipients.Any())
            {
                TestRecipientName = Config.Recipients[0].Name;
                TestPhoneNumber = Config.Recipients[0].Phone;
            }

            await RefreshSnapshotAsync();
        }

        protected async Task RefreshSnapshotAsync()
        {
            IsLoading = true;
            try
            {
                Snapshot = await BriefingService.BuildSnapshotAsync();
                PreviewHtml = BriefingService.BuildScorecardHtml(Snapshot, Config);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Load Failed", ex.Message, 5000);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected void OnSendTimeChanged(ChangeEventArgs e)
        {
            var val = e.Value?.ToString();
            if (!string.IsNullOrWhiteSpace(val))
            {
                Config.SendTime = val.Length >= 5 ? val.Substring(0, 5) : val;
            }
        }

        protected void AddRecipient()
        {
            var phone = NewRecipientPhone?.Trim() ?? string.Empty;
            var name = string.IsNullOrWhiteSpace(NewRecipientName) ? "Director" : NewRecipientName.Trim();
            if (string.IsNullOrWhiteSpace(phone))
            {
                NotificationService.Notify(NotificationSeverity.Warning, "Phone Required", "Enter a WhatsApp number with country code (e.g. 923001234567).", 4000);
                return;
            }

            if (Config.Recipients.Any(r => string.Equals(r.Phone, phone, StringComparison.OrdinalIgnoreCase)))
            {
                NotificationService.Notify(NotificationSeverity.Info, "Already Added", "This WhatsApp number is already in the recipient list.", 3000);
                return;
            }

            Config.Recipients.Add(new ExecutiveBriefingRecipient { Name = name, Phone = phone });
            NewRecipientName = string.Empty;
            NewRecipientPhone = string.Empty;
        }

        protected void RemoveRecipient(ExecutiveBriefingRecipient recipient)
        {
            Config.Recipients.Remove(recipient);
        }

        protected async Task SaveSettingsAsync()
        {
            IsSaving = true;
            try
            {
                await BriefingService.SaveConfigAsync(Config, _currentUserName);
                if (Snapshot != null)
                {
                    PreviewHtml = BriefingService.BuildScorecardHtml(Snapshot, Config);
                }
                NotificationService.Notify(NotificationSeverity.Success, "Saved", "Executive Morning Briefing settings saved successfully.", 4000);
            }
            catch (Exception ex)
            {
                NotificationService.Notify(NotificationSeverity.Error, "Save Error", ex.Message, 5000);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task SendTestBriefingAsync()
        {
            if (string.IsNullOrWhiteSpace(TestPhoneNumber))
            {
                NotificationService.Notify(NotificationSeverity.Warning, "Enter WhatsApp Number", "Please enter a WhatsApp number (e.g. 923001234567).", 4000);
                return;
            }

            IsSending = true;
            try
            {
                var targets = new List<ExecutiveBriefingRecipient>
                {
                    new() { Name = string.IsNullOrWhiteSpace(TestRecipientName) ? "Director" : TestRecipientName.Trim(), Phone = TestPhoneNumber.Trim() }
                };
                var results = await BriefingService.SendBriefingAsync(targets);
                var first = results.FirstOrDefault();
                if (first != null && first.Success)
                {
                    NotificationService.Notify(NotificationSeverity.Success, "Test Briefing Sent", $"Sent ({first.Mode}) to {first.Phone}!", 5000);
                }
                else
                {
                    NotificationService.Notify(NotificationSeverity.Error, "Send Failed", first?.Message ?? "WhatsApp gateway did not respond.", 6000);
                }
            }
            finally
            {
                IsSending = false;
            }
        }

        protected async Task SendToAllRecipientsAsync()
        {
            if (!Config.Recipients.Any()) return;

            IsSending = true;
            try
            {
                await BriefingService.SaveConfigAsync(Config, _currentUserName);
                var results = await BriefingService.SendBriefingAsync();
                int ok = results.Count(r => r.Success);
                int fail = results.Count(r => !r.Success);
                if (ok > 0)
                {
                    await BriefingService.MarkSentTodayAsync();
                    LastSentDate = DateTime.Today;
                    NotificationService.Notify(NotificationSeverity.Success, "Briefing Dispatched", $"Delivered to {ok} recipient(s)" + (fail > 0 ? $" ({fail} failed)" : "."), 5000);
                }
                else
                {
                    NotificationService.Notify(NotificationSeverity.Error, "Delivery Failed", results.FirstOrDefault()?.Message ?? "Could not reach WhatsApp gateway.", 6000);
                }
            }
            finally
            {
                IsSending = false;
            }
        }
    }
}
