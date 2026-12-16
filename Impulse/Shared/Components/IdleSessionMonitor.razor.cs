using System;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Setup;
using Impulse.Services;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.Extensions.Logging;
using Microsoft.JSInterop;

namespace Impulse.Shared.Components
{
    public partial class IdleSessionMonitor : ComponentBase, IAsyncDisposable
    {
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] private IDBHelperService DB { get; set; } = default!;
        [Inject] private IUserDataAccess UserData { get; set; } = default!;
        [Inject] private IJSRuntime JSRuntime { get; set; } = default!;
        [Inject] private NavigationManager NavigationManager { get; set; } = default!;
        [Inject] private ILogger<IdleSessionMonitor> Logger { get; set; } = default!;

        protected bool ShowWarningModal { get; set; }
        protected int SecondsRemaining { get; set; } = 60;

        private DotNetObjectReference<IdleSessionMonitor>? _dotNetRef;
        private bool _isMonitoring;
        private bool _shouldStartJs;
        private int _timeoutMinutes = 30;

        protected override async Task OnInitializedAsync()
        {
            try
            {
                var authState = await AuthStateProvider.GetAuthenticationStateAsync();
                var user = authState.User;
                if (user?.Identity?.IsAuthenticated != true || string.IsNullOrWhiteSpace(user.Identity.Name))
                    return;

                // 1. Check global GeneralData toggle (defaults to disabled if not seeded yet)
                var enabledVal = await DB.getGeneralDataValueAsync("IdleTimeoutEnabled");
                bool isEnabled = string.Equals(enabledVal?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                              || string.Equals(enabledVal?.Trim(), "1", StringComparison.Ordinal);
                if (!isEnabled)
                    return;

                // 2. Read timeout minutes from GeneralData (default 30)
                var minutesVal = await DB.getGeneralDataValueAsync("IdleTimeoutMinutes");
                if (int.TryParse(minutesVal?.Trim(), out int parsedMinutes) && parsedMinutes > 0)
                {
                    _timeoutMinutes = parsedMinutes;
                }

                // 3. Check per-user exemption flag (Users.ExemptIdleTimeout)
                var dbUser = await UserData.GetUserByUserNameAsync(user.Identity.Name);
                if (dbUser != null && dbUser.ExemptIdleTimeout)
                    return;

                _shouldStartJs = true;
            }
            catch (Exception ex)
            {
                Logger.LogWarning(ex, "IdleSessionMonitor initialization skipped due to error.");
            }
        }

        protected override async Task OnAfterRenderAsync(bool firstRender)
        {
            if (_shouldStartJs && !_isMonitoring)
            {
                _shouldStartJs = false;
                try
                {
                    _dotNetRef = DotNetObjectReference.Create(this);
                    await JSRuntime.InvokeVoidAsync("impulseIdleTimeout.start", _dotNetRef, _timeoutMinutes, 60);
                    _isMonitoring = true;
                }
                catch (Exception ex)
                {
                    Logger.LogWarning(ex, "Could not start idle-timeout JS monitor.");
                }
            }
        }

        [JSInvokable]
        public Task OnIdleWarning(int secondsLeft)
        {
            SecondsRemaining = secondsLeft;
            ShowWarningModal = true;
            return InvokeAsync(StateHasChanged);
        }

        [JSInvokable]
        public Task OnActivityResumed()
        {
            if (ShowWarningModal)
            {
                ShowWarningModal = false;
                return InvokeAsync(StateHasChanged);
            }
            return Task.CompletedTask;
        }

        protected async Task StayLoggedInAsync()
        {
            ShowWarningModal = false;
            try
            {
                await JSRuntime.InvokeVoidAsync("impulseIdleTimeout.reset");
            }
            catch { }
        }

        protected void SignOutNow()
        {
            ShowWarningModal = false;
            NavigationManager.NavigateTo("/Identity/Account/Logout?reason=IdleTimeout", forceLoad: true);
        }

        public async ValueTask DisposeAsync()
        {
            if (_isMonitoring)
            {
                _isMonitoring = false;
                try
                {
                    await JSRuntime.InvokeVoidAsync("impulseIdleTimeout.stop");
                }
                catch { }
            }
            _dotNetRef?.Dispose();
        }
    }
}
