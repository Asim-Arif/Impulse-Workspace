using System;
using System.Threading.Tasks;
using Impulse.Services;
using Impulse.Services.Setup;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Setups
{
    public partial class SetupDashboard : ComponentBase, IDisposable
    {
        [Inject]
        protected IUserService UserService { get; set; } = default!;

        [Inject]
        protected IUserPermissionService PermissionService { get; set; } = default!;

        [Inject]
        protected NavigationManager NavigationManager { get; set; } = default!;

        [Inject]
        protected IActiveCircuitTracker CircuitTracker { get; set; } = default!;

        protected int TotalUsers { get; set; } = 0;
        protected int ActiveUsers { get; set; } = 0;
        protected int InactiveUsers { get; set; } = 0;
        protected int OnlineUsers { get; set; } = 0;
        protected int OnlineTabs { get; set; } = 0;
        protected bool IsLoading { get; set; } = true;

        protected override async Task OnInitializedAsync()
        {
            if (!PermissionService.HasModuleAccess("Setup"))
            {
                NavigationManager.NavigateTo("/");
                return;
            }

            CircuitTracker.OnChanged += HandleCircuitsChanged;
            RefreshOnlineStats();

            try
            {
                IsLoading = true;
                var stats = await UserService.GetUserStatisticsAsync();
                TotalUsers = stats.TotalUsers;
                ActiveUsers = stats.ActiveUsers;
                InactiveUsers = stats.InactiveUsers;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading setup dashboard stats: {ex.Message}");
            }
            finally
            {
                IsLoading = false;
            }
        }

        private void HandleCircuitsChanged()
        {
            _ = InvokeAsync(() =>
            {
                RefreshOnlineStats();
                StateHasChanged();
            });
        }

        private void RefreshOnlineStats()
        {
            OnlineUsers = CircuitTracker.ConnectedUserCount;
            OnlineTabs = CircuitTracker.ConnectedTabCount;
        }

        public void Dispose()
        {
            CircuitTracker.OnChanged -= HandleCircuitsChanged;
        }
    }
}
