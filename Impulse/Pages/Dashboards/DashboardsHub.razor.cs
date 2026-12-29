using Impulse.Services.Setup;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Dashboards
{
    public partial class DashboardsHub : ComponentBase
    {
        [Inject] private IUserPermissionService PermissionService { get; set; } = null!;
    }
}
