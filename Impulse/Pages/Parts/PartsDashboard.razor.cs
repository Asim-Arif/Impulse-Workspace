using System.Threading.Tasks;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Parts
{
    public partial class PartsDashboard : ComponentBase
    {
        [Inject]
        private ILicenseService LicenseService { get; set; } = default!;

        [Inject]
        private IReportNavigationService ReportNavigationService { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);

        protected async Task PrintSimpleReportAsync(string reportName)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = reportName
            });
        }
    }
}
