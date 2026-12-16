using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using System;
using System.Threading;
using System.Threading.Tasks;

namespace Impulse.Services.Setup
{
    public class ScheduledWhatsAppAlertBackgroundService : BackgroundService
    {
        private readonly IServiceScopeFactory _scopeFactory;
        private readonly ILogger<ScheduledWhatsAppAlertBackgroundService> _logger;

        public ScheduledWhatsAppAlertBackgroundService(
            IServiceScopeFactory scopeFactory,
            ILogger<ScheduledWhatsAppAlertBackgroundService> logger)
        {
            _scopeFactory = scopeFactory;
            _logger = logger;
        }

        protected override async Task ExecuteAsync(CancellationToken stoppingToken)
        {
            // Give app startup and WhatsApp gateway a short breathing window
            await Task.Delay(TimeSpan.FromSeconds(35), stoppingToken);

            while (!stoppingToken.IsCancellationRequested)
            {
                try
                {
                    using var scope = _scopeFactory.CreateScope();
                    var alertService = scope.ServiceProvider.GetRequiredService<IScheduledWhatsAppAlertService>();
                    await alertService.CheckAndDispatchDueAlertsAsync();
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error in ScheduledWhatsAppAlertBackgroundService tick.");
                }

                await Task.Delay(TimeSpan.FromSeconds(60), stoppingToken);
            }
        }
    }
}
