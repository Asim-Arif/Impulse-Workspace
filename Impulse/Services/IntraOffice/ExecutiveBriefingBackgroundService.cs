using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.IntraOffice
{
    public class ExecutiveBriefingBackgroundService : BackgroundService
    {
        private readonly IServiceScopeFactory _scopeFactory;
        private readonly ILogger<ExecutiveBriefingBackgroundService> _logger;

        public ExecutiveBriefingBackgroundService(
            IServiceScopeFactory scopeFactory,
            ILogger<ExecutiveBriefingBackgroundService> logger)
        {
            _scopeFactory = scopeFactory;
            _logger = logger;
        }

        protected override async Task ExecuteAsync(CancellationToken stoppingToken)
        {
            // Give app startup a short breathing window
            await Task.Delay(TimeSpan.FromSeconds(25), stoppingToken);

            while (!stoppingToken.IsCancellationRequested)
            {
                try
                {
                    await CheckAndDispatchAsync();
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error in ExecutiveBriefingBackgroundService tick.");
                }

                await Task.Delay(TimeSpan.FromSeconds(60), stoppingToken);
            }
        }

        private async Task CheckAndDispatchAsync()
        {
            using var scope = _scopeFactory.CreateScope();
            var briefingService = scope.ServiceProvider.GetRequiredService<IExecutiveBriefingService>();

            var (cfg, lastSentDate) = await briefingService.GetConfigAsync();
            if (!cfg.Enabled || cfg.Recipients == null || !cfg.Recipients.Any())
            {
                return;
            }

            var now = DateTime.Now;
            if (cfg.SkipSunday && now.DayOfWeek == DayOfWeek.Sunday)
            {
                return;
            }

            if (lastSentDate.HasValue && lastSentDate.Value.Date >= now.Date)
            {
                return;
            }

            if (!TimeSpan.TryParseExact(cfg.SendTime?.Trim(), @"hh\:mm", CultureInfo.InvariantCulture, out var targetTime) &&
                !TimeSpan.TryParse(cfg.SendTime?.Trim(), out targetTime))
            {
                targetTime = new TimeSpan(8, 30, 0);
            }

            if (now.TimeOfDay >= targetTime)
            {
                _logger.LogInformation("Dispatching scheduled Director's Morning Briefing at {Now}...", now);
                var results = await briefingService.SendBriefingAsync();
                if (results.Any(r => r.Success))
                {
                    await briefingService.MarkSentTodayAsync();
                    _logger.LogInformation("Director's Morning Briefing delivered to {Count} recipient(s).", results.Count(r => r.Success));
                }
            }
        }
    }
}
