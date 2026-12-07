using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Net.Http;
using System.Threading.Tasks;
using Impulse.Services;
using Impulse.Services.IntraOffice;
using Impulse.Services.Security;
using Impulse.Shared.Components;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.Configuration;
using System.Data.SqlClient;

namespace Impulse.Pages.IntraOffice.Admin
{
    public partial class HealthStatus : ComponentBase, IDisposable
    {
        [Inject] private IIntraOfficeService IntraOfficeService { get; set; } = null!;
        [Inject] private IActiveCircuitTracker CircuitTracker { get; set; } = null!;
        [Inject] private IConfiguration Configuration { get; set; } = null!;
        [Inject] private IUserLoginHistoryService LoginHistoryService { get; set; } = null!;

        protected bool IsRefreshing { get; set; } = false;
        protected bool IsDbHealthy { get; set; } = true;
        protected string DatabaseName { get; set; } = "SQL Server";
        protected long DbLatencyMs { get; set; } = 0;
        protected bool IsWhatsAppRunning { get; set; } = false;
        protected string WhatsAppStatusText { get; set; } = "Checking...";
        protected long ProcessMemoryMb { get; set; } = 0;
        protected string UptimeString { get; set; } = string.Empty;
        protected DateTime LastChecked { get; set; } = DateTime.UtcNow;

        // Live Connected Users (Blazor Server Circuits)
        protected IReadOnlyList<ActiveCircuitInfo> ActiveCircuits { get; set; } = Array.Empty<ActiveCircuitInfo>();
        protected int OnlineUserCount { get; set; } = 0;
        protected int OnlineTabCount { get; set; } = 0;
        protected int ReconnectingTabCount => ActiveCircuits.Count(c => !c.IsConnected);
        protected bool ShowReconnecting { get; set; } = false;
        protected string UserSearchText { get; set; } = string.Empty;
        protected TableSortState SortState { get; } = new();

        // User Login & Logout History
        protected List<UserLoginHistoryRecord> LoginHistory { get; set; } = new();
        protected bool IsLoadingHistory { get; set; } = false;
        protected DateTime HistoryFromDate { get; set; } = DateTime.Today.AddDays(-7);
        protected DateTime HistoryToDate { get; set; } = DateTime.Today;
        protected string HistoryStatusFilter { get; set; } = "All";
        protected string HistorySearchText { get; set; } = string.Empty;

        protected IEnumerable<ActiveCircuitInfo> FilteredCircuits => ActiveCircuits
            .Where(c => ShowReconnecting || c.IsConnected)
            .Where(c => string.IsNullOrWhiteSpace(UserSearchText) ||
                c.UserName.Contains(UserSearchText.Trim(), StringComparison.OrdinalIgnoreCase) ||
                c.CurrentPage.Contains(UserSearchText.Trim(), StringComparison.OrdinalIgnoreCase) ||
                c.IpAddress.Contains(UserSearchText.Trim(), StringComparison.OrdinalIgnoreCase) ||
                c.Browser.Contains(UserSearchText.Trim(), StringComparison.OrdinalIgnoreCase))
            .ApplySort(SortState);

        protected override async Task OnInitializedAsync()
        {
            ResolveDatabaseName();
            CircuitTracker.OnChanged += HandleCircuitsChanged;
            RefreshLiveUsers();
            await RefreshHealthStatusAsync();
            await LoadLoginHistoryAsync();
        }

        protected async Task LoadLoginHistoryAsync()
        {
            IsLoadingHistory = true;
            try
            {
                LoginHistory = await LoginHistoryService.GetRecentHistoryAsync(
                    HistoryFromDate,
                    HistoryToDate,
                    HistorySearchText,
                    HistoryStatusFilter,
                    300);
            }
            finally
            {
                IsLoadingHistory = false;
            }
        }

        protected static string FormatSessionDuration(DateTime loginTime, DateTime? logoutTime)
        {
            if (!logoutTime.HasValue) return "—";
            var span = logoutTime.Value - loginTime;
            if (span.TotalSeconds < 0) return "—";
            if (span.TotalMinutes < 1) return "< 1m";
            if (span.TotalHours < 1) return $"{(int)span.TotalMinutes}m";
            return $"{(int)span.TotalHours}h {span.Minutes}m";
        }

        protected static string GetLoginStatusBadgeClass(string status) => status switch
        {
            "Success" => "bg-success-subtle text-success border border-success-subtle",
            "Failed" => "bg-danger-subtle text-danger border border-danger-subtle",
            _ => "bg-warning-subtle text-warning-emphasis border border-warning-subtle"
        };

        protected static string GetLogoutReasonBadgeClass(string? reason) => reason switch
        {
            "Manual" => "bg-secondary-subtle text-secondary border",
            "IdleTimeout" => "bg-warning-subtle text-warning-emphasis border border-warning-subtle",
            "BrowserClosed" => "bg-info-subtle text-info-emphasis border border-info-subtle",
            "RemoteExpired" => "bg-danger-subtle text-danger border border-danger-subtle",
            _ => "bg-light text-muted border"
        };

        private void ResolveDatabaseName()
        {
            try
            {
                var connStr = Configuration.GetConnectionString("DefaultConnection");
                if (!string.IsNullOrWhiteSpace(connStr))
                {
                    var builder = new SqlConnectionStringBuilder(connStr);
                    if (!string.IsNullOrWhiteSpace(builder.InitialCatalog))
                    {
                        DatabaseName = builder.InitialCatalog;
                    }
                }
            }
            catch
            {
                DatabaseName = "Database";
            }
        }

        private void HandleCircuitsChanged()
        {
            _ = InvokeAsync(() =>
            {
                RefreshLiveUsers();
                StateHasChanged();
            });
        }

        protected void RefreshLiveUsers()
        {
            ActiveCircuits = CircuitTracker.GetActiveCircuits();
            OnlineUserCount = CircuitTracker.ConnectedUserCount;
            OnlineTabCount = CircuitTracker.ConnectedTabCount;
        }

        protected static string FormatRelativeTime(DateTime dt)
        {
            var span = DateTime.Now - dt;
            if (span.TotalSeconds < 15) return "Just now";
            if (span.TotalMinutes < 1) return $"{(int)span.TotalSeconds}s ago";
            if (span.TotalHours < 1) return $"{(int)span.TotalMinutes}m ago";
            return $"{(int)span.TotalHours}h {span.Minutes}m ago";
        }

        protected static string FormatDuration(DateTime connectedAt)
        {
            var span = DateTime.Now - connectedAt;
            if (span.TotalMinutes < 1) return "< 1m";
            if (span.TotalHours < 1) return $"{(int)span.TotalMinutes}m";
            return $"{(int)span.TotalHours}h {span.Minutes}m";
        }

        public void Dispose()
        {
            CircuitTracker.OnChanged -= HandleCircuitsChanged;
        }

        protected async Task RefreshHealthStatusAsync()
        {
            IsRefreshing = true;
            try
            {
                LastChecked = DateTime.UtcNow;
                RefreshLiveUsers();

                // Check DB
                var sw = Stopwatch.StartNew();
                try
                {
                    var users = await IntraOfficeService.GetActiveUsersAsync();
                    sw.Stop();
                    DbLatencyMs = sw.ElapsedMilliseconds;
                    IsDbHealthy = true;
                }
                catch (Exception)
                {
                    IsDbHealthy = false;
                    DbLatencyMs = -1;
                }

                // Check Memory & Process
                var proc = Process.GetCurrentProcess();
                ProcessMemoryMb = proc.WorkingSet64 / (1024 * 1024);
                var uptime = DateTime.Now - proc.StartTime;
                UptimeString = $"{uptime.Days}d {uptime.Hours}h {uptime.Minutes}m";

                // Check WhatsApp Service
                try
                {
                    using var handler = new HttpClientHandler { UseProxy = false };
                    using var http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(6) };
                    var res = await http.GetAsync("http://127.0.0.1:3001/status");
                    if (res.IsSuccessStatusCode)
                    {
                        IsWhatsAppRunning = true;
                        WhatsAppStatusText = "Service Online";
                    }
                    else
                    {
                        IsWhatsAppRunning = false;
                        WhatsAppStatusText = "HTTP " + res.StatusCode;
                    }
                }
                catch
                {
                    IsWhatsAppRunning = false;
                    WhatsAppStatusText = "Offline (Local bridge stopped)";
                }
            }
            finally
            {
                IsRefreshing = false;
            }
        }
    }
}
