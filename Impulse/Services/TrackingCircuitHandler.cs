using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Components.Routing;
using Microsoft.AspNetCore.Components.Server.Circuits;
using Microsoft.AspNetCore.Http;
using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace Impulse.Services
{
    public class TrackingCircuitHandler : CircuitHandler
    {
        private readonly IActiveCircuitTracker _tracker;
        private readonly AuthenticationStateProvider _authStateProvider;
        private readonly IHttpContextAccessor _httpContextAccessor;
        private readonly NavigationManager _navigationManager;

        private string? _circuitId;

        public TrackingCircuitHandler(
            IActiveCircuitTracker tracker,
            AuthenticationStateProvider authStateProvider,
            IHttpContextAccessor httpContextAccessor,
            NavigationManager navigationManager)
        {
            _tracker = tracker;
            _authStateProvider = authStateProvider;
            _httpContextAccessor = httpContextAccessor;
            _navigationManager = navigationManager;
        }

        public override async Task OnCircuitOpenedAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            _circuitId = circuit.Id;
            string userName = await ResolveUserNameAsync();
            string ipAddress = ResolveIpAddress();
            string browser = ResolveBrowser();
            string currentPage = GetRelativePath(_navigationManager.Uri);

            _tracker.Register(new ActiveCircuitInfo
            {
                CircuitId = circuit.Id,
                UserName = userName,
                IpAddress = ipAddress,
                Browser = browser,
                CurrentPage = currentPage,
                ConnectedAt = DateTime.Now,
                LastActivityAt = DateTime.Now,
                IsConnected = true
            });

            _navigationManager.LocationChanged += HandleLocationChanged;
        }

        public override async Task OnConnectionUpAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            string userName = await ResolveUserNameAsync();
            _tracker.UpdateConnectionState(circuit.Id, true, userName);
        }

        public override Task OnConnectionDownAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            _tracker.UpdateConnectionState(circuit.Id, false);
            return Task.CompletedTask;
        }

        public override Task OnCircuitClosedAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            _navigationManager.LocationChanged -= HandleLocationChanged;
            _tracker.Remove(circuit.Id);
            return Task.CompletedTask;
        }

        public override Func<CircuitInboundActivityContext, Task> CreateInboundActivityHandler(
            Func<CircuitInboundActivityContext, Task> next)
        {
            return async context =>
            {
                if (_circuitId != null)
                {
                    _tracker.TouchActivity(_circuitId);
                }
                await next(context);
            };
        }

        private void HandleLocationChanged(object? sender, LocationChangedEventArgs e)
        {
            if (_circuitId != null)
            {
                _tracker.UpdateLocation(_circuitId, GetRelativePath(e.Location));
            }
        }

        private async Task<string> ResolveUserNameAsync()
        {
            try
            {
                var authState = await _authStateProvider.GetAuthenticationStateAsync();
                var name = authState.User?.Identity?.Name;
                if (!string.IsNullOrWhiteSpace(name))
                    return name;
            }
            catch
            {
                // Fall back to HttpContext
            }

            var httpUser = _httpContextAccessor.HttpContext?.User?.Identity?.Name;
            return string.IsNullOrWhiteSpace(httpUser) ? "Anonymous" : httpUser;
        }

        private string ResolveIpAddress()
        {
            var httpContext = _httpContextAccessor.HttpContext;
            if (httpContext == null) return "Unknown";

            var forwarded = httpContext.Request.Headers["X-Forwarded-For"].FirstOrDefault();
            if (!string.IsNullOrWhiteSpace(forwarded))
            {
                return forwarded.Split(',')[0].Trim();
            }

            var remoteIp = httpContext.Connection.RemoteIpAddress?.ToString();
            if (remoteIp == "::1") return "127.0.0.1";
            return string.IsNullOrWhiteSpace(remoteIp) ? "Unknown" : remoteIp;
        }

        private string ResolveBrowser()
        {
            var ua = _httpContextAccessor.HttpContext?.Request.Headers["User-Agent"].FirstOrDefault();
            if (string.IsNullOrWhiteSpace(ua)) return "Unknown";

            string os = ua.Contains("Windows", StringComparison.OrdinalIgnoreCase) ? "Windows"
                      : ua.Contains("Android", StringComparison.OrdinalIgnoreCase) ? "Android"
                      : ua.Contains("iPhone", StringComparison.OrdinalIgnoreCase) || ua.Contains("iPad", StringComparison.OrdinalIgnoreCase) ? "iOS"
                      : ua.Contains("Mac OS", StringComparison.OrdinalIgnoreCase) ? "macOS"
                      : ua.Contains("Linux", StringComparison.OrdinalIgnoreCase) ? "Linux"
                      : "Other";

            string browser = ua.Contains("Edg/", StringComparison.OrdinalIgnoreCase) ? "Edge"
                           : ua.Contains("OPR/", StringComparison.OrdinalIgnoreCase) || ua.Contains("Opera", StringComparison.OrdinalIgnoreCase) ? "Opera"
                           : ua.Contains("Chrome/", StringComparison.OrdinalIgnoreCase) ? "Chrome"
                           : ua.Contains("Firefox/", StringComparison.OrdinalIgnoreCase) ? "Firefox"
                           : ua.Contains("Safari/", StringComparison.OrdinalIgnoreCase) ? "Safari"
                           : "Browser";

            return $"{browser} ({os})";
        }

        private string GetRelativePath(string uri)
        {
            try
            {
                var rel = _navigationManager.ToBaseRelativePath(uri);
                return "/" + rel.TrimStart('/');
            }
            catch
            {
                return "/";
            }
        }
    }
}
