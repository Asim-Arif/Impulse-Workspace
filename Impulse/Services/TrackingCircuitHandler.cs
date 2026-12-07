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
        private readonly Impulse.Services.Security.IUserLoginHistoryService _loginHistory;

        private string? _circuitId;
        private string _resolvedUserName = "Anonymous";
        private string? _sessionToken;
        private DateTime _lastActivityAt = DateTime.Now;

        public TrackingCircuitHandler(
            IActiveCircuitTracker tracker,
            AuthenticationStateProvider authStateProvider,
            IHttpContextAccessor httpContextAccessor,
            NavigationManager navigationManager,
            Impulse.Services.Security.IUserLoginHistoryService loginHistory)
        {
            _tracker = tracker;
            _authStateProvider = authStateProvider;
            _httpContextAccessor = httpContextAccessor;
            _navigationManager = navigationManager;
            _loginHistory = loginHistory;
        }

        public override async Task OnCircuitOpenedAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            _circuitId = circuit.Id;
            _lastActivityAt = DateTime.Now;
            var (userName, sessionToken) = await ResolveUserIdentityAsync();
            _resolvedUserName = userName;
            _sessionToken = sessionToken;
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
            var (userName, sessionToken) = await ResolveUserIdentityAsync();
            if (!string.IsNullOrWhiteSpace(userName) && !string.Equals(userName, "Anonymous", StringComparison.OrdinalIgnoreCase))
            {
                _resolvedUserName = userName;
                if (!string.IsNullOrWhiteSpace(sessionToken)) _sessionToken = sessionToken;
            }
            _tracker.UpdateConnectionState(circuit.Id, true, _resolvedUserName);
        }

        public override Task OnConnectionDownAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            _tracker.UpdateConnectionState(circuit.Id, false);
            return Task.CompletedTask;
        }

        public override async Task OnCircuitClosedAsync(Circuit circuit, CancellationToken cancellationToken)
        {
            _navigationManager.LocationChanged -= HandleLocationChanged;
            _tracker.Remove(circuit.Id);

            // If this user has no other active tabs left and hasn't manually signed out, record IdleTimeout / BrowserClosed
            if (!string.IsNullOrWhiteSpace(_resolvedUserName) &&
                !string.Equals(_resolvedUserName, "Anonymous", StringComparison.OrdinalIgnoreCase))
            {
                bool hasOtherActiveTabs = _tracker.GetActiveCircuits()
                    .Any(c => string.Equals(c.UserName, _resolvedUserName, StringComparison.OrdinalIgnoreCase));

                if (!hasOtherActiveTabs)
                {
                    double idleMinutes = (DateTime.Now - _lastActivityAt).TotalMinutes;
                    string reason = idleMinutes >= 25 ? "IdleTimeout" : "BrowserClosed";
                    await _loginHistory.LogLogoutAsync(_sessionToken, _resolvedUserName, reason);
                }
            }
        }

        public override Func<CircuitInboundActivityContext, Task> CreateInboundActivityHandler(
            Func<CircuitInboundActivityContext, Task> next)
        {
            return async context =>
            {
                _lastActivityAt = DateTime.Now;
                if (_circuitId != null)
                {
                    if (string.Equals(_resolvedUserName, "Anonymous", StringComparison.OrdinalIgnoreCase))
                    {
                        var (userName, sessionToken) = await ResolveUserIdentityAsync();
                        if (!string.Equals(userName, "Anonymous", StringComparison.OrdinalIgnoreCase))
                        {
                            _resolvedUserName = userName;
                            if (!string.IsNullOrWhiteSpace(sessionToken)) _sessionToken = sessionToken;
                            _tracker.TouchActivity(_circuitId, _resolvedUserName);
                        }
                        else
                        {
                            _tracker.TouchActivity(_circuitId);
                        }
                    }
                    else
                    {
                        _tracker.TouchActivity(_circuitId);
                    }
                }
                await next(context);
            };
        }

        private void HandleLocationChanged(object? sender, LocationChangedEventArgs e)
        {
            _lastActivityAt = DateTime.Now;
            if (_circuitId != null)
            {
                _tracker.UpdateLocation(_circuitId, GetRelativePath(e.Location));
            }
        }

        private async Task<(string UserName, string? SessionToken)> ResolveUserIdentityAsync()
        {
            try
            {
                var authState = await _authStateProvider.GetAuthenticationStateAsync();
                var name = authState.User?.Identity?.Name;
                var token = authState.User?.FindFirst("LoginSessionToken")?.Value;
                if (!string.IsNullOrWhiteSpace(name))
                    return (name, token);
            }
            catch
            {
                // Fall back to HttpContext
            }

            var httpUser = _httpContextAccessor.HttpContext?.User?.Identity?.Name;
            var httpToken = _httpContextAccessor.HttpContext?.User?.FindFirst("LoginSessionToken")?.Value;
            return (string.IsNullOrWhiteSpace(httpUser) ? "Anonymous" : httpUser, httpToken);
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
