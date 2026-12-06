using System;
using System.Threading.Tasks;
using Impulse.Services.Security;
using Microsoft.AspNetCore.Http;

namespace Impulse.Middleware
{
    public class SystemLockdownMiddleware
    {
        private readonly RequestDelegate _next;

        public SystemLockdownMiddleware(RequestDelegate next)
        {
            _next = next;
        }

        public async Task InvokeAsync(HttpContext context, ISystemLockdownService lockdownService)
        {
            if (!lockdownService.IsLocked)
            {
                await _next(context);
                return;
            }

            var path = context.Request.Path.Value ?? string.Empty;

            // Always allow Login, Logout, QR generator (for Crystal Reports), Blazor SignalR hub,
            // and static assets.
            if (path.StartsWith("/Identity/Account/Login", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/Identity/Account/Logout", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/api/qr", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/_blazor", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/_framework", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/_content", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/css", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/js", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/images", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/lib", StringComparison.OrdinalIgnoreCase))
            {
                await _next(context);
                return;
            }

            var userName = context.User?.Identity?.Name;
            if (lockdownService.IsExemptUser(userName))
            {
                await _next(context);
                return;
            }

            // Block direct API / controller / upload / report endpoints for non-Administrator users while locked
            if (path.StartsWith("/api", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/uploads", StringComparison.OrdinalIgnoreCase)
                || path.StartsWith("/chathub", StringComparison.OrdinalIgnoreCase))
            {
                context.Response.StatusCode = StatusCodes.Status503ServiceUnavailable;
                await context.Response.WriteAsync("System is temporarily locked by Administrator.");
                return;
            }

            await _next(context);
        }
    }
}
