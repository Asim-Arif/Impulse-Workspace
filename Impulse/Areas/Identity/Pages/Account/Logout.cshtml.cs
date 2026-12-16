using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authorization;

[AllowAnonymous]
[IgnoreAntiforgeryToken]
public class LogoutModel : PageModel
{
    private readonly SignInManager<IdentityUser> _signInManager;
    private readonly ILogger<LogoutModel> _logger;
    private readonly Impulse.Services.Security.IUserLoginHistoryService _loginHistory;
    public string ReturnUrl { get; set; }
    public LogoutModel(
        SignInManager<IdentityUser> signInManager,
        ILogger<LogoutModel> logger,
        Impulse.Services.Security.IUserLoginHistoryService loginHistory)
    {
        _signInManager = signInManager;
        _logger = logger;
        _loginHistory = loginHistory;
    }
    public async Task<IActionResult> OnGetAsync(string? returnUrl = null, string? reason = null)
    {
        var sessionToken = User?.FindFirst("LoginSessionToken")?.Value;
        var userName = User?.Identity?.Name;
        var logoutReason = string.Equals(reason, "IdleTimeout", StringComparison.OrdinalIgnoreCase)
            ? "IdleTimeout"
            : "Manual";
        await _loginHistory.LogLogoutAsync(sessionToken, userName, logoutReason);

        await HttpContext.SignOutAsync(IdentityConstants.ApplicationScheme);
        await HttpContext.SignOutAsync(CookieAuthenticationDefaults.AuthenticationScheme);
        _logger.LogInformation("User signed out ({Reason}).", logoutReason);
        if (!string.IsNullOrEmpty(returnUrl))
        {
            return LocalRedirect(returnUrl);
        }
        if (logoutReason == "IdleTimeout")
        {
            return RedirectToPage("Login");
        }
        return Page();
    }
    public async Task<IActionResult> OnPostAsync(string? returnUrl = null)
    {
        var sessionToken = User?.FindFirst("LoginSessionToken")?.Value;
        var userName = User?.Identity?.Name;
        await _loginHistory.LogLogoutAsync(sessionToken, userName, "Manual");

        await HttpContext.SignOutAsync(IdentityConstants.ApplicationScheme);
        await HttpContext.SignOutAsync(CookieAuthenticationDefaults.AuthenticationScheme);
        _logger.LogInformation("User signed out.");
        return RedirectToPage("Login");
    }
}
