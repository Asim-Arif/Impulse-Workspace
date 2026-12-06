using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Dapper;
using Impulse.Services.Setup;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.IntraOffice
{
    public class ChatMessageDto
    {
        public string Role { get; set; } = "user"; // "user" or "assistant"
        public string Content { get; set; } = "";
        public DateTime Timestamp { get; set; } = DateTime.Now;
    }

    public interface IAiAssistantService
    {
        string GetAiUserId();
        bool IsAiUser(string userId);
        string GetActiveProviderLabel();
        bool IsConfigured();
        Task<string> GenerateResponseAsync(string userMessage, string userId);
        Task<string> GetEnterpriseChatResponseAsync(string userMessage, string userId, List<ChatMessageDto>? history = null);
    }

    public class AiAssistantService : IAiAssistantService
    {
        private const string AiUserId = "IntraBot";
        private readonly IConfiguration _config;
        private readonly IUserPermissionService _permissions;
        private readonly ILogger<AiAssistantService> _logger;
        private readonly string _connectionString;
        private readonly bool _showOrderNoConfig;

        public AiAssistantService(
            IConfiguration config,
            IUserPermissionService permissions,
            ILogger<AiAssistantService> logger)
        {
            _config = config;
            _permissions = permissions;
            _logger = logger;
            _connectionString = config.GetConnectionString("DefaultConnection") ?? string.Empty;
            _showOrderNoConfig = config.GetValue<bool>("AppSettings:ShowOrderNoInProductionOrderList", false);
        }

        public string GetAiUserId() => AiUserId;
        public bool IsAiUser(string userId) => string.Equals(userId, AiUserId, StringComparison.OrdinalIgnoreCase);

        private string GetProvider() => (_config["AiAssistant:Provider"] ?? "Gemini").Trim();

        private string GetApiKey()
        {
            var key = _config["AiAssistant:ApiKey"]?.Trim();
            if (!string.IsNullOrWhiteSpace(key) && !key.StartsWith("YOUR_", StringComparison.OrdinalIgnoreCase))
            {
                return key;
            }
            var provider = GetProvider();
            if (provider.Equals("Gemini", StringComparison.OrdinalIgnoreCase))
            {
                return Environment.GetEnvironmentVariable("GEMINI_API_KEY") ?? string.Empty;
            }
            return Environment.GetEnvironmentVariable("OPENAI_API_KEY") ?? string.Empty;
        }

        private string GetModel()
        {
            var configured = _config["AiAssistant:Model"]?.Trim();
            if (!string.IsNullOrWhiteSpace(configured)) return configured;
            return GetProvider().Equals("Gemini", StringComparison.OrdinalIgnoreCase)
                ? "gemini-3.5-flash-lite"
                : "gpt-4o-mini";
        }

        public bool IsConfigured() => !string.IsNullOrWhiteSpace(GetApiKey());

        public string GetActiveProviderLabel()
        {
            if (!IsConfigured()) return "Not Configured (Add API Key)";
            return $"{GetProvider()} • {GetModel()}";
        }

        public Task<string> GenerateResponseAsync(string userMessage, string userId)
        {
            return GetEnterpriseChatResponseAsync(userMessage, userId, null);
        }

        public async Task<string> GetEnterpriseChatResponseAsync(string userMessage, string userId, List<ChatMessageDto>? history = null)
        {
            var apiKey = GetApiKey();
            if (string.IsNullOrWhiteSpace(apiKey))
            {
                return "AI Assistant is not configured yet.\n\nAdd your API key under `AiAssistant:ApiKey` in `appsettings.json` (supports free Google AI Studio Gemini keys now and OpenAI GPT keys anytime later).";
            }

            // 1. Initialize real user permissions from DB (Zero-Trust server-side enforcement)
            await _permissions.InitializeAsync(string.IsNullOrWhiteSpace(userId) ? null : userId);
            var effectiveUser = string.IsNullOrWhiteSpace(_permissions.CurrentUserName) ? userId : _permissions.CurrentUserName;

            // 2. Gather strictly permission-scoped live ERP data
            var (systemInstruction, permittedSummary) = await BuildPermissionScopedSystemPromptAsync(effectiveUser, userMessage);

            // 3. Call configured AI provider (Gemini or OpenAI-compatible)
            try
            {
                var provider = GetProvider();
                string reply;
                if (provider.Equals("Gemini", StringComparison.OrdinalIgnoreCase))
                {
                    reply = await CallGeminiAsync(apiKey, systemInstruction, userMessage, history);
                }
                else
                {
                    reply = await CallOpenAiCompatibleAsync(apiKey, systemInstruction, userMessage, history);
                }

                if (!string.IsNullOrWhiteSpace(reply))
                {
                    return reply;
                }

                return "I received an empty response from the AI service. Please try again in a moment.";
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "AI Assistant call failed for user {User}", effectiveUser);
                return $"AI service error: {ex.Message}";
            }
        }

        private async Task<(string SystemPrompt, string PermittedModules)> BuildPermissionScopedSystemPromptAsync(string userName, string userMessage)
        {
            bool isAdmin = _permissions.IsAdministrator;
            bool canExport = isAdmin || _permissions.HasModuleAccess("export");
            bool canProduction = isAdmin || _permissions.HasModuleAccess("production");
            bool canPayroll = isAdmin || _permissions.HasModuleAccess("payroll");
            bool canAccounts = isAdmin || _permissions.HasModuleAccess("accounts");
            bool canOffice = isAdmin || _permissions.HasModuleAccess("intraoffice");

            var allowedModules = new List<string>();
            var restrictedModules = new List<string>();

            if (canExport) allowedModules.Add("Export & Orders / Shipments"); else restrictedModules.Add("Export & Orders / Shipments");
            if (canProduction) allowedModules.Add("Production / PPC / Maker POs"); else restrictedModules.Add("Production / PPC / Maker POs");
            if (canPayroll) allowedModules.Add("Payroll / HR / Workforce Attendance"); else restrictedModules.Add("Payroll / HR / Workforce Attendance");
            if (canAccounts) allowedModules.Add("Accounts / Finance / Cheques"); else restrictedModules.Add("Accounts / Finance / Cheques");
            if (canOffice) allowedModules.Add("IntraOffice Tasks & Minute Approvals"); else restrictedModules.Add("IntraOffice Tasks & Minute Approvals");

            var ctx = new StringBuilder();
            string companyName = "Impulse ERP";
            bool hideCustomerName = false;
            bool showOrderNo = _showOrderNoConfig || _permissions.ShowCustomerOrderNo;
            bool restrictByUserCustomers = false;
            List<string>? allowedCustCodes = null;

            if (!string.IsNullOrWhiteSpace(_connectionString))
            {
                try
                {
                    using var db = new SqlConnection(_connectionString);

                    // Company & Privacy Flags
                    try
                    {
                        var comp = await db.QueryFirstOrDefaultAsync<string>("SELECT TOP 1 CompanyName FROM dbo.Company");
                        if (!string.IsNullOrWhiteSpace(comp)) companyName = comp.Trim();

                        var flags = await db.QueryAsync<(string DataName, string DataValue)>(
                            "SELECT DataName, DataValue FROM dbo.GeneralData WHERE DataName IN ('HideCustomerName', 'RestrictByUserCustomers')");
                        foreach (var f in flags)
                        {
                            bool isTrue = string.Equals(f.DataValue?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                       || string.Equals(f.DataValue?.Trim(), "1", StringComparison.Ordinal);
                            if (string.Equals(f.DataName, "HideCustomerName", StringComparison.OrdinalIgnoreCase))
                                hideCustomerName = isTrue;
                            if (string.Equals(f.DataName, "RestrictByUserCustomers", StringComparison.OrdinalIgnoreCase))
                                restrictByUserCustomers = isTrue;
                        }
                    }
                    catch { }

                    // Customer-level scoping for non-admins when RestrictByUserCustomers is enabled
                    if (restrictByUserCustomers && !isAdmin && _permissions.CurrentUserId > 0)
                    {
                        try
                        {
                            var codes = await db.QueryAsync<string>(
                                "SELECT DISTINCT LTRIM(RTRIM(CustCode)) FROM dbo.Users_Customers WHERE UserID = @UserId AND CustCode IS NOT NULL",
                                new { UserId = _permissions.CurrentUserId });
                            allowedCustCodes = codes.Where(c => !string.IsNullOrWhiteSpace(c)).ToList();
                        }
                        catch { allowedCustCodes = new List<string>(); }
                    }

                    // Helper for customer filter
                    bool hasCustomerRestriction = allowedCustCodes != null;
                    bool hasNoAssignedCustomers = hasCustomerRestriction && allowedCustCodes!.Count == 0;

                    // 1. EXPORT & ORDERS / SHIPMENTS (only if permitted)
                    if (canExport)
                    {
                        ctx.AppendLine("## EXPORT ORDERS & SHIPMENTS");
                        if (hasNoAssignedCustomers)
                        {
                            ctx.AppendLine("- No customers are assigned to your user account.");
                        }
                        else
                        {
                            try
                            {
                                var custWhere = hasCustomerRestriction ? " AND LTRIM(RTRIM(CustCode)) IN @CustCodes " : "";
                                var ordStats = await db.QueryFirstOrDefaultAsync<dynamic>($@"
                                    SELECT
                                        COUNT(*) AS OpenOrders,
                                        SUM(CASE WHEN DeliveryDT >= CAST(GETDATE() AS DATE) AND DeliveryDT <= DATEADD(DAY, 7, CAST(GETDATE() AS DATE)) THEN 1 ELSE 0 END) AS DueIn7Days,
                                        SUM(CASE WHEN DeliveryDT >= '2000-01-01' AND DeliveryDT < CAST(GETDATE() AS DATE) THEN 1 ELSE 0 END) AS OverdueOrders,
                                        SUM(CASE WHEN ISNULL(Authorized, 0) = 0 THEN 1 ELSE 0 END) AS PendingAuth
                                    FROM dbo.FCustomerOrders
                                    WHERE OrderNo IN (SELECT OrderNo FROM dbo.VUnshippedOrderList)
                                    {custWhere}", new { CustCodes = allowedCustCodes });

                                if (ordStats != null)
                                {
                                    ctx.AppendLine($"- Open Unshipped Export Orders: {ordStats.OpenOrders ?? 0}");
                                    ctx.AppendLine($"- Due Within Next 7 Days: {ordStats.DueIn7Days ?? 0}");
                                    ctx.AppendLine($"- Overdue Open Orders: {ordStats.OverdueOrders ?? 0}");
                                    ctx.AppendLine($"- Pending Order Authorizations: {ordStats.PendingAuth ?? 0}");
                                }

                                var topOrders = await db.QueryAsync<dynamic>($@"
                                    SELECT TOP 10
                                        OrderNo,
                                        ISNULL(NULLIF(LTRIM(RTRIM(InternalRefNo)), ''), OrderNo) AS InternalRefNo,
                                        LTRIM(RTRIM(CustCode)) AS CustCode,
                                        DeliveryDT,
                                        ISNULL(Authorized, 0) AS Authorized
                                    FROM dbo.FCustomerOrders
                                    WHERE OrderNo IN (SELECT OrderNo FROM dbo.VUnshippedOrderList)
                                      AND DeliveryDT IS NOT NULL AND DeliveryDT >= '2000-01-01'
                                      {custWhere}
                                    ORDER BY DeliveryDT ASC", new { CustCodes = allowedCustCodes });

                                if (topOrders.Any())
                                {
                                    ctx.AppendLine("- Most Urgent / Overdue Open Orders:");
                                    foreach (var o in topOrders)
                                    {
                                        DateTime dt = o.DeliveryDT;
                                        int days = (dt.Date - DateTime.Today).Days;
                                        string refNo = showOrderNo ? (string)(o.OrderNo ?? "") : (string)(o.InternalRefNo ?? o.OrderNo ?? "");
                                        string status = days < 0 ? $"{Math.Abs(days)}d overdue" : $"due in {days}d";
                                        ctx.AppendLine($"  * Ref: {refNo} | CustCode: {o.CustCode} | Delivery: {dt:dd-MMM-yyyy} ({status}) | Authorized: {((bool)(o.Authorized == 1 || o.Authorized == true) ? "Yes" : "Pending")}");
                                    }
                                }

                                // Targeted lookup if user mentioned a specific order/ref/customer token
                                var lookupTokens = ExtractLookupTokens(userMessage);
                                if (lookupTokens.Any())
                                {
                                    var matched = await db.QueryAsync<dynamic>($@"
                                        SELECT TOP 8
                                            OrderNo,
                                            ISNULL(NULLIF(LTRIM(RTRIM(InternalRefNo)), ''), OrderNo) AS InternalRefNo,
                                            LTRIM(RTRIM(CustCode)) AS CustCode,
                                            OrderDT,
                                            DeliveryDT,
                                            ISNULL(Authorized, 0) AS Authorized,
                                            CASE WHEN OrderNo IN (SELECT OrderNo FROM dbo.VUnshippedOrderList) THEN 'Open' ELSE 'Shipped/Closed' END AS ShipStatus
                                        FROM dbo.FCustomerOrders
                                        WHERE (OrderNo LIKE @Pattern OR InternalRefNo LIKE @Pattern OR CustCode LIKE @Pattern)
                                        {custWhere}
                                        ORDER BY OrderDT DESC",
                                        new { Pattern = $"%{lookupTokens[0]}%", CustCodes = allowedCustCodes });

                                    if (matched.Any())
                                    {
                                        ctx.AppendLine($"- Orders Matching '{lookupTokens[0]}':");
                                        foreach (var m in matched)
                                        {
                                            string refNo = showOrderNo ? (string)(m.OrderNo ?? "") : (string)(m.InternalRefNo ?? m.OrderNo ?? "");
                                            DateTime? delDt = m.DeliveryDT;
                                            string delStr = (delDt.HasValue && delDt.Value.Year >= 2000) ? delDt.Value.ToString("dd-MMM-yyyy") : "N/A";
                                            ctx.AppendLine($"  * Ref: {refNo} | CustCode: {m.CustCode} | Status: {m.ShipStatus} | Delivery: {delStr}");
                                        }
                                    }
                                }
                            }
                            catch (Exception ex) { _logger.LogWarning(ex, "AI Export orders query error"); }

                            try
                            {
                                var custWhereShip = hasCustomerRestriction ? " AND LTRIM(RTRIM(CustCode)) IN @CustCodes " : "";
                                var shipStats = await db.QueryFirstOrDefaultAsync<dynamic>($@"
                                    SELECT
                                        SUM(CASE WHEN CAST(DT AS DATE) = DATEADD(DAY, -1, CAST(GETDATE() AS DATE)) THEN 1 ELSE 0 END) AS YestCnt,
                                        ISNULL(SUM(CASE WHEN CAST(DT AS DATE) = DATEADD(DAY, -1, CAST(GETDATE() AS DATE)) THEN TotalAmt ELSE 0 END), 0) AS YestAmt,
                                        SUM(CASE WHEN DT >= DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1) THEN 1 ELSE 0 END) AS MtdCnt,
                                        ISNULL(SUM(CASE WHEN DT >= DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1) THEN TotalAmt ELSE 0 END), 0) AS MtdAmt,
                                        ISNULL(SUM(CASE WHEN DT >= DATEADD(MONTH, -1, DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1))
                                                         AND DT < DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1) THEN TotalAmt ELSE 0 END), 0) AS LastMonthAmt
                                    FROM dbo.VCustomInvoiceList
                                    WHERE DT >= DATEADD(MONTH, -1, DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1))
                                    {custWhereShip}", new { CustCodes = allowedCustCodes });

                                if (shipStats != null)
                                {
                                    ctx.AppendLine($"- Shipped Yesterday: {shipStats.YestCnt ?? 0} invoices (${Convert.ToDecimal(shipStats.YestAmt ?? 0m):N0})");
                                    ctx.AppendLine($"- Shipped Month-to-Date (MTD): {shipStats.MtdCnt ?? 0} invoices (${Convert.ToDecimal(shipStats.MtdAmt ?? 0m):N0})");
                                    ctx.AppendLine($"- Shipped Last Month: ${Convert.ToDecimal(shipStats.LastMonthAmt ?? 0m):N0}");
                                }
                            }
                            catch (Exception ex) { _logger.LogWarning(ex, "AI Shipments query error"); }
                        }
                        ctx.AppendLine();
                    }

                    // 2. PRODUCTION / PPC (only if permitted)
                    if (canProduction)
                    {
                        ctx.AppendLine("## PRODUCTION & MAKER POs");
                        try
                        {
                            int runningLots = await db.QueryFirstOrDefaultAsync<int>("SELECT COUNT(DISTINCT LotNo) FROM dbo.VRunningLots_Simple");
                            int lateMakerPos = await db.QueryFirstOrDefaultAsync<int>(@"
                                SELECT COUNT(*)
                                FROM dbo.VendIssdDetail
                                WHERE ISNULL(IssQty, 0) > ISNULL(RcvdQty, 0)
                                  AND ReturnDT IS NOT NULL
                                  AND ReturnDT >= '2000-01-01'
                                  AND ReturnDT < CAST(GETDATE() AS DATE)");

                            ctx.AppendLine($"- Active Running Production Lots: {runningLots:N0}");
                            ctx.AppendLine($"- Overdue Maker PO Line Items: {lateMakerPos:N0}");

                            var topMakers = await db.QueryAsync<dynamic>(@"
                                SELECT TOP 5
                                    ISNULL(NULLIF(LTRIM(RTRIM(v.Name)), ''), CAST(vi.VendID AS VARCHAR(20))) AS MakerName,
                                    COUNT(*) AS LateCnt
                                FROM dbo.VendIssdDetail vid
                                INNER JOIN dbo.VendIssued vi ON vi.EntryID = vid.RefID
                                LEFT JOIN dbo.Vendors v ON v.VendID = vi.VendID
                                WHERE ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0)
                                  AND vid.ReturnDT IS NOT NULL
                                  AND vid.ReturnDT >= '2000-01-01'
                                  AND vid.ReturnDT < CAST(GETDATE() AS DATE)
                                GROUP BY ISNULL(NULLIF(LTRIM(RTRIM(v.Name)), ''), CAST(vi.VendID AS VARCHAR(20)))
                                ORDER BY COUNT(*) DESC");

                            if (topMakers.Any())
                            {
                                ctx.AppendLine("- Top Makers with Overdue POs:");
                                foreach (var mk in topMakers)
                                {
                                    ctx.AppendLine($"  * {mk.MakerName}: {mk.LateCnt} overdue items");
                                }
                            }
                        }
                        catch (Exception ex) { _logger.LogWarning(ex, "AI Production query error"); }
                        ctx.AppendLine();
                    }

                    // 3. PAYROLL / HR ATTENDANCE (only if permitted)
                    if (canPayroll)
                    {
                        ctx.AppendLine("## WORKFORCE & ATTENDANCE");
                        try
                        {
                            int activeEmps = await db.QueryFirstOrDefaultAsync<int>("SELECT COUNT(*) FROM dbo.Employees WHERE Active = 1");
                            var latestAttDate = await db.QueryFirstOrDefaultAsync<DateTime?>(
                                "SELECT MAX(CAST(DT AS DATE)) FROM dbo.AttendanceSheet WHERE CAST(DT AS DATE) <= CAST(GETDATE() AS DATE)");

                            ctx.AppendLine($"- Active Employees: {activeEmps:N0}");
                            if (latestAttDate.HasValue)
                            {
                                var att = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                                    SELECT
                                        SUM(CASE WHEN UPPER(LTRIM(RTRIM(ISNULL(Attendance, '')))) IN ('P','PRESENT','1','L','LATE','HD') THEN 1 ELSE 0 END) AS PresentCnt,
                                        SUM(CASE WHEN ISNULL(LateHours, 0) > 0 OR UPPER(LTRIM(RTRIM(ISNULL(Attendance, '')))) IN ('L','LATE') THEN 1 ELSE 0 END) AS LateCnt
                                    FROM dbo.AttendanceSheet
                                    WHERE CAST(DT AS DATE) = @AttDate", new { AttDate = latestAttDate.Value });

                                int present = (int)(att?.PresentCnt ?? 0);
                                int late = (int)(att?.LateCnt ?? 0);
                                int absent = Math.Max(0, activeEmps - present);
                                decimal pct = activeEmps > 0 ? Math.Round((decimal)present * 100m / activeEmps, 1) : 0m;
                                ctx.AppendLine($"- Latest Attendance ({latestAttDate.Value:dd-MMM-yyyy}): {present}/{activeEmps} Present ({pct:0.0}%), {absent} Absent, {late} Late");
                            }
                        }
                        catch (Exception ex) { _logger.LogWarning(ex, "AI Attendance query error"); }
                        ctx.AppendLine();
                    }

                    // 4. ACCOUNTS / CHEQUES (only if permitted)
                    if (canAccounts)
                    {
                        ctx.AppendLine("## ACCOUNTS & CHEQUES");
                        try
                        {
                            var chq = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                                SELECT
                                    SUM(CASE WHEN CAST(chequeDate AS DATE) = CAST(GETDATE() AS DATE) THEN 1 ELSE 0 END) AS TodayCnt,
                                    ISNULL(SUM(CASE WHEN CAST(chequeDate AS DATE) = CAST(GETDATE() AS DATE) THEN ISNULL(Amount, 0) ELSE 0 END), 0) AS TodayAmt,
                                    SUM(CASE WHEN CAST(chequeDate AS DATE) BETWEEN CAST(GETDATE() AS DATE) AND DATEADD(DAY, 7, CAST(GETDATE() AS DATE)) THEN 1 ELSE 0 END) AS WeekCnt,
                                    ISNULL(SUM(CASE WHEN CAST(chequeDate AS DATE) BETWEEN CAST(GETDATE() AS DATE) AND DATEADD(DAY, 7, CAST(GETDATE() AS DATE)) THEN ISNULL(Amount, 0) ELSE 0 END), 0) AS WeekAmt
                                FROM dbo.Cheque
                                WHERE CAST(chequeDate AS DATE) BETWEEN CAST(GETDATE() AS DATE) AND DATEADD(DAY, 7, CAST(GETDATE() AS DATE))
                                  AND ISNULL(Posted, 0) = 0 AND ISNULL(Bounced, 0) = 0");

                            if (chq != null)
                            {
                                ctx.AppendLine($"- Cheques Due Today: {chq.TodayCnt ?? 0} (PKR {Convert.ToDecimal(chq.TodayAmt ?? 0m):N0})");
                                ctx.AppendLine($"- Cheques Due Next 7 Days: {chq.WeekCnt ?? 0} (PKR {Convert.ToDecimal(chq.WeekAmt ?? 0m):N0})");
                            }
                        }
                        catch (Exception ex) { _logger.LogWarning(ex, "AI Accounts query error"); }
                        ctx.AppendLine();
                    }

                    // 5. INTRAOFFICE TASKS & MINUTES (scoped strictly to current user unless Admin)
                    if (canOffice)
                    {
                        ctx.AppendLine("## MY TASKS & PENDING APPROVALS");
                        try
                        {
                            var myTasks = await db.QueryAsync<dynamic>(@"
                                SELECT TOP 10 Title, Priority, Status, DueDate
                                FROM dbo.TaskItems
                                WHERE Status IN (0, 1)
                                  AND (AssignedTo = @User OR CreatedBy = @User OR AdditionalAssigneeIds LIKE '%' + @User + '%')
                                ORDER BY CASE WHEN DueDate IS NULL THEN 1 ELSE 0 END, DueDate ASC",
                                new { User = userName });

                            ctx.AppendLine($"- Your Open Tasks ({myTasks.Count()} shown):");
                            foreach (var t in myTasks)
                            {
                                DateTime? dd = t.DueDate;
                                ctx.AppendLine($"  * {t.Title} | Priority: {t.Priority} | Status: {t.Status} | Due: {(dd.HasValue ? dd.Value.ToString("dd-MMM-yyyy") : "No due date")}");
                            }

                            var myMinutes = await db.QueryAsync<dynamic>(@"
                                SELECT TOP 10 Subject, CreatedByUserId, IsUrgent, CreatedAt
                                FROM dbo.MinuteApprovals
                                WHERE ISNULL(Status, '') = 'Pending'
                                  AND (ForwardToUserId = @User OR @IsAdmin = 1)
                                ORDER BY IsUrgent DESC, CreatedAt DESC",
                                new { User = userName, IsAdmin = isAdmin ? 1 : 0 });

                            ctx.AppendLine($"- Pending Minute Approvals ({myMinutes.Count()} shown):");
                            foreach (var m in myMinutes)
                            {
                                string urgentTag = (m.IsUrgent == true || m.IsUrgent == 1) ? " [URGENT]" : "";
                                ctx.AppendLine($"  * {m.Subject}{urgentTag} (from {m.CreatedByUserId})");
                            }
                        }
                        catch (Exception ex) { _logger.LogWarning(ex, "AI IntraOffice query error"); }
                        ctx.AppendLine();
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogWarning(ex, "Could not build live ERP context for AI Assistant.");
                }
            }

            var systemPrompt = new StringBuilder();
            systemPrompt.AppendLine($"You are IntraBot, the official permission-scoped Enterprise AI Assistant for {companyName} (Impulse ERP).");
            systemPrompt.AppendLine($"Current Date/Time: {DateTime.Now:dddd, dd MMM yyyy hh:mm tt}");
            systemPrompt.AppendLine($"Logged-in User: {userName} (Role: {(isAdmin ? "Administrator" : "Standard User")})");
            systemPrompt.AppendLine();
            systemPrompt.AppendLine("STRICT SECURITY & PRIVACY RULES:");
            systemPrompt.AppendLine($"1. Permitted Modules for this user: {(allowedModules.Any() ? string.Join(", ", allowedModules) : "None")}");
            systemPrompt.AppendLine($"2. Restricted Modules for this user: {(restrictedModules.Any() ? string.Join(", ", restrictedModules) : "None")}");
            systemPrompt.AppendLine("3. If the user asks about ANY restricted module, politely decline and state that they do not have permission in Impulse ERP to view that module's data. Never fabricate or guess numbers.");
            if (hideCustomerName)
            {
                systemPrompt.AppendLine("4. CONFIDENTIALITY: Customer Names are hidden for this organization. Always refer to customers strictly by CustCode only.");
            }
            if (!showOrderNo)
            {
                systemPrompt.AppendLine("5. CONFIDENTIALITY: Use InternalRefNo only (never expose customer PO/Order numbers).");
            }
            systemPrompt.AppendLine("6. Be concise, executive-ready, accurate to the numbers below, and format tables/bullets cleanly in Markdown. Respond in the same language the user uses (English or Urdu/Roman Urdu).");
            systemPrompt.AppendLine();
            systemPrompt.AppendLine("=== LIVE PERMISSION-SCOPED ERP SNAPSHOT ===");
            systemPrompt.Append(ctx);

            return (systemPrompt.ToString(), string.Join(", ", allowedModules));
        }

        private static List<string> ExtractLookupTokens(string userMessage)
        {
            if (string.IsNullOrWhiteSpace(userMessage)) return new List<string>();
            // Match order/ref/customer-like codes (e.g. M-165, MED/0008, ORD-123, 2026-45)
            var matches = Regex.Matches(userMessage, @"\b[A-Za-z]{1,6}[-/][A-Za-z0-9]{2,12}\b|\b\d{4,10}\b");
            return matches.Select(m => m.Value.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).Take(2).ToList();
        }

        private async Task<string> CallGeminiAsync(string apiKey, string systemInstruction, string userMessage, List<ChatMessageDto>? history)
        {
            var configuredModel = GetModel();
            var modelsToTry = new List<string> { configuredModel };
            foreach (var fallback in new[] { "gemini-3.5-flash-lite", "gemini-3.8-flash" })
            {
                if (!modelsToTry.Contains(fallback, StringComparer.OrdinalIgnoreCase))
                {
                    modelsToTry.Add(fallback);
                }
            }

            var contents = new List<object>();
            if (history != null && history.Count > 0)
            {
                // Include up to last 10 turns (skip the very last item if it duplicates userMessage)
                var recent = history.TakeLast(10).ToList();
                if (recent.Count > 0 && recent[^1].Role == "user" && recent[^1].Content == userMessage)
                {
                    recent.RemoveAt(recent.Count - 1);
                }
                foreach (var h in recent)
                {
                    contents.Add(new
                    {
                        role = h.Role == "user" ? "user" : "model",
                        parts = new[] { new { text = h.Content } }
                    });
                }
            }
            contents.Add(new
            {
                role = "user",
                parts = new[] { new { text = userMessage } }
            });

            using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(90) };
            var errors = new List<string>();

            foreach (var model in modelsToTry)
            {
                // Disable slow thinking tokens on Gemini 2.5 models for instant 1-2s ERP Q&A
                object generationConfig = model.StartsWith("gemini-2.5", StringComparison.OrdinalIgnoreCase)
                    ? new { temperature = 0.2, maxOutputTokens = 2048, thinkingConfig = new { thinkingBudget = 0 } }
                    : new { temperature = 0.2, maxOutputTokens = 2048 };

                var payload = new
                {
                    systemInstruction = new
                    {
                        parts = new[] { new { text = systemInstruction } }
                    },
                    contents,
                    generationConfig
                };

                var payloadJson = JsonSerializer.Serialize(payload);
                var url = $"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={Uri.EscapeDataString(apiKey)}";

                try
                {
                    using var cts = new System.Threading.CancellationTokenSource(TimeSpan.FromSeconds(45));
                    using var content = new StringContent(payloadJson, Encoding.UTF8, "application/json");
                    using var resp = await http.PostAsync(url, content, cts.Token);
                    var body = await resp.Content.ReadAsStringAsync(cts.Token);

                    if (resp.IsSuccessStatusCode)
                    {
                        using var doc = JsonDocument.Parse(body);
                        if (doc.RootElement.TryGetProperty("candidates", out var candidates) && candidates.GetArrayLength() > 0)
                        {
                            var parts = candidates[0].GetProperty("content").GetProperty("parts");
                            var sb = new StringBuilder();
                            foreach (var p in parts.EnumerateArray())
                            {
                                if (p.TryGetProperty("text", out var t)) sb.Append(t.GetString());
                            }
                            var reply = sb.ToString().Trim();
                            if (!string.IsNullOrWhiteSpace(reply)) return reply;
                        }
                        errors.Add($"{model}: empty response");
                    }
                    else
                    {
                        var errMsg = ExtractApiErrorMessage(body, (int)resp.StatusCode);
                        errors.Add($"{model}: {errMsg}");
                        // Only stop retrying on auth errors (401/403)
                        if ((int)resp.StatusCode == 401 || (int)resp.StatusCode == 403)
                        {
                            break;
                        }
                    }
                }
                catch (OperationCanceledException)
                {
                    errors.Add($"{model}: timed out after 25s");
                }
            }

            throw new InvalidOperationException(string.Join(" | ", errors));
        }

        private async Task<string> CallOpenAiCompatibleAsync(string apiKey, string systemInstruction, string userMessage, List<ChatMessageDto>? history)
        {
            var baseUrl = (_config["AiAssistant:BaseUrl"] ?? "https://api.openai.com/v1").TrimEnd('/');
            var model = GetModel();

            var msgs = new List<object>
            {
                new { role = "system", content = systemInstruction }
            };

            if (history != null && history.Count > 0)
            {
                var recent = history.TakeLast(10).ToList();
                if (recent.Count > 0 && recent[^1].Role == "user" && recent[^1].Content == userMessage)
                {
                    recent.RemoveAt(recent.Count - 1);
                }
                foreach (var h in recent)
                {
                    msgs.Add(new { role = h.Role == "user" ? "user" : "assistant", content = h.Content });
                }
            }
            msgs.Add(new { role = "user", content = userMessage });

            var payload = new
            {
                model,
                messages = msgs,
                temperature = 0.2,
                max_tokens = 2048
            };

            using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(45) };
            using var req = new HttpRequestMessage(HttpMethod.Post, $"{baseUrl}/chat/completions");
            req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
            req.Content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");

            using var resp = await http.SendAsync(req);
            var body = await resp.Content.ReadAsStringAsync();

            if (!resp.IsSuccessStatusCode)
            {
                throw new InvalidOperationException(ExtractApiErrorMessage(body, (int)resp.StatusCode));
            }

            using var doc = JsonDocument.Parse(body);
            return doc.RootElement
                .GetProperty("choices")[0]
                .GetProperty("message")
                .GetProperty("content")
                .GetString()?.Trim() ?? string.Empty;
        }

        private static string ExtractApiErrorMessage(string body, int statusCode)
        {
            try
            {
                using var doc = JsonDocument.Parse(body);
                if (doc.RootElement.TryGetProperty("error", out var err) && err.TryGetProperty("message", out var msg))
                {
                    return $"HTTP {statusCode}: {msg.GetString()}";
                }
            }
            catch { }
            return $"HTTP {statusCode}";
        }
    }
}
