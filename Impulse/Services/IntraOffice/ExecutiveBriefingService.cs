using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Dapper;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.IntraOffice
{
    public class ExecutiveBriefingRecipient
    {
        public string Name { get; set; } = string.Empty;
        public string Phone { get; set; } = string.Empty;
    }

    public class ExecutiveBriefingConfig
    {
        public bool Enabled { get; set; } = false;
        public string SendTime { get; set; } = "08:30";
        public bool SkipSunday { get; set; } = true;
        public bool SendVisualImage { get; set; } = true;
        public decimal MonthlyShipmentTargetUsd { get; set; } = 0;
        public bool IncludeOrders { get; set; } = true;
        public bool IncludeShipments { get; set; } = true;
        public bool IncludeAttendance { get; set; } = true;
        public bool IncludeProduction { get; set; } = true;
        public bool IncludeApprovals { get; set; } = true;
        public bool IncludeCheques { get; set; } = true;
        public List<ExecutiveBriefingRecipient> Recipients { get; set; } = new();
    }

    public class BriefingPriorityOrder
    {
        public string OrderNo { get; set; } = string.Empty;
        public string DisplayOrderNo { get; set; } = string.Empty;
        public string CustCode { get; set; } = string.Empty;
        public DateTime? DeliveryDT { get; set; }
        public int DaysRemaining { get; set; }
    }

    public class ExecutiveBriefingSnapshot
    {
        public string CompanyName { get; set; } = "Impulse ERP";
        public DateTime GeneratedAt { get; set; } = DateTime.Now;
        public bool HideCustomerName { get; set; }
        public bool ShowOrderNo { get; set; }

        // Orders & Shipments
        public int OpenExportOrders { get; set; }
        public int OrdersDueIn7Days { get; set; }
        public int OverdueOrdersCount { get; set; }
        public int PendingOrderAuthorizations { get; set; }
        public int ShippedYesterdayCount { get; set; }
        public decimal ShippedYesterdayAmt { get; set; }
        public int ShippedMtdCount { get; set; }
        public decimal ShippedMtdAmt { get; set; }
        public decimal ShippedLastMonthAmt { get; set; }

        // Workforce Attendance
        public int ActiveEmployees { get; set; }
        public DateTime? AttendanceDate { get; set; }
        public int PresentToday { get; set; }
        public int AbsentToday { get; set; }
        public int LateToday { get; set; }
        public decimal AttendancePct => ActiveEmployees > 0 ? Math.Round((decimal)PresentToday * 100m / ActiveEmployees, 1) : 0m;

        // Production & Makers
        public int RunningLots { get; set; }
        public int LateMakerPOs { get; set; }
        public string TopBottleneckMaker { get; set; } = string.Empty;
        public int TopBottleneckMakerCount { get; set; }

        // Approvals & Tasks
        public int PendingMinutes { get; set; }
        public int OpenTasksCount { get; set; }

        // Cheques Due Today
        public int ChequesDueTodayCount { get; set; }
        public decimal ChequesDueTodayAmt { get; set; }

        // Top Priority Watchlist
        public List<BriefingPriorityOrder> PriorityOrders { get; set; } = new();

        public int HealthScore
        {
            get
            {
                int score = 100;
                if (ActiveEmployees > 0 && AttendancePct < 90m) score -= (int)Math.Min(15, (90m - AttendancePct));
                if (OverdueOrdersCount > 0) score -= Math.Min(20, OverdueOrdersCount * 2);
                if (LateMakerPOs > 10) score -= Math.Min(15, LateMakerPOs / 10);
                if (PendingOrderAuthorizations > 0) score -= Math.Min(10, PendingOrderAuthorizations * 2);
                return Math.Clamp(score, 45, 99);
            }
        }
    }

    public class BriefingSendResult
    {
        public string RecipientName { get; set; } = string.Empty;
        public string Phone { get; set; } = string.Empty;
        public bool Success { get; set; }
        public string Mode { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
    }

    public interface IExecutiveBriefingService
    {
        Task<(ExecutiveBriefingConfig Config, DateTime? LastSentDate)> GetConfigAsync();
        Task SaveConfigAsync(ExecutiveBriefingConfig config, string? updatedBy);
        Task MarkSentTodayAsync();
        Task<ExecutiveBriefingSnapshot> BuildSnapshotAsync();
        string BuildScorecardHtml(ExecutiveBriefingSnapshot s, ExecutiveBriefingConfig cfg);
        string BuildWhatsAppCaption(ExecutiveBriefingSnapshot s, ExecutiveBriefingConfig cfg, string? recipientName = null);
        Task<List<BriefingSendResult>> SendBriefingAsync(List<ExecutiveBriefingRecipient>? overrideRecipients = null);
    }

    public class ExecutiveBriefingService : IExecutiveBriefingService
    {
        private readonly string _connectionString;
        private readonly string _baseAddress;
        private readonly bool _showOrderNo;
        private readonly ILogger<ExecutiveBriefingService> _logger;

        public ExecutiveBriefingService(IConfiguration configuration, ILogger<ExecutiveBriefingService> logger)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection") ?? string.Empty;
            _baseAddress = (configuration["AppSettings:BaseAddress"] ?? string.Empty).TrimEnd('/');
            _showOrderNo = configuration.GetValue<bool>("AppSettings:ShowOrderNoInProductionOrderList", false);
            _logger = logger;
        }

        private SqlConnection CreateConnection() => new SqlConnection(_connectionString);

        private async Task EnsureTableExistsAsync(SqlConnection db)
        {
            const string sql = @"
                IF OBJECT_ID('dbo.ExecutiveBriefingSettings', 'U') IS NULL
                BEGIN
                    CREATE TABLE dbo.ExecutiveBriefingSettings (
                        Id INT NOT NULL PRIMARY KEY,
                        ConfigJson NVARCHAR(MAX) NOT NULL,
                        LastSentDate DATE NULL,
                        UpdatedBy NVARCHAR(100) NULL,
                        UpdatedAt DATETIME NOT NULL DEFAULT GETDATE()
                    );
                END";
            await db.ExecuteAsync(sql);
        }

        public async Task<(ExecutiveBriefingConfig Config, DateTime? LastSentDate)> GetConfigAsync()
        {
            try
            {
                using var db = CreateConnection();
                await EnsureTableExistsAsync(db);
                var row = await db.QueryFirstOrDefaultAsync<dynamic>(
                    "SELECT TOP 1 ConfigJson, LastSentDate FROM dbo.ExecutiveBriefingSettings WHERE Id = 1");

                if (row != null && !string.IsNullOrWhiteSpace((string?)row.ConfigJson))
                {
                    var cfg = JsonSerializer.Deserialize<ExecutiveBriefingConfig>((string)row.ConfigJson)
                              ?? new ExecutiveBriefingConfig();
                    DateTime? lastSent = row.LastSentDate;
                    return (cfg, lastSent);
                }
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Could not load ExecutiveBriefingSettings, returning defaults.");
            }

            return (new ExecutiveBriefingConfig(), null);
        }

        public async Task SaveConfigAsync(ExecutiveBriefingConfig config, string? updatedBy)
        {
            using var db = CreateConnection();
            await EnsureTableExistsAsync(db);

            var json = JsonSerializer.Serialize(config);
            const string sql = @"
                IF EXISTS (SELECT 1 FROM dbo.ExecutiveBriefingSettings WHERE Id = 1)
                    UPDATE dbo.ExecutiveBriefingSettings
                    SET ConfigJson = @ConfigJson, UpdatedBy = @UpdatedBy, UpdatedAt = GETDATE()
                    WHERE Id = 1;
                ELSE
                    INSERT INTO dbo.ExecutiveBriefingSettings (Id, ConfigJson, UpdatedBy, UpdatedAt)
                    VALUES (1, @ConfigJson, @UpdatedBy, GETDATE());";

            await db.ExecuteAsync(sql, new { ConfigJson = json, UpdatedBy = updatedBy });
        }

        public async Task MarkSentTodayAsync()
        {
            try
            {
                using var db = CreateConnection();
                await EnsureTableExistsAsync(db);
                await db.ExecuteAsync("UPDATE dbo.ExecutiveBriefingSettings SET LastSentDate = CAST(GETDATE() AS DATE) WHERE Id = 1");
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Failed to update LastSentDate for ExecutiveBriefingSettings.");
            }
        }

        public async Task<ExecutiveBriefingSnapshot> BuildSnapshotAsync()
        {
            var snap = new ExecutiveBriefingSnapshot
            {
                GeneratedAt = DateTime.Now,
                ShowOrderNo = _showOrderNo
            };

            using var db = CreateConnection();

            // 1. Company Name & Privacy Flags
            try
            {
                var compName = await db.QueryFirstOrDefaultAsync<string>("SELECT TOP 1 CompanyName FROM dbo.Company");
                if (!string.IsNullOrWhiteSpace(compName)) snap.CompanyName = compName.Trim();

                var hideVal = await db.QueryFirstOrDefaultAsync<string>("SELECT TOP 1 DataValue FROM dbo.GeneralData WHERE DataName = 'HideCustomerName'");
                snap.HideCustomerName = string.Equals(hideVal?.Trim(), "True", StringComparison.OrdinalIgnoreCase)
                                     || string.Equals(hideVal?.Trim(), "1", StringComparison.Ordinal);
            }
            catch { }

            // 2. Open Export Orders & Delivery Watchlist
            try
            {
                var ordStats = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                    SELECT
                        COUNT(*) AS OpenOrders,
                        SUM(CASE WHEN DeliveryDT >= CAST(GETDATE() AS DATE) AND DeliveryDT <= DATEADD(DAY, 7, CAST(GETDATE() AS DATE)) THEN 1 ELSE 0 END) AS DueIn7Days,
                        SUM(CASE WHEN DeliveryDT >= '2000-01-01' AND DeliveryDT < CAST(GETDATE() AS DATE) THEN 1 ELSE 0 END) AS OverdueOrders,
                        SUM(CASE WHEN ISNULL(Authorized, 0) = 0 THEN 1 ELSE 0 END) AS PendingAuth
                    FROM dbo.FCustomerOrders
                    WHERE OrderNo IN (SELECT OrderNo FROM dbo.VUnshippedOrderList)");

                if (ordStats != null)
                {
                    snap.OpenExportOrders = (int)(ordStats.OpenOrders ?? 0);
                    snap.OrdersDueIn7Days = (int)(ordStats.DueIn7Days ?? 0);
                    snap.OverdueOrdersCount = (int)(ordStats.OverdueOrders ?? 0);
                    snap.PendingOrderAuthorizations = (int)(ordStats.PendingAuth ?? 0);
                }

                var priorityRows = await db.QueryAsync<dynamic>(@"
                    SELECT TOP 4
                        OrderNo,
                        ISNULL(NULLIF(LTRIM(RTRIM(InternalRefNo)), ''), OrderNo) AS InternalRefNo,
                        CustCode,
                        DeliveryDT
                    FROM dbo.FCustomerOrders
                    WHERE OrderNo IN (SELECT OrderNo FROM dbo.VUnshippedOrderList)
                      AND DeliveryDT IS NOT NULL
                      AND DeliveryDT >= '2000-01-01'
                    ORDER BY DeliveryDT ASC");

                foreach (var r in priorityRows)
                {
                    DateTime? delDt = r.DeliveryDT;
                    string ordNo = (string)(r.OrderNo ?? "");
                    string intRef = (string)(r.InternalRefNo ?? ordNo);
                    snap.PriorityOrders.Add(new BriefingPriorityOrder
                    {
                        OrderNo = ordNo,
                        DisplayOrderNo = _showOrderNo ? ordNo : intRef,
                        CustCode = ((string)(r.CustCode ?? "")).Trim(),
                        DeliveryDT = delDt,
                        DaysRemaining = delDt.HasValue ? (delDt.Value.Date - DateTime.Today).Days : 0
                    });
                }
            }
            catch (Exception ex) { _logger.LogWarning(ex, "Briefing orders query failed."); }

            // 3. Shipments (Yesterday, Month-to-Date, Last Month)
            try
            {
                var shipStats = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                    SELECT
                        SUM(CASE WHEN CAST(DT AS DATE) = DATEADD(DAY, -1, CAST(GETDATE() AS DATE)) THEN 1 ELSE 0 END) AS YestCnt,
                        ISNULL(SUM(CASE WHEN CAST(DT AS DATE) = DATEADD(DAY, -1, CAST(GETDATE() AS DATE)) THEN TotalAmt ELSE 0 END), 0) AS YestAmt,
                        SUM(CASE WHEN DT >= DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1) THEN 1 ELSE 0 END) AS MtdCnt,
                        ISNULL(SUM(CASE WHEN DT >= DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1) THEN TotalAmt ELSE 0 END), 0) AS MtdAmt,
                        ISNULL(SUM(CASE WHEN DT >= DATEADD(MONTH, -1, DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1))
                                         AND DT < DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1) THEN TotalAmt ELSE 0 END), 0) AS LastMonthAmt
                    FROM dbo.VCustomInvoiceList
                    WHERE DT >= DATEADD(MONTH, -1, DATEFROMPARTS(YEAR(GETDATE()), MONTH(GETDATE()), 1))");

                if (shipStats != null)
                {
                    snap.ShippedYesterdayCount = (int)(shipStats.YestCnt ?? 0);
                    snap.ShippedYesterdayAmt = Convert.ToDecimal(shipStats.YestAmt ?? 0m);
                    snap.ShippedMtdCount = (int)(shipStats.MtdCnt ?? 0);
                    snap.ShippedMtdAmt = Convert.ToDecimal(shipStats.MtdAmt ?? 0m);
                    snap.ShippedLastMonthAmt = Convert.ToDecimal(shipStats.LastMonthAmt ?? 0m);
                }
            }
            catch (Exception ex) { _logger.LogWarning(ex, "Briefing shipments query failed."); }

            // 4. Workforce Attendance (today or most recent attendance date)
            try
            {
                snap.ActiveEmployees = await db.QueryFirstOrDefaultAsync<int>("SELECT COUNT(*) FROM dbo.Employees WHERE Active = 1");

                var latestAttDate = await db.QueryFirstOrDefaultAsync<DateTime?>(
                    "SELECT MAX(CAST(DT AS DATE)) FROM dbo.AttendanceSheet WHERE CAST(DT AS DATE) <= CAST(GETDATE() AS DATE)");
                snap.AttendanceDate = latestAttDate;

                if (latestAttDate.HasValue)
                {
                    var att = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                        SELECT
                            SUM(CASE WHEN UPPER(LTRIM(RTRIM(ISNULL(Attendance, '')))) IN ('P','PRESENT','1','L','LATE','HD') THEN 1 ELSE 0 END) AS PresentCnt,
                            SUM(CASE WHEN ISNULL(LateHours, 0) > 0 OR UPPER(LTRIM(RTRIM(ISNULL(Attendance, '')))) IN ('L','LATE') THEN 1 ELSE 0 END) AS LateCnt
                        FROM dbo.AttendanceSheet
                        WHERE CAST(DT AS DATE) = @AttDate", new { AttDate = latestAttDate.Value });

                    if (att != null)
                    {
                        snap.PresentToday = (int)(att.PresentCnt ?? 0);
                        snap.LateToday = (int)(att.LateCnt ?? 0);
                        snap.AbsentToday = Math.Max(0, snap.ActiveEmployees - snap.PresentToday);
                    }
                }
            }
            catch (Exception ex) { _logger.LogWarning(ex, "Briefing attendance query failed."); }

            // 5. Production WIP & Late Maker POs
            try
            {
                snap.RunningLots = await db.QueryFirstOrDefaultAsync<int>("SELECT COUNT(DISTINCT LotNo) FROM dbo.VRunningLots_Simple");
                snap.LateMakerPOs = await db.QueryFirstOrDefaultAsync<int>(
                    "SELECT COUNT(*) FROM dbo.VendIssdDetail WHERE ISNULL(IssQty, 0) > ISNULL(RcvdQty, 0) AND ReturnDT < CAST(GETDATE() AS DATE)");

                var topMaker = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                    SELECT TOP 1 ISNULL(v.Name, CAST(vi.VendID AS VARCHAR(20))) AS MakerName, COUNT(*) AS Cnt
                    FROM dbo.VendIssdDetail vid
                    INNER JOIN dbo.VendIssued vi ON vi.EntryID = vid.RefID
                    LEFT JOIN dbo.Vendors v ON v.VendID = vi.VendID
                    WHERE ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0) AND vid.ReturnDT < CAST(GETDATE() AS DATE)
                    GROUP BY ISNULL(v.Name, CAST(vi.VendID AS VARCHAR(20)))
                    ORDER BY COUNT(*) DESC");

                if (topMaker != null)
                {
                    snap.TopBottleneckMaker = ((string)(topMaker.MakerName ?? "")).Trim();
                    snap.TopBottleneckMakerCount = (int)(topMaker.Cnt ?? 0);
                }
            }
            catch (Exception ex) { _logger.LogWarning(ex, "Briefing production query failed."); }

            // 6. Pending Approvals (Minutes & Open Tasks)
            try
            {
                snap.PendingMinutes = await db.QueryFirstOrDefaultAsync<int>(
                    "SELECT COUNT(*) FROM dbo.MinuteApprovals WHERE Status = 'Pending'");
                snap.OpenTasksCount = await db.QueryFirstOrDefaultAsync<int>(
                    "SELECT COUNT(*) FROM dbo.TaskItems WHERE Status IN (0, 1)");
            }
            catch { }

            // 7. Cheques Due Today
            try
            {
                var chq = await db.QueryFirstOrDefaultAsync<dynamic>(@"
                    SELECT COUNT(*) AS Cnt, ISNULL(SUM(Amount), 0) AS Amt
                    FROM dbo.Cheque
                    WHERE CAST(chequeDate AS DATE) = CAST(GETDATE() AS DATE)
                      AND ISNULL(Posted, 0) = 0 AND ISNULL(Bounced, 0) = 0");
                if (chq != null)
                {
                    snap.ChequesDueTodayCount = (int)(chq.Cnt ?? 0);
                    snap.ChequesDueTodayAmt = Convert.ToDecimal(chq.Amt ?? 0m);
                }
            }
            catch { }

            return snap;
        }

        public string BuildScorecardHtml(ExecutiveBriefingSnapshot s, ExecutiveBriefingConfig cfg)
        {
            string Enc(string? v) => WebUtility.HtmlEncode(v ?? string.Empty);

            decimal target = cfg.MonthlyShipmentTargetUsd > 0
                ? cfg.MonthlyShipmentTargetUsd
                : (s.ShippedLastMonthAmt > 0 ? s.ShippedLastMonthAmt : Math.Max(s.ShippedMtdAmt, 1m));
            int pct = (int)Math.Clamp(Math.Round(s.ShippedMtdAmt * 100m / target), 0, 100);
            string targetLabel = cfg.MonthlyShipmentTargetUsd > 0 ? "Monthly Shipment Target" : "MTD vs Last Month Shipments";

            string attLabel = s.AttendanceDate.HasValue
                ? (s.AttendanceDate.Value.Date == DateTime.Today ? "Today's Workforce" : $"Workforce ({s.AttendanceDate.Value:dd MMM})")
                : "Active Workforce";

            var sb = new StringBuilder();
            sb.Append(@"<!DOCTYPE html><html><head><meta charset='utf-8' /><style>
                * { box-sizing: border-box; margin: 0; padding: 0; }
                body { font-family: 'Segoe UI', Calibri, Arial, sans-serif; background: #070d1f; padding: 18px; width: 760px; }
                .card { background: linear-gradient(135deg, #0b132b 0%, #1c2541 55%, #113946 100%); border-radius: 22px; padding: 26px; color: #f8fafc; border: 1px solid rgba(255,255,255,0.12); box-shadow: 0 20px 50px rgba(0,0,0,0.45); }
                .top { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 20px; }
                .eyebrow { font-size: 11px; letter-spacing: 1.6px; text-transform: uppercase; color: #fcd34d; font-weight: 700; margin-bottom: 4px; }
                .company { font-size: 26px; font-weight: 800; color: #ffffff; line-height: 1.15; }
                .date { font-size: 13px; color: #cbd5e1; margin-top: 4px; }
                .health { background: rgba(16,185,129,0.18); border: 1px solid rgba(52,211,153,0.45); color: #6ee7b7; padding: 8px 14px; border-radius: 12px; font-size: 13px; font-weight: 800; text-align: center; }
                .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-bottom: 18px; }
                .kpi { background: rgba(255,255,255,0.08); border: 1px solid rgba(255,255,255,0.12); border-radius: 14px; padding: 16px; }
                .kpi-label { font-size: 12px; color: #cbd5e1; font-weight: 600; text-transform: uppercase; letter-spacing: 0.6px; }
                .kpi-val { font-size: 26px; font-weight: 800; margin: 6px 0 4px 0; }
                .kpi-sub { font-size: 12px; color: #e2e8f0; }
                .c-emerald { color: #6ee7b7; }
                .c-sky { color: #7dd3fc; }
                .c-amber { color: #fcd34d; }
                .c-rose { color: #fda4af; }
                .progress-box { background: rgba(0,0,0,0.28); border-radius: 14px; padding: 14px 16px; margin-bottom: 16px; border: 1px solid rgba(255,255,255,0.08); }
                .progress-row { display: flex; justify-content: space-between; font-size: 13px; margin-bottom: 8px; }
                .bar-bg { width: 100%; height: 10px; background: rgba(255,255,255,0.14); border-radius: 99px; overflow: hidden; }
                .bar-fill { height: 100%; background: linear-gradient(90deg, #34d399, #2dd4bf, #fbbf24); border-radius: 99px; }
                .alert-bar { display: flex; justify-content: space-between; align-items: center; background: rgba(244,63,94,0.18); border: 1px solid rgba(251,113,133,0.4); border-radius: 12px; padding: 12px 16px; font-size: 13px; }
                .footer { display: flex; justify-content: space-between; margin-top: 16px; font-size: 11px; color: #94a3b8; }
            </style></head><body><div class='card'>");

            sb.Append($@"
                <div class='top'>
                    <div>
                        <div class='eyebrow'>Morning Executive Pulse</div>
                        <div class='company'>{Enc(s.CompanyName)}</div>
                        <div class='date'>{s.GeneratedAt:dddd, dd MMM yyyy • hh:mm tt}</div>
                    </div>
                    <div class='health'>HEALTH {s.HealthScore}%</div>
                </div>
                <div class='grid'>");

            if (cfg.IncludeOrders)
            {
                sb.Append($@"
                    <div class='kpi'>
                        <div class='kpi-label'>Open Export Orders</div>
                        <div class='kpi-val c-sky'>{s.OpenExportOrders:N0} Orders</div>
                        <div class='kpi-sub c-amber'>{s.OrdersDueIn7Days:N0} due in 7d • {s.OverdueOrdersCount:N0} past due</div>
                    </div>");
            }

            if (cfg.IncludeShipments)
            {
                sb.Append($@"
                    <div class='kpi'>
                        <div class='kpi-label'>Shipments (MTD)</div>
                        <div class='kpi-val c-emerald'>${s.ShippedMtdAmt:N0}</div>
                        <div class='kpi-sub'>{s.ShippedMtdCount:N0} Invoices • Yest: ${s.ShippedYesterdayAmt:N0}</div>
                    </div>");
            }

            if (cfg.IncludeAttendance)
            {
                sb.Append($@"
                    <div class='kpi'>
                        <div class='kpi-label'>{Enc(attLabel)}</div>
                        <div class='kpi-val'>{s.PresentToday:N0} / {s.ActiveEmployees:N0}</div>
                        <div class='kpi-sub c-emerald'>{s.AttendancePct:0.0}% Present • {s.AbsentToday:N0} Absent • {s.LateToday:N0} Late</div>
                    </div>");
            }

            if (cfg.IncludeProduction)
            {
                sb.Append($@"
                    <div class='kpi'>
                        <div class='kpi-label'>Production WIP</div>
                        <div class='kpi-val c-amber'>{s.RunningLots:N0} Lots</div>
                        <div class='kpi-sub c-rose'>{s.LateMakerPOs:N0} Overdue Maker POs</div>
                    </div>");
            }

            sb.Append("</div>");

            if (cfg.IncludeShipments)
            {
                sb.Append($@"
                    <div class='progress-box'>
                        <div class='progress-row'>
                            <span style='color:#cbd5e1;font-weight:600;'>{Enc(targetLabel)}</span>
                            <span style='color:#fcd34d;font-weight:800;'>${s.ShippedMtdAmt:N0} / ${target:N0} ({pct}%)</span>
                        </div>
                        <div class='bar-bg'><div class='bar-fill' style='width:{pct}%;'></div></div>
                    </div>");
            }

            if (cfg.IncludeApprovals || cfg.IncludeCheques)
            {
                var badges = new List<string>();
                if (cfg.IncludeApprovals)
                {
                    badges.Add($"{s.PendingOrderAuthorizations} Orders");
                    badges.Add($"{s.PendingMinutes} Minutes");
                    badges.Add($"{s.OpenTasksCount} Tasks");
                }
                if (cfg.IncludeCheques && s.ChequesDueTodayCount > 0)
                {
                    badges.Add($"{s.ChequesDueTodayCount} Cheques Due");
                }

                sb.Append($@"
                    <div class='alert-bar'>
                        <span style='color:#fecdd3;font-weight:700;'>ATTENTION &amp; APPROVALS</span>
                        <span style='color:#ffffff;font-weight:800;'>{Enc(string.Join(" • ", badges))}</span>
                    </div>");
            }

            sb.Append(@"
                <div class='footer'>
                    <span>IMPULSE ERP • AUTOMATED EXECUTIVE BRIEFING</span>
                    <span>CONFIDENTIAL — DIRECTORS ONLY</span>
                </div>
            </div></body></html>");

            return sb.ToString();
        }

        private string GetClickableBaseAddress()
        {
            if (string.IsNullOrWhiteSpace(_baseAddress)) return string.Empty;
            var baseAddress = _baseAddress.TrimEnd('/');
            if (Uri.TryCreate(baseAddress, UriKind.Absolute, out var parsedUri) &&
                IPAddress.TryParse(parsedUri.Host, out var ipHost) &&
                ipHost.AddressFamily == AddressFamily.InterNetwork &&
                !IPAddress.IsLoopback(ipHost))
            {
                var builder = new UriBuilder(parsedUri)
                {
                    Host = $"{parsedUri.Host}.sslip.io"
                };
                baseAddress = builder.Uri.ToString().TrimEnd('/');
            }
            return baseAddress;
        }

        private string BuildVisualImageCaption(ExecutiveBriefingSnapshot s, string? recipientName = null)
        {
            var sb = new StringBuilder();
            var greeting = string.IsNullOrWhiteSpace(recipientName)
                ? $"*Good Morning — {s.CompanyName}*"
                : $"*Good Morning, {recipientName.Trim()}*";
            sb.AppendLine(greeting);

            var clickableBase = GetClickableBaseAddress();
            if (!string.IsNullOrWhiteSpace(clickableBase))
            {
                sb.AppendLine();
                sb.AppendLine($"Open Live Executive Pulse:\n{clickableBase}/office/executive-briefing");
            }

            return sb.ToString().Trim();
        }

        public string BuildWhatsAppCaption(ExecutiveBriefingSnapshot s, ExecutiveBriefingConfig cfg, string? recipientName = null)
        {
            var sb = new StringBuilder();
            var greeting = string.IsNullOrWhiteSpace(recipientName)
                ? $"*Good Morning — {s.CompanyName}*"
                : $"*Good Morning, {recipientName.Trim()}*";

            sb.AppendLine(greeting);
            sb.AppendLine($"_{s.GeneratedAt:dddd, dd MMM yyyy • hh:mm tt}_");
            sb.AppendLine();

            if (cfg.IncludeShipments)
            {
                sb.AppendLine($"• *Shipped MTD:* ${s.ShippedMtdAmt:N0} ({s.ShippedMtdCount} inv) | Yesterday: ${s.ShippedYesterdayAmt:N0}");
            }
            if (cfg.IncludeOrders)
            {
                sb.AppendLine($"• *Open Orders:* {s.OpenExportOrders:N0} ({s.OrdersDueIn7Days} due in 7d, {s.OverdueOrdersCount} past due)");
            }
            if (cfg.IncludeAttendance)
            {
                sb.AppendLine($"• *Workforce:* {s.PresentToday}/{s.ActiveEmployees} Present ({s.AttendancePct:0.0}%) | {s.AbsentToday} Absent");
            }
            if (cfg.IncludeProduction)
            {
                var makerPart = !string.IsNullOrWhiteSpace(s.TopBottleneckMaker)
                    ? $" | Top Late Maker: {s.TopBottleneckMaker} ({s.TopBottleneckMakerCount})"
                    : string.Empty;
                sb.AppendLine($"• *Production:* {s.RunningLots:N0} Running Lots | {s.LateMakerPOs:N0} Overdue Maker POs{makerPart}");
            }
            if (cfg.IncludeApprovals)
            {
                sb.AppendLine($"• *Pending Approvals:* {s.PendingOrderAuthorizations} Orders, {s.PendingMinutes} Minutes, {s.OpenTasksCount} Open Tasks");
            }
            if (cfg.IncludeCheques && s.ChequesDueTodayCount > 0)
            {
                sb.AppendLine($"• *Cheques Due Today:* {s.ChequesDueTodayCount} (PKR {s.ChequesDueTodayAmt:N0})");
            }

            if (s.PriorityOrders.Any())
            {
                var top = s.PriorityOrders.First();
                var dueText = top.DaysRemaining < 0 ? $"{Math.Abs(top.DaysRemaining)}d overdue" : $"due in {top.DaysRemaining}d";
                sb.AppendLine($"• *Priority Watch:* Order #{top.DisplayOrderNo} ({top.CustCode}) — {dueText}");
            }

            var clickableBase = GetClickableBaseAddress();
            if (!string.IsNullOrWhiteSpace(clickableBase))
            {
                sb.AppendLine();
                sb.AppendLine($"Open Live Executive Pulse:\n{clickableBase}/office/executive-briefing");
            }

            return sb.ToString().Trim();
        }

        public async Task<List<BriefingSendResult>> SendBriefingAsync(List<ExecutiveBriefingRecipient>? overrideRecipients = null)
        {
            var results = new List<BriefingSendResult>();
            var (cfg, _) = await GetConfigAsync();
            var targets = (overrideRecipients ?? cfg.Recipients ?? new List<ExecutiveBriefingRecipient>())
                .Where(r => !string.IsNullOrWhiteSpace(r.Phone))
                .ToList();

            if (!targets.Any())
            {
                return results;
            }

            var snapshot = await BuildSnapshotAsync();
            var html = cfg.SendVisualImage ? BuildScorecardHtml(snapshot, cfg) : null;

            using var handler = new HttpClientHandler { UseProxy = false };
            using var http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(30) };

            foreach (var r in targets)
            {
                var fullText = BuildWhatsAppCaption(snapshot, cfg, r.Name);
                var imageCaption = BuildVisualImageCaption(snapshot, r.Name);
                try
                {
                    object payload = cfg.SendVisualImage
                        ? new { phoneNumber = r.Phone.Trim(), html, caption = imageCaption, fallbackText = fullText, width = 760 }
                        : new { phoneNumber = r.Phone.Trim(), message = fullText };

                    var endpoint = cfg.SendVisualImage
                        ? "http://127.0.0.1:3001/send-html-card"
                        : "http://127.0.0.1:3001/send";

                    var json = JsonSerializer.Serialize(payload);
                    using var content = new StringContent(json, Encoding.UTF8, "application/json");
                    using var resp = await http.PostAsync(endpoint, content);
                    var body = await resp.Content.ReadAsStringAsync();

                    if (resp.IsSuccessStatusCode)
                    {
                        results.Add(new BriefingSendResult
                        {
                            RecipientName = r.Name,
                            Phone = r.Phone,
                            Success = true,
                            Mode = cfg.SendVisualImage ? "Visual Card + Caption" : "Text",
                            Message = "Sent successfully"
                        });
                    }
                    else
                    {
                        results.Add(new BriefingSendResult
                        {
                            RecipientName = r.Name,
                            Phone = r.Phone,
                            Success = false,
                            Message = $"Gateway error ({(int)resp.StatusCode}): {body}"
                        });
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Failed to send Executive Briefing to {Phone}", r.Phone);
                    results.Add(new BriefingSendResult
                    {
                        RecipientName = r.Name,
                        Phone = r.Phone,
                        Success = false,
                        Message = ex.Message
                    });
                }
            }

            return results;
        }
    }
}
