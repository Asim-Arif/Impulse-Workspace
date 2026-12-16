using Dapper;
using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.ViewModels.Setup;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Setup
{
    public class ScheduledWhatsAppAlertDataAccess : IScheduledWhatsAppAlertDataAccess
    {
        private readonly string _connectionString;

        public ScheduledWhatsAppAlertDataAccess(IConfiguration config)
        {
            _connectionString = config.GetConnectionString("DefaultConnection") ?? string.Empty;
        }

        public async Task<List<ScheduledWhatsAppAlertConfig>> GetAllConfigsAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                SELECT AlertID, AlertKey, AlertName, Category, ISNULL(Description, '') AS Description,
                       DeliveryFormat, ISNULL(DeliveryChannel, 'WhatsApp') AS DeliveryChannel,
                       ScheduleTime, SkipSunday, SkipIfEmpty, Enabled,
                       ISNULL(Recipients, '') AS Recipients, ISNULL(EmailRecipients, '') AS EmailRecipients,
                       LastSentDate, LastRunAt, LastStatus, DisplayOrder
                FROM dbo.ScheduledWhatsAppAlerts
                ORDER BY DisplayOrder, AlertID;";
            return (await db.QueryAsync<ScheduledWhatsAppAlertConfig>(sql)).AsList();
        }

        public async Task<ScheduledWhatsAppAlertConfig?> GetConfigByKeyAsync(string alertKey)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                SELECT TOP (1) AlertID, AlertKey, AlertName, Category, ISNULL(Description, '') AS Description,
                       DeliveryFormat, ISNULL(DeliveryChannel, 'WhatsApp') AS DeliveryChannel,
                       ScheduleTime, SkipSunday, SkipIfEmpty, Enabled,
                       ISNULL(Recipients, '') AS Recipients, ISNULL(EmailRecipients, '') AS EmailRecipients,
                       LastSentDate, LastRunAt, LastStatus, DisplayOrder
                FROM dbo.ScheduledWhatsAppAlerts
                WHERE AlertKey = @AlertKey;";
            return await db.QueryFirstOrDefaultAsync<ScheduledWhatsAppAlertConfig>(sql, new { AlertKey = alertKey });
        }

        public async Task UpdateConfigAsync(ScheduledWhatsAppAlertConfig config)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                UPDATE dbo.ScheduledWhatsAppAlerts
                SET DeliveryChannel = @DeliveryChannel,
                    ScheduleTime    = @ScheduleTime,
                    SkipSunday      = @SkipSunday,
                    SkipIfEmpty     = @SkipIfEmpty,
                    Enabled         = @Enabled,
                    Recipients      = @Recipients,
                    EmailRecipients = @EmailRecipients
                WHERE AlertKey = @AlertKey;";
            await db.ExecuteAsync(sql, new
            {
                config.AlertKey,
                DeliveryChannel = string.IsNullOrWhiteSpace(config.DeliveryChannel) ? "WhatsApp" : config.DeliveryChannel.Trim(),
                ScheduleTime = (config.ScheduleTime ?? "18:00").Trim(),
                config.SkipSunday,
                config.SkipIfEmpty,
                config.Enabled,
                Recipients = config.Recipients ?? string.Empty,
                EmailRecipients = config.EmailRecipients ?? string.Empty
            });
        }

        public async Task MarkRunStatusAsync(string alertKey, DateTime? lastSentDate, string statusMessage)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                UPDATE dbo.ScheduledWhatsAppAlerts
                SET LastSentDate = ISNULL(@LastSentDate, LastSentDate),
                    LastRunAt    = GETDATE(),
                    LastStatus   = LEFT(@LastStatus, 400)
                WHERE AlertKey = @AlertKey;";
            await db.ExecuteAsync(sql, new
            {
                AlertKey = alertKey,
                LastSentDate = lastSentDate?.Date,
                LastStatus = statusMessage ?? string.Empty
            });
        }

        public async Task LogRunAsync(ScheduledWhatsAppAlertLogEntry entry)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                INSERT INTO dbo.ScheduledWhatsAppAlertLog
                    (AlertKey, RunAt, TriggeredBy, RecipientsCount, SuccessCount, Status, Details)
                VALUES
                    (@AlertKey, GETDATE(), @TriggeredBy, @RecipientsCount, @SuccessCount, @Status, LEFT(@Details, 1000));";
            await db.ExecuteAsync(sql, entry);
        }

        public async Task<List<ScheduledWhatsAppAlertLogEntry>> GetRecentLogsAsync(int top = 50)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            string sql = $@"
                SELECT TOP ({Math.Clamp(top, 1, 200)})
                    LogID, AlertKey, RunAt, TriggeredBy, RecipientsCount, SuccessCount, Status, Details
                FROM dbo.ScheduledWhatsAppAlertLog
                ORDER BY LogID DESC;";
            return (await db.QueryAsync<ScheduledWhatsAppAlertLogEntry>(sql)).AsList();
        }

        public async Task<string> GetCompanyNameAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            try
            {
                var name = await db.ExecuteScalarAsync<string>("SELECT TOP (1) CompanyName FROM dbo.CompanyInfo");
                return string.IsNullOrWhiteSpace(name) ? "Impulse ERP" : name.Trim();
            }
            catch
            {
                return "Impulse ERP";
            }
        }

        public async Task<AlertSmtpConfig?> GetActiveSmtpConfigAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            try
            {
                const string sql = @"
                    SELECT TOP (1)
                        ISNULL(SmtpServer, '') AS SmtpServer,
                        ISNULL(SmtpPort, 587) AS SmtpPort,
                        ISNULL(SenderEmail, '') AS SenderEmail,
                        ISNULL(SenderName, '') AS SenderName,
                        ISNULL(Username, '') AS Username,
                        ISNULL(EncryptedPassword, '') AS EncryptedPassword,
                        ISNULL(EnableSsl, 1) AS EnableSsl
                    FROM dbo.EmailConfigurations
                    WHERE ISNULL(IsActive, 0) = 1
                    ORDER BY Id DESC;";
                var cfg = await db.QueryFirstOrDefaultAsync<AlertSmtpConfig>(sql);
                if (cfg != null && !string.IsNullOrWhiteSpace(cfg.SmtpServer) && !string.IsNullOrWhiteSpace(cfg.SenderEmail))
                {
                    return cfg;
                }
            }
            catch { }

            // Fallback to legacy GeneralData auto-alerts SMTP keys
            try
            {
                var dict = (await db.QueryAsync<(string DataName, string DataValue)>(@"
                    SELECT DataName, ISNULL(DataValue, '') AS DataValue
                    FROM dbo.GeneralData
                    WHERE DataName IN (
                        'SMTP_Server_Address_Auto_Alerts',
                        'SMTP_Server_Port_No_Auto_Alerts',
                        'SMTP_Server_Send_User_Name_Auto_Alerts',
                        'SMTP_Server_Send_Password_Auto_Alerts'
                    )")).ToDictionary(x => x.DataName, x => x.DataValue, StringComparer.OrdinalIgnoreCase);

                if (dict.TryGetValue("SMTP_Server_Address_Auto_Alerts", out var server) && !string.IsNullOrWhiteSpace(server))
                {
                    int.TryParse(dict.GetValueOrDefault("SMTP_Server_Port_No_Auto_Alerts", "587"), out int port);
                    var user = dict.GetValueOrDefault("SMTP_Server_Send_User_Name_Auto_Alerts", string.Empty);
                    var pass = dict.GetValueOrDefault("SMTP_Server_Send_Password_Auto_Alerts", string.Empty);
                    return new AlertSmtpConfig
                    {
                        SmtpServer = server.Trim(),
                        SmtpPort = port > 0 ? port : 587,
                        SenderEmail = user.Trim(),
                        SenderName = "Impulse ERP Alerts",
                        Username = user.Trim(),
                        PlainPassword = pass,
                        EnableSsl = port == 465 || port == 587
                    };
                }
            }
            catch { }

            return null;
        }

        public async Task ExecuteAbsentListSpAsync(DateTime reportDate)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            await db.ExecuteAsync(
                "dbo.SP_PrintEmpAbsentList",
                new { DTFrom = reportDate.Date, DTTo = reportDate.Date },
                commandType: CommandType.StoredProcedure,
                commandTimeout: 60);
        }

        public async Task<List<int>> GetFinalizedDispatchIdsAsync(DateTime reportDate)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                SELECT EntryID
                FROM dbo.DispatchList
                WHERE ISNULL(Finalyzed, 0) = 1
                  AND CAST(ISNULL(FinalyzedDT, DT) AS DATE) = @ReportDate
                ORDER BY EntryID;";
            return (await db.QueryAsync<int>(sql, new { ReportDate = reportDate.Date })).AsList();
        }

        public async Task<int> GetReportRecordCountAsync(string alertKey, DateTime reportDate)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var dt = reportDate.Date;

            string sql = alertKey switch
            {
                "BANK_VOUCHER" => "SELECT COUNT(*) FROM dbo.VLedger WHERE CAST(VDate AS DATE) = @DT AND LEFT(VchrNo, 3) = 'BPV'",
                "DAILY_CASH_BOOK" => "SELECT COUNT(*) FROM dbo.VLedger WHERE CAST(VDate AS DATE) = @DT AND (LEFT(VchrNo, 3) IN ('CPV','CRV'))",
                "NEW_PO" => "SELECT COUNT(*) FROM dbo.VendIssued WHERE ISNULL(MasterPONo, '') <> '' AND CAST(DT AS DATE) = @DT",
                "DAILY_MASTER_RECEIVING" => "SELECT COUNT(*) FROM dbo.VendReceived vr INNER JOIN dbo.vendRcvdDetail vrd ON vrd.RefID = vr.EntryID INNER JOIN dbo.VendIssdDetail vid ON vid.EntryID = vrd.Issue_RefID INNER JOIN dbo.VendIssued vi ON vi.EntryID = vid.RefID WHERE ISNULL(vi.MasterPONo, '') <> '' AND CAST(vr.DT AS DATE) = @DT",
                "DAILY_ATTENDANCE_LATE" => "SELECT COUNT(*) FROM dbo.AttendanceSheet WHERE CAST(DT AS DATE) = @DT",
                "NEW_HIRE" => "SELECT COUNT(*) FROM dbo.Employees WHERE CAST(JoinDate AS DATE) = @DT",
                "TERMINATED_EMP" => "SELECT COUNT(*) FROM dbo.VEmpLastInActiveDate WHERE CAST(InActiveDT AS DATE) = @DT",
                "LOTS_DELAYED_PROCESS" => "SELECT COUNT(*) FROM dbo.VendIssdDetail vid INNER JOIN dbo.VendIssued vi ON vi.EntryID = vid.RefID WHERE ISNULL(vi.Closed, 0) = 0 AND ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0) AND vid.ReturnDT IS NOT NULL AND CAST(vid.ReturnDT AS DATE) < @DT",
                "FINALIZED_DISPATCH" => "SELECT COUNT(*) FROM dbo.DispatchList WHERE ISNULL(Finalyzed, 0) = 1 AND CAST(ISNULL(FinalyzedDT, DT) AS DATE) = @DT",
                _ => "SELECT 1"
            };

            try
            {
                return await db.ExecuteScalarAsync<int>(sql, new { DT = dt }, commandTimeout: 45);
            }
            catch
            {
                return 1; // Do not block report generation on count check errors
            }
        }

        public async Task<AlertTablePayload> BuildSqlReportTableAsync(string alertKey, DateTime reportDate)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var dt = reportDate.Date;
            string dtLabel = dt.ToString("dd-MMM-yyyy");

            switch (alertKey)
            {
                case "DAILY_CLOSED_LOTS":
                {
                    const string sql = @"
                        SELECT TOP (100)
                            ISNULL(dl.DispatchListNo, '') AS DispatchListNo,
                            ISNULL(dl.CustCode, '') AS CustCode,
                            ISNULL(vrd.LotNo, '') AS LotNo,
                            ISNULL(vrd.OrderNo, '') AS OrderNo,
                            ISNULL(vrd.ItemCode, '') AS ItemCode,
                            SUM(ISNULL(dld.Qty, 0)) AS DispatchedQty
                        FROM dbo.DispatchList dl
                        INNER JOIN dbo.DispatchListDetails_Adv dlda ON dlda.RefID = dl.EntryID
                        INNER JOIN dbo.DispatchListDetail_Inners dldi ON dldi.RefID = dlda.EntryID
                        INNER JOIN dbo.DispatchListDetail_VRD dld ON dld.DLDC_RefID = dldi.EntryID
                        INNER JOIN dbo.vendRcvdDetail vrd ON vrd.EntryID = dld.VRD_RefID
                        WHERE CAST(dl.DT AS DATE) = @DT
                        GROUP BY dl.DispatchListNo, dl.CustCode, vrd.LotNo, vrd.OrderNo, vrd.ItemCode
                        ORDER BY dl.DispatchListNo, vrd.LotNo;";
                    var rows = (await db.QueryAsync(sql, new { DT = dt })).ToList();
                    var totalQty = rows.Sum(r => (int)(r.DispatchedQty ?? 0));
                    return new AlertTablePayload
                    {
                        Title = "Daily Closed Lots (Added in Dispatch List)",
                        Subtitle = $"Date: {dtLabel}",
                        Headers = new() { "Dispatch #", "Customer", "Lot #", "Order #", "Item Code", "Qty" },
                        Rows = rows.Select(r => new AlertTableRow
                        {
                            Cells = new() { $"{r.DispatchListNo}", $"{r.CustCode}", $"{r.LotNo}", $"{r.OrderNo}", $"{r.ItemCode}", $"{r.DispatchedQty:N0}" }
                        }).ToList(),
                        FooterSummary = $"Total Lots: {rows.Count:N0}  |  Total Dispatched Qty: {totalQty:N0}"
                    };
                }

                case "OPEN_LOTS_HT_IQC":
                {
                    const string sql = @"
                        SELECT TOP (100)
                            ISNULL(p.Code, '') + '-' + ISNULL(p.Description, '') AS ProcessName,
                            ISNULL(m.VenderName, '') AS MakerName,
                            ISNULL(vid.LotNo, '') AS LotNo,
                            ISNULL(vid.ItemCode, '') AS ItemCode,
                            CONVERT(varchar(11), vi.DT, 106) AS IssDate,
                            (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) AS BalQty
                        FROM dbo.VendIssued vi
                        INNER JOIN dbo.VendIssdDetail vid ON vid.RefID = vi.EntryID
                        INNER JOIN dbo.Processes p ON p.ProcessID = vi.ProcessID
                        LEFT JOIN dbo.Makers m ON m.VendID = vi.VendID
                        WHERE LTRIM(RTRIM(p.Code)) IN ('05', '62')
                          AND ISNULL(vi.Closed, 0) = 0
                          AND ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0)
                          AND ISNULL(vid.LotNo, '0') <> '0'
                          AND vid.LotNo NOT IN (SELECT LotNo FROM dbo.Lots_Closed WHERE LotNo IS NOT NULL)
                        ORDER BY p.Code, vi.DT ASC;";
                    var rows = (await db.QueryAsync(sql)).ToList();
                    var totalQty = rows.Sum(r => (int)(r.BalQty ?? 0));
                    return new AlertTablePayload
                    {
                        Title = "Open Lots: 05-Heat Treatment & 62-IQC Sialkot",
                        Subtitle = $"As of {dtLabel} (Issued, Not Received)",
                        Headers = new() { "Process", "Maker", "Lot #", "Item Code", "Iss. Date", "Bal Qty" },
                        Rows = rows.Select(r => new AlertTableRow
                        {
                            Cells = new() { $"{r.ProcessName}", $"{r.MakerName}", $"{r.LotNo}", $"{r.ItemCode}", $"{r.IssDate}", $"{r.BalQty:N0}" }
                        }).ToList(),
                        FooterSummary = $"Total Open Lots: {rows.Count:N0}  |  Total Balance Qty: {totalQty:N0}"
                    };
                }

                case "OVERDUE_1DAY_DULL_SETTING":
                {
                    const string sql = @"
                        SELECT TOP (100)
                            ISNULL(p.Code, '') + '-' + ISNULL(p.Description, '') AS ProcessName,
                            ISNULL(m.VenderName, '') AS MakerName,
                            ISNULL(vid.LotNo, '') AS LotNo,
                            ISNULL(vid.ItemCode, '') AS ItemCode,
                            CONVERT(varchar(11), vi.DT, 106) AS IssDate,
                            DATEDIFF(DAY, CAST(vi.DT AS DATE), @DT) AS DaysOpen,
                            (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) AS BalQty
                        FROM dbo.VendIssued vi
                        INNER JOIN dbo.VendIssdDetail vid ON vid.RefID = vi.EntryID
                        INNER JOIN dbo.Processes p ON p.ProcessID = vi.ProcessID
                        LEFT JOIN dbo.Makers m ON m.VendID = vi.VendID
                        WHERE LTRIM(RTRIM(p.Code)) IN ('19', '86')
                          AND ISNULL(vi.Closed, 0) = 0
                          AND ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0)
                          AND DATEDIFF(DAY, CAST(vi.DT AS DATE), @DT) > 1
                          AND ISNULL(vid.LotNo, '0') <> '0'
                          AND vid.LotNo NOT IN (SELECT LotNo FROM dbo.Lots_Closed WHERE LotNo IS NOT NULL)
                        ORDER BY DaysOpen DESC, p.Code;";
                    var rows = (await db.QueryAsync(sql, new { DT = dt })).ToList();
                    var totalQty = rows.Sum(r => (int)(r.BalQty ?? 0));
                    return new AlertTablePayload
                    {
                        Title = "> 1 Day Open: 19-Final Dull Brush & 86-Setting (Final)",
                        Subtitle = $"As of {dtLabel} (Issued > 1 Day, Not Received)",
                        Headers = new() { "Process", "Maker", "Lot #", "Item", "Iss. Date", "Days", "Bal Qty" },
                        Rows = rows.Select(r => new AlertTableRow
                        {
                            Cells = new() { $"{r.ProcessName}", $"{r.MakerName}", $"{r.LotNo}", $"{r.ItemCode}", $"{r.IssDate}", $"{r.DaysOpen}d", $"{r.BalQty:N0}" }
                        }).ToList(),
                        FooterSummary = $"Total Overdue Lots: {rows.Count:N0}  |  Total Balance Qty: {totalQty:N0}"
                    };
                }

                case "OVERDUE_1DAY_CLOSED_POS":
                {
                    const string sql = @"
                        SELECT TOP (100)
                            ISNULL(vi.RecieptID, '') AS PoNo,
                            ISNULL(m.VenderName, '') AS MakerName,
                            ISNULL(p.Description, '') AS ProcessName,
                            ISNULL(vid.ItemCode, '') AS ItemCode,
                            CONVERT(varchar(11), vid.ReturnDT, 106) AS TargetDate,
                            DATEDIFF(DAY, CAST(vid.ReturnDT AS DATE), @DT) AS DaysLate,
                            (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) AS BalQty
                        FROM dbo.VendIssued vi
                        INNER JOIN dbo.VendIssdDetail vid ON vid.RefID = vi.EntryID
                        LEFT JOIN dbo.Makers m ON m.VendID = vi.VendID
                        LEFT JOIN dbo.Processes p ON p.ProcessID = vi.ProcessID
                        WHERE vid.ReturnDT IS NOT NULL
                          AND DATEDIFF(DAY, CAST(vid.ReturnDT AS DATE), @DT) > 1
                          AND ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0)
                        ORDER BY DaysLate DESC;";
                    var rows = (await db.QueryAsync(sql, new { DT = dt })).ToList();
                    var totalQty = rows.Sum(r => (int)(r.BalQty ?? 0));
                    return new AlertTablePayload
                    {
                        Title = "POs Overdue > 1 Day Past Target Date",
                        Subtitle = $"As of {dtLabel}",
                        Headers = new() { "PO #", "Maker", "Process", "Item", "Target Date", "Late", "Bal Qty" },
                        Rows = rows.Select(r => new AlertTableRow
                        {
                            Cells = new() { $"{r.PoNo}", $"{r.MakerName}", $"{r.ProcessName}", $"{r.ItemCode}", $"{r.TargetDate}", $"{r.DaysLate}d", $"{r.BalQty:N0}" }
                        }).ToList(),
                        FooterSummary = $"Total Overdue PO Lines: {rows.Count:N0}  |  Total Balance Qty: {totalQty:N0}"
                    };
                }

                case "ORDER_CLOSING_DISPATCH":
                {
                    const string sql = @"
                        SELECT TOP (100)
                            ISNULL(fco.OrderNo, '') AS OrderNo,
                            ISNULL(fco.InternalRefNo, '') AS RefNo,
                            ISNULL(fco.CustCode, '') AS CustCode,
                            ISNULL(dl.DispatchListNo, '') AS DispatchListNo,
                            SUM(ISNULL(dld.Qty, 0)) AS DispatchedToday,
                            CASE WHEN ISNULL(dl.Finalyzed, 0) = 1 THEN 'Finalized' ELSE 'Draft' END AS Status
                        FROM dbo.DispatchList dl
                        INNER JOIN dbo.DispatchListDetails_Adv dlda ON dlda.RefID = dl.EntryID
                        INNER JOIN dbo.DispatchListDetail_Inners dldi ON dldi.RefID = dlda.EntryID
                        INNER JOIN dbo.DispatchListDetail_VRD dld ON dld.DLDC_RefID = dldi.EntryID
                        INNER JOIN dbo.vendRcvdDetail vrd ON vrd.EntryID = dld.VRD_RefID
                        LEFT JOIN dbo.FCustomerOrders fco ON fco.OrderNo = vrd.OrderNo
                        WHERE CAST(ISNULL(dl.FinalyzedDT, dl.DT) AS DATE) = @DT
                        GROUP BY fco.OrderNo, fco.InternalRefNo, fco.CustCode, dl.DispatchListNo, dl.Finalyzed
                        ORDER BY dl.DispatchListNo, fco.OrderNo;";
                    var rows = (await db.QueryAsync(sql, new { DT = dt })).ToList();
                    var totalQty = rows.Sum(r => (int)(r.DispatchedToday ?? 0));
                    return new AlertTablePayload
                    {
                        Title = "Order Closing — Dispatch & Closing Summary",
                        Subtitle = $"Date: {dtLabel}",
                        Headers = new() { "Order #", "Ref #", "Customer", "Dispatch #", "Qty", "Status" },
                        Rows = rows.Select(r => new AlertTableRow
                        {
                            Cells = new() { $"{r.OrderNo}", $"{r.RefNo}", $"{r.CustCode}", $"{r.DispatchListNo}", $"{r.DispatchedToday:N0}", $"{r.Status}" }
                        }).ToList(),
                        FooterSummary = $"Orders Dispatched: {rows.Count:N0}  |  Total Qty: {totalQty:N0}"
                    };
                }

                case "LOTS_DELAYED_PO":
                {
                    const string sql = @"
                        SELECT TOP (100)
                            ISNULL(fco.OrderNo, '') AS OrderNo,
                            ISNULL(fco.CustCode, '') AS CustCode,
                            ISNULL(vi.RecieptID, '') AS PoNo,
                            ISNULL(vid.LotNo, '') AS LotNo,
                            ISNULL(vid.ItemCode, '') AS ItemCode,
                            CONVERT(varchar(11), fco.DeliveryDT, 106) AS DeliveryDate,
                            DATEDIFF(DAY, CAST(fco.DeliveryDT AS DATE), @DT) AS DaysLate,
                            (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) AS BalQty
                        FROM dbo.VendIssued vi
                        INNER JOIN dbo.VendIssdDetail vid ON vid.RefID = vi.EntryID
                        INNER JOIN dbo.FCustomerOrders fco ON fco.OrderNo = vid.OrderNo
                        WHERE ISNULL(vi.Closed, 0) = 0
                          AND ISNULL(vid.IssQty, 0) > ISNULL(vid.RcvdQty, 0)
                          AND fco.DeliveryDT IS NOT NULL
                          AND CAST(fco.DeliveryDT AS DATE) < @DT
                          AND ISNULL(vid.LotNo, '0') <> '0'
                          AND vid.LotNo NOT IN (SELECT LotNo FROM dbo.Lots_Closed WHERE LotNo IS NOT NULL)
                        ORDER BY DaysLate DESC;";
                    var rows = (await db.QueryAsync(sql, new { DT = dt })).ToList();
                    var totalQty = rows.Sum(r => (int)(r.BalQty ?? 0));
                    return new AlertTablePayload
                    {
                        Title = "Lots Delayed at PO (Past Order Delivery Date)",
                        Subtitle = $"As of {dtLabel}",
                        Headers = new() { "Order #", "Cust", "PO #", "Lot #", "Item", "Deliv. Date", "Late", "Bal Qty" },
                        Rows = rows.Select(r => new AlertTableRow
                        {
                            Cells = new() { $"{r.OrderNo}", $"{r.CustCode}", $"{r.PoNo}", $"{r.LotNo}", $"{r.ItemCode}", $"{r.DeliveryDate}", $"{r.DaysLate}d", $"{r.BalQty:N0}" }
                        }).ToList(),
                        FooterSummary = $"Total Delayed PO Lots: {rows.Count:N0}  |  Total Balance Qty: {totalQty:N0}"
                    };
                }

                default:
                    return new AlertTablePayload { Title = alertKey, Subtitle = dtLabel };
            }
        }
    }
}
