using Dapper;
using Impulse.Configurations;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.JSInterop;
using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace Impulse.Services
{
    public class ReportNavigationService : IReportNavigationService
    {
        private readonly HttpClient _httpClient;
        private readonly IJSRuntime _js;
        private readonly AppSettings _appSettings;
        private readonly LoadingService _loader; 
        private readonly INotificationService _notificationService;
        private readonly IConfiguration _configuration;

        public ReportNavigationService(
            HttpClient httpClient,
            IJSRuntime js,
            AppSettings appSettings,
            LoadingService loader,
            INotificationService notificationService,
            IConfiguration configuration)
        {
            _httpClient = httpClient;
            _js = js;
            _appSettings = appSettings;
            _loader = loader;
            _notificationService = notificationService;
            _configuration = configuration;
        }
        public async Task PrintReportAsync(ReportRequest reportRequest)
        {
            await GenerateAndOpenReport(reportRequest);
        }
        public async Task PrintPtcAsync(string? lotNo, PtcReportVariant variant = PtcReportVariant.Standard)
        {
            string trimmedLot = (lotNo ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(trimmedLot) || trimmedLot == "0")
            {
                _notificationService.ShowWarning("Print PTC", "Please select a record with a valid Lot No.");
                return;
            }

            bool isRepairLot = await IsRepairLotAsync(trimmedLot);

            string reportName = isRepairLot
                ? "PTC_Repair.rpt"
                : variant switch
                {
                    PtcReportVariant.Mini => "PTCQEL_Mini.rpt",
                    PtcReportVariant.WithPrice => "PTCQELWithPrice.rpt",
                    _ => "PTCQEL.rpt"
                };

            await GenerateAndOpenReport(new ReportRequest
            {
                ReportName = reportName,
                Parameters = new Dictionary<string, object>
                {
                    { "@LotNo", trimmedLot }
                }
            });
        }

        private async Task<bool> IsRepairLotAsync(string lotNo)
        {
            try
            {
                string? connStr = _configuration.GetConnectionString("DefaultConnection")
                    ?? _configuration.GetConnectionString("ImpulseConnection");
                if (string.IsNullOrWhiteSpace(connStr))
                    return false;

                using var db = new SqlConnection(connStr);
                const string sql = @"
                    SELECT CASE WHEN EXISTS (
                        SELECT 1 FROM dbo.VendIssdDetail WHERE LotNo = @LotNo AND ISNULL(ReWorkLot, 0) = 1
                    ) OR EXISTS (
                        SELECT 1 FROM dbo.VendRcvdDetail WHERE LotNo = @LotNo AND ISNULL(ReWorkLot, 0) = 1
                    ) THEN 1 ELSE 0 END";
                return await db.ExecuteScalarAsync<int>(sql, new { LotNo = lotNo }) == 1;
            }
            catch
            {
                return false;
            }
        }
        public async Task PrintReportAsync_Old(string reportName, string selectionFormula)
        {
            await GenerateAndOpenReport_Old(reportName, selectionFormula);
        }
        public async Task PrintVoucher(string strVchrNo) 
        {
            await GenerateAndOpenReport_Old("Voucher.rpt", $"{{VLedger.VchrNo}}='{strVchrNo}'");
        }
        public async Task PrintVoucherOld(string strVchrNo) 
        {
            var request = new
            {
                ReportName = "Voucher.rpt",
                SelectionFormula = "{VLedger.VchrNo}='" + strVchrNo + "'"
            };

            var json = JsonSerializer.Serialize(request);
            var content = new StringContent(json, Encoding.UTF8, "application/json");

            //Call the Report API
            var apiUrl = _appSettings.BaseAddressForReports + "/api/report";
            try
            {
                var response = await _httpClient.PostAsync(apiUrl, content);

                if (!response.IsSuccessStatusCode) 
                {
                    var errorMsg = await response.Content.ReadAsStringAsync();
                    Console.WriteLine("API Error: " + errorMsg);
                    _notificationService.ShowError("Report Error", $"Report API error: {errorMsg}");
                    return;
                }

                var pdfBytes = await response.Content.ReadAsByteArrayAsync();
                var req = new ReportRequest { ReportName = "Voucher.rpt", SelectionFormula = "{VLedger.VchrNo}='" + strVchrNo + "'" };
                await OpenPdfInNewTab(pdfBytes, req);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Critical Error: {ex.Message}");
                _notificationService.ShowError("Report Connection Error", $"Cannot connect to Reports API at {_appSettings.BaseAddressForReports}: {ex.Message}");
            }
        }
        private async Task GenerateAndOpenReport(ReportRequest request)
        {
            if (string.IsNullOrEmpty(request.ReportName))
            {
                _notificationService.ShowError("Report Error", "Report name cannot be empty.");
                return;
            }

            if (!request.ReportName.EndsWith(".rpt", StringComparison.OrdinalIgnoreCase))
            {
                request.ReportName += ".rpt";
            }

            _loader.Show($"Generating {request.ReportName}...");
            var json = JsonSerializer.Serialize(request);
            var content = new StringContent(json, Encoding.UTF8, "application/json");

            try
            {
                var apiUrl = $"{_appSettings.BaseAddressForReports}/api/report";
                using var client = new HttpClient();
                client.Timeout = TimeSpan.FromMinutes(3);

                var response = await client.PostAsync(apiUrl, content);

                if (!response.IsSuccessStatusCode)
                {
                    var errorMsg = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"API Error for {request.ReportName}: {errorMsg}");
                    _notificationService.ShowError("Report Generation Error", $"Status {(int)response.StatusCode}: {errorMsg}");
                    return;
                }
                
                var bytes = await response.Content.ReadAsByteArrayAsync();
                var contentType = response.Content.Headers.ContentType?.MediaType;
                if (contentType == "application/pdf")
                {
                    await OpenPdfInNewTab(bytes, request);
                }
                else 
                {
                    await DownloadFile(
                        bytes,
                        contentType,
                        "Report.xlsx");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Critical Error printing {request.ReportName}: {ex.Message}");
                _notificationService.ShowError("Report Service Error", $"Cannot reach Report API at {_appSettings.BaseAddressForReports}: {ex.Message}");
            }
            finally 
            {
                _loader.Hide();
            }
        }
        private async Task GenerateAndOpenReport_Old(string reportName, string selectionFormula)
        {
            if (string.IsNullOrEmpty(reportName))
            {
                _notificationService.ShowError("Report Error", "Report name cannot be empty.");
                return;
            }

            if (!reportName.EndsWith(".rpt", StringComparison.OrdinalIgnoreCase))
            {
                reportName += ".rpt";
            }

            var request = new { ReportName = reportName, SelectionFormula = selectionFormula };
            var json = JsonSerializer.Serialize(request);
            var content = new StringContent(json, Encoding.UTF8, "application/json");

            try
            {
                var apiUrl = $"{_appSettings.BaseAddressForReports}/api/report";
                using var client = new HttpClient();
                client.Timeout = TimeSpan.FromMinutes(3);

                var response = await client.PostAsync(apiUrl, content);

                if (!response.IsSuccessStatusCode)
                {
                    var errorMsg = await response.Content.ReadAsStringAsync();
                    Console.WriteLine($"API Error for {reportName}: {errorMsg}");
                    _notificationService.ShowError("Report Generation Error", $"Status {(int)response.StatusCode}: {errorMsg}");
                    return;
                }

                var pdfBytes = await response.Content.ReadAsByteArrayAsync();
                var req = new ReportRequest { ReportName = reportName, SelectionFormula = selectionFormula };
                await OpenPdfInNewTab(pdfBytes, req);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Critical Error printing {reportName}: {ex.Message}");
                _notificationService.ShowError("Report Service Error", $"Cannot reach Report API at {_appSettings.BaseAddressForReports}: {ex.Message}");
            }
        }
        private async Task OpenPdfInNewTab(byte[] pdfBytes, ReportRequest? request = null)
        {
            var base64 = Convert.ToBase64String(pdfBytes);
            try
            {
                await _js.InvokeVoidAsync("openReportViewer", base64, request);
            }
            catch
            {
                await _js.InvokeVoidAsync("openPdfFromBase64", base64);
            }
            // Optimized JS: Uses a Helper function instead of raw 'eval' if possible, 
            // but keeping your logic flow:
            //var jsCode = @$"
            //    (function() {{
            //        var byteCharacters = atob('{base64}');
            //        var byteNumbers = new Array(byteCharacters.length);
            //        for (var i = 0; i < byteCharacters.length; i++) {{
            //            byteNumbers[i] = byteCharacters.charCodeAt(i);
            //        }}
            //        var byteArray = new Uint8Array(byteNumbers);
            //        var blob = new Blob([byteArray], {{ type: 'application/pdf' }});
            //        var url = URL.createObjectURL(blob);
            //        window.open(url, '_blank');
            //    }})();";

            //await _js.InvokeVoidAsync("eval", jsCode);
        }

        private async Task DownloadFile(byte[] bytes, string contentType, string fileName)
        {
            // This calls the JavaScript function we added to _Host.cshtml / pdfHelper.js
            await _js.InvokeVoidAsync("downloadFileFromBytes", bytes, contentType, fileName);
        }

    }
    public class ReportRequest
    {
        public string ReportName { get; set; } = string.Empty;
        public string? SelectionFormula { get; set; }
        public string? GroupSelectionFormula { get; set; }
        public string? Format { get; set; } = "pdf";

        // Parameters
        public Dictionary<string, object>? Parameters { get; set; }

        // Formula values
        public Dictionary<string, object>? FormulaValues { get; set; }

        // Subreport selection formulas: key = subreport name, value = Crystal selection formula
        public Dictionary<string, string>? SubreportSelectionFormulas { get; set; }
    }

}
