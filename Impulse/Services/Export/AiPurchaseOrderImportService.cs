using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Models.ViewModels.Export;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Export
{
    public class AiPurchaseOrderImportService : IAiPurchaseOrderImportService
    {
        private readonly IConfiguration _config;
        private readonly ILogger<AiPurchaseOrderImportService> _logger;
        private readonly string _connectionString;

        private static readonly JsonSerializerOptions JsonOpts = new()
        {
            PropertyNameCaseInsensitive = true,
            NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowReadingFromString
        };

        public AiPurchaseOrderImportService(IConfiguration config, ILogger<AiPurchaseOrderImportService> logger)
        {
            _config = config;
            _logger = logger;
            _connectionString = config.GetConnectionString("DefaultConnection") ?? string.Empty;
        }

        private string GetApiKey()
        {
            var key = _config["AiAssistant:ApiKey"]?.Trim();
            if (!string.IsNullOrWhiteSpace(key) && !key.StartsWith("YOUR_", StringComparison.OrdinalIgnoreCase))
                return key;
            return Environment.GetEnvironmentVariable("GEMINI_API_KEY") ?? string.Empty;
        }

        private string GetModel()
        {
            var configured = _config["AiAssistant:Model"]?.Trim();
            return !string.IsNullOrWhiteSpace(configured) ? configured : "gemini-3.5-flash-lite";
        }

        public bool IsConfigured() => !string.IsNullOrWhiteSpace(GetApiKey());

        public async Task<(bool Success, AiExtractedPoResult? Result, string? ErrorMessage)> ExtractFromDocumentAsync(byte[] fileBytes, string mimeType, string fileName)
        {
            var apiKey = GetApiKey();
            if (string.IsNullOrWhiteSpace(apiKey))
            {
                return (false, null, "Gemini API key is not configured under AiAssistant:ApiKey in appsettings.json.");
            }

            if (fileBytes == null || fileBytes.Length == 0)
            {
                return (false, null, "Uploaded file is empty.");
            }

            const string systemPrompt = @"You are an expert ERP Purchase Order data extractor for surgical and dental instrument exporters.
Extract ALL header fields and ALL line items across EVERY page of the attached Purchase Order / Order Sheet document.
Return ONLY valid JSON matching this exact schema (no markdown, no explanation):
{
  ""customerName"": ""string or null (the buyer / company placing the order, NOT the supplier/seller)"",
  ""country"": ""string or null (buyer country name, e.g. Malaysia, Japan, Germany, USA)"",
  ""orderNo"": ""string or null (Purchase Order number / Order Sheet No)"",
  ""orderDate"": ""YYYY-MM-DD or null"",
  ""deliveryDate"": ""YYYY-MM-DD or null (overall delivery date if specified, otherwise the most common line delivery date)"",
  ""currency"": ""string or null (3-letter ISO code like EUR, USD, GBP, JPY)"",
  ""tradeTerms"": ""string or null (e.g. EXW Sialkot, FOB, CIF)"",
  ""paymentTerms"": ""string or null (e.g. payable within 30 days net)"",
  ""shippingMode"": ""string or null (e.g. Air, Sea, Courier, DHL)"",
  ""grandTotal"": 0.00,
  ""items"": [
    {
      ""lineNo"": ""string or null"",
      ""customerItemCode"": ""string (buyer's article/material/item code)"",
      ""vendorItemCode"": ""string or null (supplier/vendor code if listed separately)"",
      ""description"": ""string (item description)"",
      ""qty"": 0,
      ""unit"": ""string or null (e.g. Piece, Pcs, Box)"",
      ""price"": 0.00,
      ""lineTotal"": 0.00,
      ""deliveryDate"": ""YYYY-MM-DD or null (per-line delivery date if shown)"",
      ""remarks"": ""string or null (combine any instruction, package, label, or medical device class notes)""
    }
  ]
}
Rules:
- Read EVERY page carefully and do NOT skip any line items.
- Convert all dates (DD.MM.YYYY, YYYY/MM/DD, MM/DD/YYYY, etc.) strictly to YYYY-MM-DD.
- Return pure numbers (no currency symbols or thousand separators) for qty, price, lineTotal, grandTotal.
- If a field is not present in the document, set it to null.";

            var base64Data = Convert.ToBase64String(fileBytes);
            var configuredModel = GetModel();
            var modelsToTry = new List<string> { configuredModel };
            foreach (var fallback in new[] { "gemini-2.5-flash", "gemini-2.0-flash", "gemini-3.5-flash-lite" })
            {
                if (!modelsToTry.Contains(fallback, StringComparer.OrdinalIgnoreCase))
                    modelsToTry.Add(fallback);
            }

            using var http = new HttpClient();
            string lastError = "Failed to extract data from document.";

            foreach (var model in modelsToTry)
            {
                try
                {
                    var payload = new
                    {
                        system_instruction = new
                        {
                            parts = new[] { new { text = systemPrompt } }
                        },
                        contents = new[]
                        {
                            new
                            {
                                role = "user",
                                parts = new object[]
                                {
                                    new
                                    {
                                        inline_data = new
                                        {
                                            mime_type = mimeType,
                                            data = base64Data
                                        }
                                    },
                                    new
                                    {
                                        text = $"Extract the complete Purchase Order from '{fileName}' into the required JSON schema."
                                    }
                                }
                            }
                        },
                        generationConfig = new
                        {
                            temperature = 0.1,
                            maxOutputTokens = 8192,
                            responseMimeType = "application/json"
                        }
                    };

                    var jsonBody = JsonSerializer.Serialize(payload);
                    var url = $"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={Uri.EscapeDataString(apiKey)}";

                    using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(90));
                    using var content = new StringContent(jsonBody, Encoding.UTF8, "application/json");
                    using var resp = await http.PostAsync(url, content, cts.Token);
                    var respText = await resp.Content.ReadAsStringAsync(cts.Token);

                    if (!resp.IsSuccessStatusCode)
                    {
                        lastError = $"Gemini ({model}) returned {(int)resp.StatusCode}";
                        _logger.LogWarning("PO PDF extraction failed on model {Model}: {Status} {Body}", model, resp.StatusCode, respText.Length > 300 ? respText[..300] : respText);
                        continue;
                    }

                    using var doc = JsonDocument.Parse(respText);
                    var textOut = doc.RootElement
                        .GetProperty("candidates")[0]
                        .GetProperty("content")
                        .GetProperty("parts")[0]
                        .GetProperty("text")
                        .GetString();

                    if (string.IsNullOrWhiteSpace(textOut))
                    {
                        lastError = "AI returned an empty response.";
                        continue;
                    }

                    var cleanedJson = StripCodeFences(textOut);
                    var parsed = JsonSerializer.Deserialize<AiExtractedPoResult>(cleanedJson, JsonOpts);
                    if (parsed == null)
                    {
                        lastError = "Could not parse AI JSON response.";
                        continue;
                    }

                    parsed.Items ??= new List<AiExtractedPoLine>();
                    return (true, parsed, null);
                }
                catch (Exception ex)
                {
                    lastError = ex.Message;
                    _logger.LogWarning(ex, "Error during PO extraction with model {Model}", model);
                }
            }

            return (false, null, lastError);
        }

        public CustomerLookupModel? FindBestCustomerMatch(string? extractedCustomerName, List<CustomerLookupModel> customers)
        {
            if (string.IsNullOrWhiteSpace(extractedCustomerName) || customers == null || customers.Count == 0)
                return null;

            var target = extractedCustomerName.Trim();
            var normTarget = NormalizeCode(target);

            // 1. Exact CustCode or Name
            var exact = customers.FirstOrDefault(c =>
                string.Equals(c.CustCode?.Trim(), target, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(c.Name?.Trim(), target, StringComparison.OrdinalIgnoreCase));
            if (exact != null) return exact;

            // 2. Contains match on Name
            var contains = customers.FirstOrDefault(c =>
                !string.IsNullOrWhiteSpace(c.Name) &&
                (c.Name.Contains(target, StringComparison.OrdinalIgnoreCase) ||
                 target.Contains(c.Name.Trim(), StringComparison.OrdinalIgnoreCase)));
            if (contains != null) return contains;

            // 3. Token overlap scoring on distinctive words only (exclude generic industry words)
            var targetTokens = TokenizeName(target);
            if (targetTokens.Count == 0) return null;

            CustomerLookupModel? best = null;
            double bestScore = 0;
            foreach (var c in customers)
            {
                if (string.IsNullOrWhiteSpace(c.Name)) continue;
                var cTokens = TokenizeName(c.Name);
                if (cTokens.Count == 0) continue;

                int overlap = targetTokens.Intersect(cTokens, StringComparer.OrdinalIgnoreCase).Count();
                if (overlap == 0) continue;

                double ratio = (double)overlap / Math.Min(targetTokens.Count, cTokens.Count);
                // Require at least 60% distinctive-token match (or 2+ distinctive tokens)
                if ((overlap >= 2 || (overlap == 1 && targetTokens.Count == 1 && cTokens.Count == 1)) && ratio >= 0.6 && ratio > bestScore)
                {
                    bestScore = ratio;
                    best = c;
                }
            }
            return best;
        }

        public async Task<List<AiMatchedPoLine>> MatchLinesAsync(List<AiExtractedPoLine> extractedLines, List<CustomerOrderItemViewModel> customerCatalog)
        {
            var results = new List<AiMatchedPoLine>();
            if (extractedLines == null || extractedLines.Count == 0) return results;

            var catalog = customerCatalog ?? new List<CustomerOrderItemViewModel>();

            // Build fast lookup dictionaries on customer catalog
            var byExactItemCode = new Dictionary<string, CustomerOrderItemViewModel>(StringComparer.OrdinalIgnoreCase);
            var byNormItemCode = new Dictionary<string, CustomerOrderItemViewModel>(StringComparer.OrdinalIgnoreCase);
            var byExactCompCode = new Dictionary<string, CustomerOrderItemViewModel>(StringComparer.OrdinalIgnoreCase);
            var byNormCompCode = new Dictionary<string, CustomerOrderItemViewModel>(StringComparer.OrdinalIgnoreCase);

            foreach (var item in catalog)
            {
                if (!string.IsNullOrWhiteSpace(item.ItemCode))
                {
                    var key = item.ItemCode.Trim();
                    byExactItemCode.TryAdd(key, item);
                    var norm = NormalizeCode(key);
                    if (!string.IsNullOrEmpty(norm)) byNormItemCode.TryAdd(norm, item);
                }
                if (!string.IsNullOrWhiteSpace(item.CompItemCode))
                {
                    var cKey = item.CompItemCode.Trim();
                    byExactCompCode.TryAdd(cKey, item);
                    var cNorm = NormalizeCode(cKey);
                    if (!string.IsNullOrEmpty(cNorm)) byNormCompCode.TryAdd(cNorm, item);
                }
            }

            // Collect unmatched codes to check directly against dbo.Items as Tier 3 fallback
            var candidateInternalCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            int idx = 1;
            foreach (var line in extractedLines)
            {
                var custCode = (line.CustomerItemCode ?? string.Empty).Trim();
                var vendCode = (line.VendorItemCode ?? string.Empty).Trim();
                var normCust = NormalizeCode(custCode);
                var normVend = NormalizeCode(vendCode);

                CustomerOrderItemViewModel? matched = null;
                string status = "Unmatched";

                // Tier 1: Exact customer catalog ItemCode (or VendorCode)
                if (!string.IsNullOrEmpty(custCode) && byExactItemCode.TryGetValue(custCode, out var m1))
                {
                    matched = m1; status = "ExactCatalog";
                }
                else if (!string.IsNullOrEmpty(vendCode) && byExactCompCode.TryGetValue(vendCode, out var m2))
                {
                    matched = m2; status = "ExactCatalog";
                }
                // Tier 2: Normalized match (ignores dashes/dots/spaces)
                else if (!string.IsNullOrEmpty(normCust) && byNormItemCode.TryGetValue(normCust, out var m3))
                {
                    matched = m3; status = "NormalizedCatalog";
                }
                else if (!string.IsNullOrEmpty(custCode) && byExactCompCode.TryGetValue(custCode, out var m4))
                {
                    matched = m4; status = "ExactCatalog";
                }
                else if (!string.IsNullOrEmpty(normCust) && byNormCompCode.TryGetValue(normCust, out var m5))
                {
                    matched = m5; status = "NormalizedCatalog";
                }
                else if (!string.IsNullOrEmpty(normVend) && byNormCompCode.TryGetValue(normVend, out var m6))
                {
                    matched = m6; status = "NormalizedCatalog";
                }

                var row = new AiMatchedPoLine
                {
                    RowIndex = idx++,
                    Include = true,
                    MatchStatus = status,
                    RawCustomerCode = custCode,
                    RawVendorCode = vendCode,
                    ItemCode = matched?.ItemCode ?? custCode,
                    CompItemCode = matched?.CompItemCode ?? string.Empty,
                    ItemName = matched?.ItemName ?? (line.Description ?? string.Empty).Trim(),
                    Description = matched?.Description ?? (line.Description ?? string.Empty).Trim(),
                    Unit = !string.IsNullOrWhiteSpace(matched?.Unit) ? matched.Unit : (!string.IsNullOrWhiteSpace(line.Unit) ? line.Unit.Trim() : "Pcs"),
                    Qty = line.Qty,
                    PoPrice = line.Price,
                    CatalogPrice = matched?.Price ?? 0m,
                    UseCatalogPrice = false,
                    DeliveryDT = ParseDateOrDefault(line.DeliveryDate),
                    Remarks = (line.Remarks ?? string.Empty).Trim(),
                    SelectedCatalogItem = matched
                };

                if (status == "Unmatched")
                {
                    if (!string.IsNullOrEmpty(custCode)) candidateInternalCodes.Add(custCode);
                    if (!string.IsNullOrEmpty(vendCode)) candidateInternalCodes.Add(vendCode);
                }

                results.Add(row);
            }

            // Tier 3: Direct lookup in dbo.Items for any still-unmatched codes
            if (candidateInternalCodes.Count > 0 && !string.IsNullOrWhiteSpace(_connectionString))
            {
                try
                {
                    using var db = new SqlConnection(_connectionString);
                    const string sql = "SELECT ItemID, ItemName FROM dbo.Items WHERE ItemID IN @Codes";
                    var foundItems = (await db.QueryAsync<(string ItemID, string? ItemName)>(sql, new { Codes = candidateInternalCodes.ToArray() }))
                        .ToDictionary(x => x.ItemID.Trim(), x => x.ItemName ?? string.Empty, StringComparer.OrdinalIgnoreCase);

                    foreach (var row in results.Where(r => r.MatchStatus == "Unmatched"))
                    {
                        if (!string.IsNullOrEmpty(row.RawVendorCode) && foundItems.TryGetValue(row.RawVendorCode, out var name1))
                        {
                            row.CompItemCode = row.RawVendorCode;
                            if (string.IsNullOrWhiteSpace(row.ItemCode)) row.ItemCode = row.RawVendorCode;
                            if (!string.IsNullOrWhiteSpace(name1)) row.ItemName = name1;
                            row.MatchStatus = "InternalItem";
                        }
                        else if (!string.IsNullOrEmpty(row.RawCustomerCode) && foundItems.TryGetValue(row.RawCustomerCode, out var name2))
                        {
                            row.CompItemCode = row.RawCustomerCode;
                            row.ItemCode = row.RawCustomerCode;
                            if (!string.IsNullOrWhiteSpace(name2)) row.ItemName = name2;
                            row.MatchStatus = "InternalItem";
                        }
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogWarning(ex, "Tier-3 direct dbo.Items lookup failed during AI PO matching.");
                }
            }

            return results;
        }

        private static string StripCodeFences(string text)
        {
            var trimmed = text.Trim();
            if (trimmed.StartsWith("```"))
            {
                var firstNewline = trimmed.IndexOf('\n');
                if (firstNewline >= 0) trimmed = trimmed[(firstNewline + 1)..];
                if (trimmed.EndsWith("```")) trimmed = trimmed[..^3];
            }
            return trimmed.Trim();
        }

        private static string NormalizeCode(string? s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;
            return Regex.Replace(s, @"[^A-Za-z0-9]", "").ToUpperInvariant();
        }

        private static List<string> TokenizeName(string name)
        {
            var stop = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "ltd", "llc", "inc", "corp", "co", "company", "sdn", "bhd", "gmbh", "kk", "pvt", "limited", "the", "and", "of",
                "dental", "medical", "surgical", "supplies", "supply", "instruments", "instrument", "healthcare", "international", "trading", "products", "impex", "enterprises", "group", "solutions"
            };
            return Regex.Split(name, @"[^A-Za-z0-9]+")
                .Where(t => t.Length >= 2 && !stop.Contains(t))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static DateTime ParseDateOrDefault(string? isoDate)
        {
            if (!string.IsNullOrWhiteSpace(isoDate) &&
                DateTime.TryParseExact(isoDate.Trim(), new[] { "yyyy-MM-dd", "dd.MM.yyyy", "yyyy/MM/dd", "dd/MM/yyyy" },
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
            {
                return dt;
            }
            return new DateTime(1900, 1, 1);
        }
    }
}
