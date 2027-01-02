using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Components;

namespace Impulse.Services.Setup
{
    public static class AuditScreenRegistry
    {
        private static readonly HashSet<string> Acronyms = new(StringComparer.OrdinalIgnoreCase)
        {
            "PO", "SF", "RM", "QMS", "EOBI", "BOD", "PTC", "GRN", "OT", "IP", "ID", "CA", "PPC", "NC", "CAPA", "WIP", "CNC"
        };

        private static readonly Dictionary<string, string> FriendlyOverrides = new(StringComparer.OrdinalIgnoreCase)
        {
            ["AuditLog"] = "System Audit Trail",
            ["SFTransactions"] = "Semi Finish Transactions",
            ["SFMovement"] = "Semi Finish Stock Movement",
            ["RMMovement"] = "RM Movement",
            ["RMIssuanceList"] = "RM Issuance List",
            ["MakerRcvList"] = "Maker Receiving List",
            ["MakerPOList"] = "Maker PO List",
            ["MakerBillingList"] = "Maker Billing List",
            ["VendGateRcvdList"] = "Vendor Gate Receiving List",
            ["VendGateRcvdInspection"] = "Vendor Gate Inspection",
            ["VendorBillingList"] = "Vendor Billing List",
            ["ChangeBatchNo"] = "Change Batch No (RM)",
            ["ChangeBatchNoLot"] = "Change Batch No (Lot)",
            ["AuthorizeReceived"] = "Authorize Received Lots",
            ["CreateDispatchList"] = "Create Dispatch List",
            ["DispatchList"] = "Dispatch List",
            ["ProformaList"] = "Proforma List",
            ["ShippingInstructions"] = "Shipping Instructions",
            ["VoucherCreationApproval"] = "Voucher Creation Approval",
            ["LotDeletionApproval"] = "Lot Deletion Approval",
            ["IssuanceDeletionApproval"] = "Issuance Deletion Approval",
            ["SkipProcessApproval"] = "Skip Process Approval"
        };

        private static readonly Lazy<(Dictionary<string, string> Exact, List<(string[] Segments, int StaticCount, string Caption)> Parameterized)> RouteCache = new(BuildCache);

        private static (Dictionary<string, string> Exact, List<(string[] Segments, int StaticCount, string Caption)> Parameterized) BuildCache()
        {
            var exact = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var parameterized = new List<(string[] Segments, int StaticCount, string Caption)>();

            try
            {
                var assembly = typeof(AuditScreenRegistry).Assembly;
                foreach (var type in assembly.GetTypes())
                {
                    var routeAttrs = type.GetCustomAttributes<RouteAttribute>(inherit: false);
                    if (!routeAttrs.Any()) continue;

                    string caption = FriendlyOverrides.TryGetValue(type.Name, out var friendly)
                        ? friendly
                        : HumanizeIdentifier(type.Name);

                    foreach (var attr in routeAttrs)
                    {
                        string normalized = NormalizePath(attr.Template);
                        if (string.IsNullOrEmpty(normalized)) continue;

                        if (normalized.Contains('{'))
                        {
                            var segments = normalized.Trim('/').Split('/', StringSplitOptions.RemoveEmptyEntries);
                            int staticCount = segments.Count(s => !s.StartsWith('{'));
                            parameterized.Add((segments, staticCount, caption));
                        }
                        else if (!exact.ContainsKey(normalized))
                        {
                            exact[normalized] = caption;
                        }
                    }
                }

                parameterized = parameterized
                    .OrderByDescending(p => p.StaticCount)
                    .ThenByDescending(p => p.Segments.Length)
                    .ToList();
            }
            catch
            {
                // Keep empty cache on unexpected reflection error
            }

            return (exact, parameterized);
        }

        public static string? Resolve(string? relativeOrFullPath, string? explicitScreenName = null)
        {
            if (!string.IsNullOrWhiteSpace(explicitScreenName))
                return explicitScreenName.Trim();

            if (string.IsNullOrWhiteSpace(relativeOrFullPath))
                return null;

            string normalized = NormalizePath(relativeOrFullPath);
            if (normalized == "/")
                return "Dashboard";

            var (exact, parameterized) = RouteCache.Value;

            if (exact.TryGetValue(normalized, out var exactCaption))
                return exactCaption;

            var inputSegments = normalized.Trim('/').Split('/', StringSplitOptions.RemoveEmptyEntries);
            foreach (var entry in parameterized)
            {
                if (entry.Segments.Length != inputSegments.Length) continue;

                bool matches = true;
                for (int i = 0; i < entry.Segments.Length; i++)
                {
                    string tmpl = entry.Segments[i];
                    if (tmpl.StartsWith('{') && tmpl.EndsWith('}')) continue;
                    if (!string.Equals(tmpl, inputSegments[i], StringComparison.OrdinalIgnoreCase))
                    {
                        matches = false;
                        break;
                    }
                }

                if (matches) return entry.Caption;
            }

            // Fallback: humanize last non-numeric segment
            for (int i = inputSegments.Length - 1; i >= 0; i--)
            {
                string seg = inputSegments[i];
                if (!long.TryParse(seg, out _))
                    return HumanizeIdentifier(seg);
            }

            return null;
        }

        private static string NormalizePath(string raw)
        {
            string path = raw.Trim();

            if (Uri.TryCreate(path, UriKind.Absolute, out var absUri))
            {
                path = absUri.AbsolutePath;
            }

            int qIdx = path.IndexOfAny(new[] { '?', '#' });
            if (qIdx >= 0)
                path = path.Substring(0, qIdx);

            path = path.Trim();
            if (!path.StartsWith('/'))
                path = "/" + path;

            if (path.Length > 1)
                path = path.TrimEnd('/');

            return path.ToLowerInvariant();
        }

        public static string HumanizeIdentifier(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return string.Empty;

            string s = name.Trim();
            if (s.StartsWith("frm", StringComparison.Ordinal) && s.Length > 3 && char.IsUpper(s[3]))
                s = s.Substring(3);

            s = s.Replace('_', ' ').Replace('-', ' ');
            s = Regex.Replace(s, @"(?<=[a-z0-9])(?=[A-Z])", " ");
            s = Regex.Replace(s, @"(?<=[A-Z])(?=[A-Z][a-z])", " ");

            var parts = s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length; i++)
            {
                if (Acronyms.Contains(parts[i]))
                {
                    parts[i] = parts[i].ToUpperInvariant();
                }
                else if (parts[i].Length > 0 && parts[i].All(char.IsLower))
                {
                    parts[i] = char.ToUpperInvariant(parts[i][0]) + (parts[i].Length > 1 ? parts[i].Substring(1) : string.Empty);
                }
            }

            return string.Join(" ", parts);
        }
    }
}
