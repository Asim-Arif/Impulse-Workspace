using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using DataAccessLibrary.Models.Setup;

namespace Impulse.Services.Setup
{
    public static class AuditDiffHelper
    {
        private static readonly string[] ExcludedNameTokens =
        {
            "password", "pwd", "secret", "token", "salt", "hash",
            "pic", "photo", "image", "signature", "avatar", "base64"
        };

        private static readonly JsonSerializerOptions SerializerOptions = new()
        {
            WriteIndented = false
        };

        public static bool ShouldExcludeProperty(PropertyInfo prop)
        {
            if (!prop.CanRead || prop.GetIndexParameters().Length > 0) return true;

            var type = Nullable.GetUnderlyingType(prop.PropertyType) ?? prop.PropertyType;
            if (type == typeof(byte[]) || typeof(System.IO.Stream).IsAssignableFrom(type)) return true;

            var nameLower = prop.Name.ToLowerInvariant();
            foreach (var token in ExcludedNameTokens)
            {
                if (nameLower.Contains(token, StringComparison.Ordinal)) return true;
            }

            // Skip complex collections unless they are dictionaries of simple values
            if (type != typeof(string) && typeof(IEnumerable).IsAssignableFrom(type) && !typeof(IDictionary).IsAssignableFrom(type))
            {
                return true;
            }

            // Only include primitives, strings, decimals, dates, enums, guids
            return !(type.IsPrimitive ||
                     type.IsEnum ||
                     type == typeof(string) ||
                     type == typeof(decimal) ||
                     type == typeof(DateTime) ||
                     type == typeof(DateTimeOffset) ||
                     type == typeof(DateOnly) ||
                     type == typeof(TimeOnly) ||
                     type == typeof(TimeSpan) ||
                     type == typeof(Guid));
        }

        public static Dictionary<string, object?> ExtractSnapshot(object? obj)
        {
            var dict = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            if (obj == null) return dict;

            if (obj is IDictionary<string, object?> strDict)
            {
                foreach (var kv in strDict)
                {
                    if (!IsExcludedKeyName(kv.Key))
                    {
                        dict[kv.Key] = NormalizeValue(kv.Value);
                    }
                }
                return dict;
            }

            var props = obj.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance);
            foreach (var prop in props)
            {
                if (ShouldExcludeProperty(prop)) continue;
                try
                {
                    dict[prop.Name] = NormalizeValue(prop.GetValue(obj));
                }
                catch
                {
                    // Skip unreadable computed properties
                }
            }

            return dict;
        }

        public static string? SerializeSnapshot(object? obj)
        {
            if (obj == null) return null;
            var snap = ExtractSnapshot(obj);
            return snap.Count == 0 ? null : JsonSerializer.Serialize(snap, SerializerOptions);
        }

        public static (string? OldJson, string? NewJson, int ChangedCount) ComputeDiff(object? oldObj, object? newObj)
        {
            var oldSnap = ExtractSnapshot(oldObj);
            var newSnap = ExtractSnapshot(newObj);

            var oldDiff = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            var newDiff = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

            var allKeys = new HashSet<string>(oldSnap.Keys, StringComparer.OrdinalIgnoreCase);
            foreach (var k in newSnap.Keys) allKeys.Add(k);

            foreach (var key in allKeys)
            {
                oldSnap.TryGetValue(key, out var oldVal);
                newSnap.TryGetValue(key, out var newVal);

                string oldStr = FormatComparable(oldVal);
                string newStr = FormatComparable(newVal);

                if (!string.Equals(oldStr, newStr, StringComparison.Ordinal))
                {
                    oldDiff[key] = oldVal;
                    newDiff[key] = newVal;
                }
            }

            if (oldDiff.Count == 0)
            {
                return (null, null, 0);
            }

            return (
                JsonSerializer.Serialize(oldDiff, SerializerOptions),
                JsonSerializer.Serialize(newDiff, SerializerOptions),
                oldDiff.Count
            );
        }

        public static List<AuditFieldDiffItem> ParseDiffRows(string? oldJson, string? newJson)
        {
            var oldMap = ParseFlatJson(oldJson);
            var newMap = ParseFlatJson(newJson);

            var allKeys = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var k in oldMap.Keys)
            {
                if (seen.Add(k)) allKeys.Add(k);
            }
            foreach (var k in newMap.Keys)
            {
                if (seen.Add(k)) allKeys.Add(k);
            }

            var rows = new List<AuditFieldDiffItem>(allKeys.Count);
            foreach (var key in allKeys)
            {
                oldMap.TryGetValue(key, out var oldVal);
                newMap.TryGetValue(key, out var newVal);
                rows.Add(new AuditFieldDiffItem
                {
                    FieldName = key,
                    OldValue = oldVal,
                    NewValue = newVal
                });
            }
            return rows;
        }

        private static Dictionary<string, string?> ParseFlatJson(string? json)
        {
            var map = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrWhiteSpace(json)) return map;

            try
            {
                using var doc = JsonDocument.Parse(json);
                if (doc.RootElement.ValueKind == JsonValueKind.Object)
                {
                    foreach (var prop in doc.RootElement.EnumerateObject())
                    {
                        map[prop.Name] = prop.Value.ValueKind switch
                        {
                            JsonValueKind.Null => null,
                            JsonValueKind.String => prop.Value.GetString(),
                            JsonValueKind.True => "True",
                            JsonValueKind.False => "False",
                            _ => prop.Value.GetRawText()
                        };
                    }
                }
            }
            catch
            {
                // Ignore malformed JSON
            }
            return map;
        }

        private static bool IsExcludedKeyName(string key)
        {
            var lower = key.ToLowerInvariant();
            foreach (var token in ExcludedNameTokens)
            {
                if (lower.Contains(token, StringComparison.Ordinal)) return true;
            }
            return false;
        }

        private static object? NormalizeValue(object? val)
        {
            if (val == null) return null;
            if (val is string s) return s.Trim();
            if (val is double d) return (double.IsNaN(d) || double.IsInfinity(d)) ? null : d;
            if (val is float f) return (float.IsNaN(f) || float.IsInfinity(f)) ? null : f;
            if (val is DateTime dt) return dt == DateTime.MinValue ? null : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            if (val is DateTimeOffset dto) return dto.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            if (val is Enum e) return e.ToString();
            return val;
        }

        private static string FormatComparable(object? val)
        {
            if (val == null) return string.Empty;
            if (val is decimal dec) return dec.ToString("G29", CultureInfo.InvariantCulture);
            if (val is double dbl) return dbl.ToString("G15", CultureInfo.InvariantCulture);
            if (val is float flt) return flt.ToString("G7", CultureInfo.InvariantCulture);
            if (val is bool b) return b ? "true" : "false";
            return Convert.ToString(val, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty;
        }
    }
}
