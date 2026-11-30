using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

namespace Impulse.Shared.Components
{
    public class TableSortState
    {
        public string? SortColumn { get; private set; }
        public bool IsDescending { get; private set; }

        public void Toggle(string column)
        {
            if (string.Equals(SortColumn, column, StringComparison.OrdinalIgnoreCase))
            {
                IsDescending = !IsDescending;
            }
            else
            {
                SortColumn = column;
                IsDescending = false;
            }
        }

        public void Reset()
        {
            SortColumn = null;
            IsDescending = false;
        }
    }

    public static class TableSortExtensions
    {
        private static readonly ConcurrentDictionary<(Type, string), PropertyInfo?> _propCache = new();

        public static IEnumerable<T> ApplySort<T>(this IEnumerable<T> source, TableSortState? state)
        {
            if (source == null || state == null || string.IsNullOrWhiteSpace(state.SortColumn))
                return source;

            var prop = _propCache.GetOrAdd(
                (typeof(T), state.SortColumn),
                key => key.Item1.GetProperty(key.Item2, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase));

            if (prop == null)
                return source;

            if (prop.PropertyType == typeof(string))
            {
                return state.IsDescending
                    ? source.OrderByDescending(x => prop.GetValue(x) as string ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                    : source.OrderBy(x => prop.GetValue(x) as string ?? string.Empty, StringComparer.OrdinalIgnoreCase);
            }

            return state.IsDescending
                ? source.OrderByDescending(x => prop.GetValue(x))
                : source.OrderBy(x => prop.GetValue(x));
        }
    }
}
