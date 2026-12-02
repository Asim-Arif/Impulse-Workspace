using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;

namespace Impulse.Services
{
    public class ActiveCircuitInfo
    {
        public string CircuitId { get; set; } = string.Empty;
        public string UserName { get; set; } = "Anonymous";
        public string IpAddress { get; set; } = "Unknown";
        public string Browser { get; set; } = "Unknown";
        public string CurrentPage { get; set; } = "/";
        public DateTime ConnectedAt { get; set; } = DateTime.Now;
        public DateTime LastActivityAt { get; set; } = DateTime.Now;
        public bool IsConnected { get; set; } = true;

        public string StatusText => IsConnected ? "Online" : "Reconnecting";
    }

    public interface IActiveCircuitTracker
    {
        event Action? OnChanged;

        void Register(ActiveCircuitInfo info);
        void UpdateConnectionState(string circuitId, bool isConnected, string? userName = null);
        void UpdateLocation(string circuitId, string currentPage);
        void TouchActivity(string circuitId, string? userName = null);
        void Remove(string circuitId);

        IReadOnlyList<ActiveCircuitInfo> GetActiveCircuits();
        int ConnectedTabCount { get; }
        int ConnectedUserCount { get; }
    }

    public class ActiveCircuitTracker : IActiveCircuitTracker
    {
        private readonly ConcurrentDictionary<string, ActiveCircuitInfo> _circuits = new(StringComparer.Ordinal);

        public event Action? OnChanged;

        public void Register(ActiveCircuitInfo info)
        {
            _circuits[info.CircuitId] = info;
            NotifyChanged();
        }

        public void UpdateConnectionState(string circuitId, bool isConnected, string? userName = null)
        {
            if (_circuits.TryGetValue(circuitId, out var info))
            {
                info.IsConnected = isConnected;
                info.LastActivityAt = DateTime.Now;
                if (!string.IsNullOrWhiteSpace(userName))
                {
                    info.UserName = userName;
                }
                NotifyChanged();
            }
        }

        public void UpdateLocation(string circuitId, string currentPage)
        {
            if (_circuits.TryGetValue(circuitId, out var info))
            {
                info.CurrentPage = currentPage;
                info.LastActivityAt = DateTime.Now;
                NotifyChanged();
            }
        }

        public void TouchActivity(string circuitId, string? userName = null)
        {
            if (_circuits.TryGetValue(circuitId, out var info))
            {
                var now = DateTime.Now;
                bool userChanged = !string.IsNullOrWhiteSpace(userName)
                    && !string.Equals(info.UserName, userName, StringComparison.OrdinalIgnoreCase);

                if (userChanged)
                {
                    info.UserName = userName!;
                }

                // Throttle UI notifications for routine click activity to once every 10 seconds
                bool shouldNotify = userChanged || (now - info.LastActivityAt).TotalSeconds >= 10;
                info.LastActivityAt = now;

                if (shouldNotify)
                {
                    NotifyChanged();
                }
            }
        }

        public void Remove(string circuitId)
        {
            if (_circuits.TryRemove(circuitId, out _))
            {
                NotifyChanged();
            }
        }

        public IReadOnlyList<ActiveCircuitInfo> GetActiveCircuits()
        {
            return _circuits.Values
                .Select(c => new ActiveCircuitInfo
                {
                    CircuitId = c.CircuitId,
                    UserName = c.UserName,
                    IpAddress = c.IpAddress,
                    Browser = c.Browser,
                    CurrentPage = c.CurrentPage,
                    ConnectedAt = c.ConnectedAt,
                    LastActivityAt = c.LastActivityAt,
                    IsConnected = c.IsConnected
                })
                .OrderByDescending(c => c.IsConnected)
                .ThenByDescending(c => c.LastActivityAt)
                .ToList();
        }

        public int ConnectedTabCount => _circuits.Values.Count(c => c.IsConnected);

        public int ConnectedUserCount => _circuits.Values
            .Where(c => c.IsConnected)
            .Select(c => c.UserName)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Count();

        private void NotifyChanged()
        {
            try
            {
                OnChanged?.Invoke();
            }
            catch
            {
                // Ignore subscriber disposal races
            }
        }
    }
}
