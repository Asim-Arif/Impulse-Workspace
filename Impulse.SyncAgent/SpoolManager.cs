using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using DataAccessLibrary.Models.ViewModels.Payroll;

namespace Impulse.SyncAgent
{
    /// <summary>
    /// Durable write-ahead local disk spool for biometric punch batches.
    /// Guarantees zero data loss across VPS timeouts, internet outages, or restarts,
    /// and enforces strict FIFO chronological delivery via timestamp-prefixed filenames.
    /// </summary>
    public sealed class SpoolManager
    {
        private static readonly JsonSerializerOptions JsonOptions = new()
        {
            WriteIndented = true,
            PropertyNameCaseInsensitive = true
        };

        private readonly string _pendingDir;
        private readonly string _archiveDir;
        private readonly string _quarantineDir;

        public string PendingDirectory => _pendingDir;
        public string ArchiveDirectory => _archiveDir;

        public SpoolManager(string baseDirectory)
        {
            _pendingDir = Path.Combine(baseDirectory, "pending_sync");
            _archiveDir = Path.Combine(baseDirectory, "sent_archive");
            _quarantineDir = Path.Combine(baseDirectory, "quarantine");

            Directory.CreateDirectory(_pendingDir);
            Directory.CreateDirectory(_archiveDir);
            Directory.CreateDirectory(_quarantineDir);
        }

        /// <summary>
        /// Atomically writes a punch batch to pending_sync\ using WriteThrough + flush-to-disk + atomic rename.
        /// Throws on any I/O failure so the caller NEVER clears the ZKTeco machine if spooling fails.
        /// </summary>
        public string WritePendingSpool(BiometricAgentReadResult payload)
        {
            Directory.CreateDirectory(_pendingDir);

            string safeReqId = SanitizeFilePart(string.IsNullOrWhiteSpace(payload.RequestId)
                ? Guid.NewGuid().ToString("N")
                : payload.RequestId);

            string fileName = $"{DateTime.UtcNow:yyyyMMdd_HHmmssfff}_{safeReqId}.json";
            string finalPath = Path.Combine(_pendingDir, fileName);
            string tempPath = finalPath + ".tmp";

            byte[] jsonBytes = JsonSerializer.SerializeToUtf8Bytes(payload, JsonOptions);
            if (jsonBytes.Length == 0)
                throw new IOException("Serialized biometric spool payload was empty.");

            try
            {
                using (var fs = new FileStream(
                    tempPath,
                    FileMode.Create,
                    FileAccess.Write,
                    FileShare.None,
                    bufferSize: 4096,
                    options: FileOptions.WriteThrough))
                {
                    fs.Write(jsonBytes, 0, jsonBytes.Length);
                    fs.Flush(flushToDisk: true);
                }

                var info = new FileInfo(tempPath);
                if (!info.Exists || info.Length != jsonBytes.Length)
                {
                    throw new IOException($"Spool verification failed (expected {jsonBytes.Length} bytes, got {info.Length}).");
                }

                File.Move(tempPath, finalPath, overwrite: true);
                return finalPath;
            }
            catch
            {
                try
                {
                    if (File.Exists(tempPath)) File.Delete(tempPath);
                }
                catch { }
                throw;
            }
        }

        /// <summary>
        /// Updates an already-spooled file atomically (e.g., to record ClearLogsSucceeded after ClearGLog).
        /// Non-fatal if it fails because the original punch data is already durably saved.
        /// </summary>
        public void TryUpdateSpoolMetadata(string spoolFilePath, BiometricAgentReadResult updatedPayload)
        {
            if (string.IsNullOrWhiteSpace(spoolFilePath) || !File.Exists(spoolFilePath))
                return;

            string tempPath = spoolFilePath + ".upd.tmp";
            try
            {
                byte[] jsonBytes = JsonSerializer.SerializeToUtf8Bytes(updatedPayload, JsonOptions);
                using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None, 4096, FileOptions.WriteThrough))
                {
                    fs.Write(jsonBytes, 0, jsonBytes.Length);
                    fs.Flush(flushToDisk: true);
                }
                File.Move(tempPath, spoolFilePath, overwrite: true);
            }
            catch
            {
                try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
            }
        }

        /// <summary>
        /// Returns all pending spool files in strict ascending chronological (FIFO) order.
        /// </summary>
        public List<string> GetPendingSpoolFiles()
        {
            if (!Directory.Exists(_pendingDir))
                return new List<string>();

            return Directory.GetFiles(_pendingDir, "*.json")
                .OrderBy(f => Path.GetFileName(f), StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>
        /// Reads a pending spool file. If the file is corrupted/unreadable JSON, moves it to quarantine\
        /// so it never blocks subsequent valid batches forever.
        /// </summary>
        public bool TryReadSpoolFile(string filePath, out BiometricAgentReadResult? payload, out string? error)
        {
            payload = null;
            error = null;

            try
            {
                string json = File.ReadAllText(filePath);
                payload = JsonSerializer.Deserialize<BiometricAgentReadResult>(json, JsonOptions);
                if (payload == null)
                {
                    error = "Deserialized spool payload was null.";
                    QuarantineCorruptFile(filePath, error);
                    return false;
                }
                return true;
            }
            catch (JsonException jex)
            {
                error = $"Corrupt spool JSON: {jex.Message}";
                QuarantineCorruptFile(filePath, error);
                return false;
            }
            catch (Exception ex)
            {
                // Transient file-lock / I/O error: keep in pending_sync and retry later
                error = ex.Message;
                return false;
            }
        }

        /// <summary>
        /// Moves an acknowledged spool file from pending_sync\ into sent_archive\yyyy-MM\.
        /// Also prunes archived files older than 60 days.
        /// </summary>
        public void ArchiveSpoolFile(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return;

            try
            {
                string monthFolder = Path.Combine(_archiveDir, DateTime.Now.ToString("yyyy-MM"));
                Directory.CreateDirectory(monthFolder);

                string destPath = Path.Combine(monthFolder, Path.GetFileName(filePath));
                File.Move(filePath, destPath, overwrite: true);

                PruneOldArchives(daysToKeep: 60);
            }
            catch
            {
                // If move fails (e.g., transient AV lock), leave file; server-side dedup protects against safe retry
            }
        }

        private void QuarantineCorruptFile(string filePath, string reason)
        {
            try
            {
                Directory.CreateDirectory(_quarantineDir);
                string fileName = Path.GetFileName(filePath);
                string destPath = Path.Combine(_quarantineDir, fileName);
                File.Move(filePath, destPath, overwrite: true);
                File.WriteAllText(destPath + ".error.txt", $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {reason}");
            }
            catch { }
        }

        private void PruneOldArchives(int daysToKeep)
        {
            try
            {
                DateTime cutoff = DateTime.UtcNow.AddDays(-daysToKeep);
                foreach (var file in Directory.GetFiles(_archiveDir, "*.json", SearchOption.AllDirectories))
                {
                    if (File.GetLastWriteTimeUtc(file) < cutoff)
                    {
                        try { File.Delete(file); } catch { }
                    }
                }
            }
            catch { }
        }

        private static string SanitizeFilePart(string raw)
        {
            var chars = raw.Where(c => char.IsLetterOrDigit(c) || c == '-' || c == '_').ToArray();
            return chars.Length > 0 ? new string(chars) : Guid.NewGuid().ToString("N");
        }
    }
}
