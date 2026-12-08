using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Payroll;
using Microsoft.AspNetCore.SignalR.Client;
using Microsoft.Extensions.Configuration;

namespace Impulse.SyncAgent
{
    internal class Program
    {
        // Win32 Console QuickEdit disable constants
        private const int STD_INPUT_HANDLE = -10;
        private const uint ENABLE_QUICK_EDIT_MODE = 0x0040;
        private const uint ENABLE_EXTENDED_FLAGS = 0x0080;

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GetStdHandle(int nStdHandle);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);

        // Serializes ALL ZKTeco COM access and spool uploads (STA COM safety + strict FIFO order)
        private static readonly SemaphoreSlim WorkLock = new(1, 1);

        private static async Task Main(string[] args)
        {
            // Prevent accidental clicks inside the console window from freezing the Sync Agent
            bool quickEditDisabled = TryDisableConsoleQuickEdit();

            Console.Title = "Impulse Biometric Sync Agent";
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("=============================================================");
            Console.WriteLine("           IMPULSE BIOMETRIC SYNC AGENT                      ");
            Console.WriteLine("   Bridges Cloud VPS with Local Office Attendance Machines    ");
            Console.WriteLine("=============================================================");
            Console.ResetColor();

            // Load configuration
            var config = new ConfigurationBuilder()
                .SetBasePath(AppContext.BaseDirectory)
                .AddJsonFile("appsettings.json", optional: false, reloadOnChange: true)
                .Build();

            string serverUrl = config["SyncAgent:ServerUrl"] ?? "http://localhost:5000/hubs/biometric-agent";
            string clientKey = (config["SyncAgent:ClientKey"] ?? "Default").Trim();
            if (string.IsNullOrWhiteSpace(clientKey)) clientKey = "Default";
            string locationName = config["SyncAgent:LocationName"] ?? Environment.MachineName;
            string apiKey = (config["SyncAgent:ApiKey"] ?? string.Empty).Trim();

            // Prevent accidental double-launch from causing duplicate connections / spool races
            using Mutex? instanceMutex = TryAcquireSingleInstanceMutex(clientKey, out bool isFirstInstance);
            if (!isFirstInstance)
            {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine($"[BLOCKED] Another instance of Impulse Biometric Sync Agent is already running for ClientKey '{clientKey}'.");
                Console.WriteLine("Close the existing window first before launching a new one.");
                Console.ResetColor();
                await Task.Delay(4000);
                return;
            }

            var spoolManager = new SpoolManager(AppContext.BaseDirectory);
            int initialPending = spoolManager.GetPendingSpoolFiles().Count;

            Console.WriteLine($"Server URL:     {serverUrl}");
            Console.WriteLine($"Client Key:     {clientKey}");
            Console.WriteLine($"Office Station: {locationName}");
            Console.WriteLine($"QuickEdit Mode: {(quickEditDisabled ? "Disabled (Freeze-Safe)" : "Not Applicable / Non-Interactive")}");
            Console.WriteLine($"Safety Spool:   {spoolManager.PendingDirectory} ({initialPending} pending)");
            Console.WriteLine("-------------------------------------------------------------");

            var connection = new HubConnectionBuilder()
                .WithUrl(serverUrl, options =>
                {
                    if (!string.IsNullOrEmpty(apiKey))
                    {
                        options.Headers["X-SyncAgent-Key"] = apiKey;
                    }
                })
                .WithAutomaticReconnect(new[]
                {
                    TimeSpan.Zero,
                    TimeSpan.FromSeconds(2),
                    TimeSpan.FromSeconds(5),
                    TimeSpan.FromSeconds(10),
                    TimeSpan.FromSeconds(30)
                })
                .Build();

            // Generous timeouts so large morning batches never drop mid-ACK
            connection.ServerTimeout = TimeSpan.FromMinutes(3);
            connection.KeepAliveInterval = TimeSpan.FromSeconds(15);

            var cts = new CancellationTokenSource();
            Console.CancelKeyPress += (s, e) =>
            {
                e.Cancel = true;
                cts.Cancel();
            };

            connection.Reconnecting += error =>
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Connection lost. Reconnecting... ({error?.Message})");
                Console.ResetColor();
                return Task.CompletedTask;
            };

            connection.Reconnected += async connectionId =>
            {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Reconnected! Re-registering with server...");
                Console.ResetColor();
                try
                {
                    await connection.InvokeAsync("RegisterAgent", clientKey, locationName);
                    await FlushPendingSpoolsWithLockAsync(connection, spoolManager, cts.Token);
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Failed to re-register or flush spool: {ex.Message}");
                    Console.ResetColor();
                }
            };

            connection.Closed += async error =>
            {
                if (cts.IsCancellationRequested) return;
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Connection closed ({error?.Message ?? "no details"}). Retrying in 5 seconds...");
                Console.ResetColor();
                try
                {
                    await Task.Delay(5000, cts.Token);
                    await StartConnectionWithRetryAsync(connection, clientKey, locationName, cts.Token);
                    await FlushPendingSpoolsWithLockAsync(connection, spoolManager, cts.Token);
                }
                catch (OperationCanceledException) { }
            };

            // Handle read commands from VPS (strictly serialized + FIFO spool-first)
            connection.On<BiometricAgentReadCommand>("ExecuteRead", async cmd =>
            {
                await WorkLock.WaitAsync(cts.Token);
                try
                {
                    Console.ForegroundColor = ConsoleColor.White;
                    Console.WriteLine($"\n[{DateTime.Now:HH:mm:ss}] [READ REQUEST] Target: {cmd.IPAddress}:{cmd.PortNo} (MachineNo={cmd.MachineNo}, ClearLogs={cmd.ClearLogs}, Req={cmd.RequestId})");
                    Console.ResetColor();

                    // Step 1: Drain any older pending spool files in strict FIFO order FIRST
                    bool olderSpoolsCleared = await FlushPendingSpoolsUnlockedAsync(connection, spoolManager, cts.Token);
                    if (!olderSpoolsCleared)
                    {
                        string blockedMsg = "Older spooled attendance batches have not synced to server yet. Machine logs were preserved safely; retry will continue automatically.";
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [DEFERRED] {blockedMsg}");
                        Console.ResetColor();

                        try
                        {
                            await connection.InvokeAsync<BiometricBatchAck>("ReportReadResult", new BiometricAgentReadResult
                            {
                                RequestId = cmd.RequestId,
                                Success = false,
                                ErrorMessage = blockedMsg,
                                ClientKey = clientKey,
                                IPAddress = cmd.IPAddress,
                                MachineNo = cmd.MachineNo,
                                UserName = cmd.UserName,
                                ComputerName = cmd.ComputerName,
                                ReadStartTime = DateTime.Now,
                                ReadEndTime = DateTime.Now
                            });
                        }
                        catch { }
                        return;
                    }

                    // Step 2: Execute atomic local LAN Read -> Write-Ahead Spool -> ClearGLog on a dedicated STA thread
                    BiometricAgentReadResult? spooledPayload = null;
                    ZkReadOutcome outcome = await RunOnStaThreadAsync(() =>
                        ZkComReader.ReadAndSpoolPunches(
                            cmd.IPAddress,
                            cmd.MachineNo,
                            cmd.PortNo,
                            cmd.Prefix,
                            cmd.ClearLogs,
                            writeSpoolBeforeClear: (punches, skippedRaw, readStart, readEnd) =>
                            {
                                spooledPayload = new BiometricAgentReadResult
                                {
                                    RequestId = cmd.RequestId,
                                    Success = true,
                                    Punches = punches,
                                    SkippedRawEntries = skippedRaw,
                                    ClientKey = clientKey,
                                    IPAddress = cmd.IPAddress,
                                    MachineNo = cmd.MachineNo,
                                    UserName = cmd.UserName,
                                    ComputerName = cmd.ComputerName,
                                    ReadStartTime = readStart,
                                    ReadEndTime = readEnd,
                                    ClearLogsRequested = cmd.ClearLogs,
                                    ClearLogsSucceeded = false,
                                    IsSpoolRetry = false
                                };
                                return spoolManager.WritePendingSpool(spooledPayload);
                            }));

                    var resultPayload = spooledPayload ?? new BiometricAgentReadResult
                    {
                        RequestId = cmd.RequestId,
                        Success = outcome.Success,
                        ErrorMessage = outcome.Error,
                        Punches = outcome.Punches,
                        SkippedRawEntries = outcome.SkippedRawEntries,
                        ClientKey = clientKey,
                        IPAddress = cmd.IPAddress,
                        MachineNo = cmd.MachineNo,
                        UserName = cmd.UserName,
                        ComputerName = cmd.ComputerName,
                        ReadStartTime = outcome.ReadStartTime,
                        ReadEndTime = outcome.ReadEndTime,
                        ClearLogsRequested = outcome.ClearLogsRequested,
                        ClearLogsSucceeded = outcome.ClearLogsSucceeded,
                        IsSpoolRetry = false
                    };

                    resultPayload.Success = outcome.Success;
                    resultPayload.ErrorMessage = outcome.Error;
                    resultPayload.ClearLogsSucceeded = outcome.ClearLogsSucceeded;
                    resultPayload.ReadEndTime = outcome.ReadEndTime;

                    if (!string.IsNullOrEmpty(outcome.SpoolFilePath) && outcome.ClearLogsSucceeded)
                    {
                        spoolManager.TryUpdateSpoolMetadata(outcome.SpoolFilePath, resultPayload);
                    }

                    if (outcome.Success)
                    {
                        Console.ForegroundColor = ConsoleColor.Green;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [READ OK] {outcome.Punches.Count} punch(es) from {cmd.IPAddress}. Uploading to server...");
                        Console.ResetColor();
                    }
                    else
                    {
                        Console.ForegroundColor = ConsoleColor.Red;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [FAILED] {outcome.Error}");
                        Console.ResetColor();
                    }

                    // Step 3: Upload and wait for TRUE server SQL-commit acknowledgement via InvokeAsync
                    try
                    {
                        var ack = await connection.InvokeAsync<BiometricBatchAck>("ReportReadResult", resultPayload, cts.Token);
                        if (ack != null && ack.Accepted)
                        {
                            if (!string.IsNullOrEmpty(outcome.SpoolFilePath))
                            {
                                spoolManager.ArchiveSpoolFile(outcome.SpoolFilePath);
                            }

                            Console.ForegroundColor = ack.Success ? ConsoleColor.Green : ConsoleColor.Yellow;
                            string label = ack.Success ? "SERVER ACK" : "SERVER LOGGED FAILURE";
                            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [{label}] {ack.Message}");
                            Console.ResetColor();
                        }
                        else
                        {
                            Console.ForegroundColor = ConsoleColor.Yellow;
                            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [NOT ACK'D] Server could not commit batch ({ack?.ErrorMessage ?? "no ack"}). Spool preserved for automatic retry.");
                            Console.ResetColor();
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [UPLOAD DEFERRED] Could not confirm server ACK ({ex.Message}). Spool preserved safely in pending_sync\\ for automatic retry.");
                        Console.ResetColor();
                    }
                }
                catch (OperationCanceledException) { }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [ERROR] Unhandled error during ExecuteRead: {ex.Message}");
                    Console.ResetColor();
                }
                finally
                {
                    WorkLock.Release();
                }
            });

            // Start initial connection and flush any pending spools left over from before restart
            await StartConnectionWithRetryAsync(connection, clientKey, locationName, cts.Token);
            await FlushPendingSpoolsWithLockAsync(connection, spoolManager, cts.Token);

            // Background periodic spool retry loop (every 30 seconds)
            _ = Task.Run(async () =>
            {
                while (!cts.IsCancellationRequested)
                {
                    try
                    {
                        await Task.Delay(TimeSpan.FromSeconds(30), cts.Token);
                        if (connection.State == HubConnectionState.Connected && spoolManager.GetPendingSpoolFiles().Count > 0)
                        {
                            await FlushPendingSpoolsWithLockAsync(connection, spoolManager, cts.Token);
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        break;
                    }
                    catch (Exception ex)
                    {
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [RETRY TIMER] {ex.Message}");
                        Console.ResetColor();
                    }
                }
            }, cts.Token);

            Console.WriteLine("\n[STATUS] Agent is ready and listening. You can minimize this window.");
            Console.WriteLine("Press Ctrl+C to stop.\n");

            try
            {
                await Task.Delay(Timeout.Infinite, cts.Token);
            }
            catch (TaskCanceledException)
            {
                Console.WriteLine("Shutting down agent...");
            }
            finally
            {
                try { await connection.DisposeAsync(); } catch { }
            }
        }

        private static async Task<bool> FlushPendingSpoolsWithLockAsync(HubConnection connection, SpoolManager spoolManager, CancellationToken ct)
        {
            await WorkLock.WaitAsync(ct);
            try
            {
                return await FlushPendingSpoolsUnlockedAsync(connection, spoolManager, ct);
            }
            finally
            {
                WorkLock.Release();
            }
        }

        /// <summary>
        /// Uploads all pending spool files in strict ascending FIFO order.
        /// Stops immediately on the first unacknowledged/failed file so later batches NEVER overtake earlier ones.
        /// </summary>
        private static async Task<bool> FlushPendingSpoolsUnlockedAsync(HubConnection connection, SpoolManager spoolManager, CancellationToken ct)
        {
            var pendingFiles = spoolManager.GetPendingSpoolFiles();
            if (pendingFiles.Count == 0)
                return true;

            if (connection.State != HubConnectionState.Connected)
                return false;

            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [SPOOL] Draining {pendingFiles.Count} pending batch(es) in FIFO order...");
            Console.ResetColor();

            foreach (var filePath in pendingFiles)
            {
                string fileName = Path.GetFileName(filePath);
                if (!spoolManager.TryReadSpoolFile(filePath, out var payload, out var readErr))
                {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [SPOOL ERROR] {fileName}: {readErr}");
                    Console.ResetColor();

                    // If corrupt JSON, SpoolManager already moved it to quarantine\; continue to next valid file.
                    // If still exists (transient I/O lock), stop here to preserve FIFO order.
                    if (File.Exists(filePath))
                        return false;
                    continue;
                }

                if (payload == null) continue;
                payload.IsSpoolRetry = true;

                try
                {
                    var ack = await connection.InvokeAsync<BiometricBatchAck>("ReportReadResult", payload, ct);
                    if (ack != null && ack.Accepted)
                    {
                        spoolManager.ArchiveSpoolFile(filePath);
                        Console.ForegroundColor = ConsoleColor.Green;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [SPOOL SYNCED] {fileName} -> {ack.Message}");
                        Console.ResetColor();
                    }
                    else
                    {
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [SPOOL DEFERRED] {fileName}: Server returned not-accepted ({ack?.ErrorMessage ?? "no ack"}). Will retry.");
                        Console.ResetColor();
                        return false; // Preserve strict FIFO
                    }
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] [SPOOL RETRY LATER] {fileName}: {ex.Message}");
                    Console.ResetColor();
                    return false; // Preserve strict FIFO
                }
            }

            return true;
        }

        private static async Task StartConnectionWithRetryAsync(HubConnection connection, string clientKey, string locationName, CancellationToken ct)
        {
            while (!ct.IsCancellationRequested)
            {
                try
                {
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Connecting to Impulse server...");
                    await connection.StartAsync(ct);
                    await connection.InvokeAsync("RegisterAgent", clientKey, locationName, ct);
                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] CONNECTED! Registered as '{clientKey}' ({locationName}).");
                    Console.ResetColor();
                    break;
                }
                catch (OperationCanceledException)
                {
                    break;
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Connect attempt failed: {ex.Message}. Retrying in 5 seconds...");
                    Console.ResetColor();
                    try { await Task.Delay(5000, ct); } catch (OperationCanceledException) { break; }
                }
            }
        }

        /// <summary>
        /// Runs ZKTeco zkemkeeper COM interop on a dedicated STA thread (required by STA COM components).
        /// </summary>
        private static Task<T> RunOnStaThreadAsync<T>(Func<T> func)
        {
            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            var thread = new Thread(() =>
            {
                try
                {
                    tcs.SetResult(func());
                }
                catch (Exception ex)
                {
                    tcs.SetException(ex);
                }
            })
            {
                IsBackground = true,
                Name = "ZkComStaWorker"
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            return tcs.Task;
        }

        /// <summary>
        /// Disables Windows Console QuickEdit Mode so clicking inside the console window can never freeze the Sync Agent.
        /// </summary>
        private static bool TryDisableConsoleQuickEdit()
        {
            try
            {
                if (Console.IsInputRedirected)
                    return false;

                IntPtr consoleHandle = GetStdHandle(STD_INPUT_HANDLE);
                if (consoleHandle == IntPtr.Zero || consoleHandle == new IntPtr(-1))
                    return false;

                if (!GetConsoleMode(consoleHandle, out uint consoleMode))
                    return false;

                consoleMode &= ~ENABLE_QUICK_EDIT_MODE;
                consoleMode |= ENABLE_EXTENDED_FLAGS;

                return SetConsoleMode(consoleHandle, consoleMode);
            }
            catch
            {
                return false;
            }
        }

        private static Mutex? TryAcquireSingleInstanceMutex(string clientKey, out bool createdNew)
        {
            string safeKey = new string(clientKey.Where(c => char.IsLetterOrDigit(c) || c == '_' || c == '-').ToArray());
            if (string.IsNullOrEmpty(safeKey)) safeKey = "Default";

            try
            {
                return new Mutex(initiallyOwned: true, name: $@"Global\ImpulseBiometricSyncAgent_{safeKey}", createdNew: out createdNew);
            }
            catch (UnauthorizedAccessException)
            {
                return new Mutex(initiallyOwned: true, name: $@"Local\ImpulseBiometricSyncAgent_{safeKey}", createdNew: out createdNew);
            }
        }
    }
}
