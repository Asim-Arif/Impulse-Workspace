using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services;
using Impulse.Services.Company;
using Impulse.Services.Setup;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Forms;

namespace Impulse.Pages.Company
{
    public partial class ImportItemPictures : ComponentBase, IDisposable
    {
        [Inject] private IItemPictureImportService ImportService { get; set; } = null!;
        [Inject] private IUserPermissionService PermissionService { get; set; } = null!;
        [Inject] private INotificationService NotificationService { get; set; } = null!;
        [Inject] private NavigationManager NavigationManager { get; set; } = null!;

        [SupplyParameterFromQuery(Name = "returnUrl")]
        public string? ReturnUrl { get; set; }

        private const long MaxPictureSizeBytes = IItemPictureImportService.MaxPictureSizeBytes; // 500 KB
        private static readonly HashSet<string> AllowedExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            ".jpg", ".jpeg", ".png", ".webp"
        };

        private bool isInitialized = false;
        private bool isAdmin = false;
        private bool isPreChecking = false;
        private bool isImporting = false;
        private bool overwriteExisting = true;
        private bool showHistory = false;
        private bool isLoadingHistory = false;

        private string statusMessage = "Select a folder or image files to begin.";
        private string activeFilter = "All";
        private string searchText = string.Empty;
        private int ignoredNonImageCount = 0;

        private int successCount = 0;
        private int failureCount = 0;
        private int skippedCount = 0;

        private CancellationTokenSource? importCts;
        private List<QueuedPictureItem> queuedFiles = new();
        private List<PictureImportHistoryRow> recentHistory = new();

        private enum PictureQueueState
        {
            Ready,
            ExistsHasPicture,
            NotFound,
            Exceeds500KB,
            Duplicate,
            Success,
            Failure,
            Skipped
        }

        private class QueuedPictureItem
        {
            public int RowNumber { get; set; }
            public string FileName { get; set; } = string.Empty;
            public string ItemID { get; set; } = string.Empty;
            public string SourcePath { get; set; } = string.Empty;
            public long SizeBytes { get; set; }
            public IBrowserFile? File { get; set; }
            public PictureQueueState State { get; set; }
            public string Message { get; set; } = string.Empty;

            public string DisplayState => State switch
            {
                PictureQueueState.Ready => "Ready",
                PictureQueueState.ExistsHasPicture => "Overwrite / Skip",
                PictureQueueState.NotFound => "Not Found",
                PictureQueueState.Exceeds500KB => "Too Large",
                PictureQueueState.Duplicate => "Duplicate",
                PictureQueueState.Success => "Success",
                PictureQueueState.Failure => "Failure",
                PictureQueueState.Skipped => "Skipped",
                _ => "Pending"
            };
        }

        private int TotalCount => queuedFiles.Count;
        private int SuccessCount => successCount;
        private int FailureCount => failureCount;
        private int SkippedCount => skippedCount;
        private int ProcessedCount => successCount + failureCount + skippedCount;
        private int LeftCount => Math.Max(0, TotalCount - ProcessedCount);
        private int ProgressPercent => TotalCount == 0 ? 0 : (int)Math.Round(ProcessedCount * 100.0 / TotalCount);

        private int ReadyCount => queuedFiles.Count(x =>
            x.State == PictureQueueState.Ready ||
            (x.State == PictureQueueState.ExistsHasPicture && overwriteExisting));

        private int DisplayFailureFilterCount => queuedFiles.Count(x =>
            x.State == PictureQueueState.Failure ||
            x.State == PictureQueueState.NotFound ||
            x.State == PictureQueueState.Exceeds500KB ||
            x.State == PictureQueueState.Duplicate);

        private int DisplaySkippedFilterCount => queuedFiles.Count(x =>
            x.State == PictureQueueState.Skipped ||
            (x.State == PictureQueueState.ExistsHasPicture && !overwriteExisting));

        private bool CanStartImport =>
            isAdmin &&
            !isImporting &&
            !isPreChecking &&
            queuedFiles.Any(x => x.State != PictureQueueState.Success && x.State != PictureQueueState.Failure && x.State != PictureQueueState.Skipped);

        private IEnumerable<QueuedPictureItem> FilteredQueue
        {
            get
            {
                IEnumerable<QueuedPictureItem> query = queuedFiles;

                query = activeFilter switch
                {
                    "Ready" => query.Where(x => x.State == PictureQueueState.Ready || (x.State == PictureQueueState.ExistsHasPicture && overwriteExisting)),
                    "Success" => query.Where(x => x.State == PictureQueueState.Success),
                    "Failure" => query.Where(x => x.State == PictureQueueState.Failure || x.State == PictureQueueState.NotFound || x.State == PictureQueueState.Exceeds500KB || x.State == PictureQueueState.Duplicate),
                    "Skipped" => query.Where(x => x.State == PictureQueueState.Skipped || (x.State == PictureQueueState.ExistsHasPicture && !overwriteExisting)),
                    _ => query
                };

                if (!string.IsNullOrWhiteSpace(searchText))
                {
                    string term = searchText.Trim();
                    query = query.Where(x =>
                        x.ItemID.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                        x.FileName.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                        x.DisplayState.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                        x.Message.Contains(term, StringComparison.OrdinalIgnoreCase));
                }

                return query;
            }
        }

        protected override async Task OnInitializedAsync()
        {
            try
            {
                await PermissionService.InitializeAsync();
                isAdmin = PermissionService.IsAdministrator;
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Permission Error", ex.Message);
                isAdmin = false;
            }
            finally
            {
                isInitialized = true;
            }
        }

        private async Task OnFilesSelected(InputFileChangeEventArgs e)
        {
            if (!isAdmin || isImporting) return;

            isPreChecking = true;
            ignoredNonImageCount = 0;
            successCount = 0;
            failureCount = 0;
            skippedCount = 0;
            activeFilter = "All";
            queuedFiles.Clear();
            StateHasChanged();

            try
            {
                var selectedFiles = e.GetMultipleFiles(5000);
                var imageFiles = new List<IBrowserFile>();

                foreach (var file in selectedFiles)
                {
                    string ext = Path.GetExtension(file.Name);
                    if (!AllowedExtensions.Contains(ext))
                    {
                        ignoredNonImageCount++;
                        continue;
                    }
                    imageFiles.Add(file);
                }

                if (imageFiles.Count == 0)
                {
                    statusMessage = "No supported image files found (.jpg, .jpeg, .png, .webp).";
                    NotificationService.ShowWarning("No Images Found", statusMessage);
                    return;
                }

                var candidateItemIds = imageFiles
                    .Select(f => Path.GetFileNameWithoutExtension(f.Name).Trim())
                    .Where(id => !string.IsNullOrWhiteSpace(id))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                var existingMap = await ImportService.CheckItemsAsync(candidateItemIds);
                var seenItemIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                int rowNum = 0;
                foreach (var file in imageFiles)
                {
                    rowNum++;
                    string itemId = Path.GetFileNameWithoutExtension(file.Name).Trim();
                    var item = new QueuedPictureItem
                    {
                        RowNumber = rowNum,
                        FileName = file.Name,
                        ItemID = itemId,
                        SourcePath = file.Name,
                        SizeBytes = file.Size,
                        File = file
                    };

                    if (file.Size <= 0)
                    {
                        item.State = PictureQueueState.Exceeds500KB;
                        item.Message = "File is empty.";
                    }
                    else if (file.Size > MaxPictureSizeBytes)
                    {
                        item.State = PictureQueueState.Exceeds500KB;
                        item.Message = $"Exceeds 500 KB limit ({file.Size / 1024.0:F1} KB).";
                    }
                    else if (string.IsNullOrWhiteSpace(itemId))
                    {
                        item.State = PictureQueueState.NotFound;
                        item.Message = "Filename has no Item ID.";
                    }
                    else if (!seenItemIds.Add(itemId))
                    {
                        item.State = PictureQueueState.Duplicate;
                        item.Message = "Duplicate Item ID in selected batch.";
                    }
                    else if (!existingMap.TryGetValue(itemId, out bool hasExisting))
                    {
                        item.State = PictureQueueState.NotFound;
                        item.Message = "Item ID not found in Items master.";
                    }
                    else if (hasExisting)
                    {
                        item.State = PictureQueueState.ExistsHasPicture;
                        item.Message = overwriteExisting
                            ? "Already has picture (will overwrite)."
                            : "Already has picture (will skip).";
                    }
                    else
                    {
                        item.State = PictureQueueState.Ready;
                        item.Message = "Matched — ready to import.";
                    }

                    queuedFiles.Add(item);
                }

                UpdatePreCheckSummaryMessage();
            }
            catch (Exception ex)
            {
                statusMessage = $"Error reading selected files: {ex.Message}";
                NotificationService.ShowError("Selection Error", ex.Message);
            }
            finally
            {
                isPreChecking = false;
                StateHasChanged();
            }
        }

        private void OnOverwriteChanged(ChangeEventArgs e)
        {
            overwriteExisting = e.Value is bool b && b;
            foreach (var item in queuedFiles.Where(x => x.State == PictureQueueState.ExistsHasPicture))
            {
                item.Message = overwriteExisting
                    ? "Already has picture (will overwrite)."
                    : "Already has picture (will skip).";
            }

            if (!isImporting)
            {
                UpdatePreCheckSummaryMessage();
            }
        }

        private void UpdatePreCheckSummaryMessage()
        {
            int ready = ReadyCount;
            int willSkip = queuedFiles.Count(x => x.State == PictureQueueState.ExistsHasPicture && !overwriteExisting);
            int invalid = queuedFiles.Count(x =>
                x.State == PictureQueueState.NotFound ||
                x.State == PictureQueueState.Exceeds500KB ||
                x.State == PictureQueueState.Duplicate);

            statusMessage = $"Pre-check complete: {ready} ready to import, {invalid} unmatched/invalid" +
                            (willSkip > 0 ? $", {willSkip} will be skipped." : ".");
        }

        private async Task StartImportAsync()
        {
            if (!CanStartImport) return;

            isImporting = true;
            successCount = 0;
            failureCount = 0;
            skippedCount = 0;
            importCts = new CancellationTokenSource();
            var token = importCts.Token;

            try
            {
                for (int i = 0; i < queuedFiles.Count; i++)
                {
                    if (token.IsCancellationRequested)
                    {
                        statusMessage = $"Cancelled after {ProcessedCount} of {TotalCount}.";
                        break;
                    }

                    var item = queuedFiles[i];
                    statusMessage = $"Importing {i + 1} of {TotalCount}: {item.FileName}";

                    if (item.State == PictureQueueState.Exceeds500KB ||
                        item.State == PictureQueueState.NotFound ||
                        item.State == PictureQueueState.Duplicate)
                    {
                        await ImportService.LogFailedFileAsync(item.FileName, item.SourcePath);
                        item.State = PictureQueueState.Failure;
                        failureCount++;
                    }
                    else if (item.State == PictureQueueState.ExistsHasPicture && !overwriteExisting)
                    {
                        item.State = PictureQueueState.Skipped;
                        item.Message = "Skipped (already has picture).";
                        skippedCount++;
                    }
                    else if (item.File != null)
                    {
                        try
                        {
                            using var stream = item.File.OpenReadStream(MaxPictureSizeBytes, token);
                            using var ms = new MemoryStream();
                            await stream.CopyToAsync(ms, token);
                            byte[] imageBytes = ms.ToArray();

                            var result = await ImportService.ImportSinglePictureAsync(
                                item.FileName,
                                item.ItemID,
                                imageBytes,
                                item.SourcePath,
                                overwriteExisting);

                            if (result.Status == 1)
                            {
                                item.State = PictureQueueState.Success;
                                item.Message = result.Message;
                                successCount++;
                            }
                            else if (result.Status == 3)
                            {
                                item.State = PictureQueueState.Skipped;
                                item.Message = result.Message;
                                skippedCount++;
                            }
                            else
                            {
                                item.State = PictureQueueState.Failure;
                                item.Message = result.Message;
                                failureCount++;
                            }
                        }
                        catch (OperationCanceledException)
                        {
                            statusMessage = $"Cancelled after {ProcessedCount} of {TotalCount}.";
                            break;
                        }
                        catch (Exception ex)
                        {
                            await ImportService.LogFailedFileAsync(item.FileName, item.SourcePath);
                            item.State = PictureQueueState.Failure;
                            item.Message = ex.Message;
                            failureCount++;
                        }
                    }

                    StateHasChanged();
                    await Task.Yield();
                }

                bool wasCancelled = token.IsCancellationRequested;
                if (!wasCancelled)
                {
                    statusMessage = "Done";
                }

                await ImportService.LogBatchAuditAsync(TotalCount, successCount, failureCount, skippedCount, overwriteExisting);

                if (showHistory)
                {
                    await LoadHistoryAsync();
                }

                string summaryMsg = $"Success: {successCount}, Failure: {failureCount}, Skipped: {skippedCount}";
                if (wasCancelled)
                {
                    NotificationService.ShowWarning("Import Cancelled", summaryMsg);
                }
                else if (failureCount > 0)
                {
                    NotificationService.ShowWarning("Import Completed with Failures", summaryMsg);
                }
                else
                {
                    NotificationService.ShowSuccess("Import Complete", summaryMsg);
                }
            }
            catch (Exception ex)
            {
                statusMessage = $"Import error: {ex.Message}";
                NotificationService.ShowError("Import Error", ex.Message);
            }
            finally
            {
                isImporting = false;
                importCts?.Dispose();
                importCts = null;
                StateHasChanged();
            }
        }

        private void CancelImport()
        {
            importCts?.Cancel();
        }

        private void ClearSelection()
        {
            if (isImporting) return;
            queuedFiles.Clear();
            ignoredNonImageCount = 0;
            successCount = 0;
            failureCount = 0;
            skippedCount = 0;
            searchText = string.Empty;
            activeFilter = "All";
            statusMessage = "Select a folder or image files to begin.";
        }

        private async Task ToggleHistoryAsync()
        {
            showHistory = !showHistory;
            if (showHistory && recentHistory.Count == 0)
            {
                await LoadHistoryAsync();
            }
        }

        private async Task LoadHistoryAsync()
        {
            isLoadingHistory = true;
            try
            {
                recentHistory = await ImportService.GetRecentImportHistoryAsync(100);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("History Error", ex.Message);
            }
            finally
            {
                isLoadingHistory = false;
                StateHasChanged();
            }
        }

        private void GoBack()
        {
            string target = string.IsNullOrWhiteSpace(ReturnUrl) ? "/company/items" : ReturnUrl;
            NavigationManager.NavigateTo(target);
        }

        private static string GetBadgeClass(string displayState) => displayState switch
        {
            "Success" => "bg-success-subtle text-success border border-success-subtle",
            "Ready" => "bg-primary-subtle text-primary border border-primary-subtle",
            "Overwrite / Skip" => "bg-info-subtle text-info-emphasis border border-info-subtle",
            "Skipped" => "bg-secondary-subtle text-secondary border border-secondary-subtle",
            "Failure" or "Not Found" or "Too Large" or "Duplicate" => "bg-danger-subtle text-danger border border-danger-subtle",
            _ => "bg-light text-secondary border"
        };

        public void Dispose()
        {
            importCts?.Cancel();
            importCts?.Dispose();
        }
    }
}
