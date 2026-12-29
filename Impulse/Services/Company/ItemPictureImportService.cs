using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;

namespace Impulse.Services.Company
{
    public class ItemPictureImportService : IItemPictureImportService
    {
        private readonly IItemPictureImportDataAccess _dataAccess;
        private readonly IUserPermissionService _permissionService;
        private readonly IAuditLogService _auditLog;

        public ItemPictureImportService(
            IItemPictureImportDataAccess dataAccess,
            IUserPermissionService permissionService,
            IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _permissionService = permissionService;
            _auditLog = auditLog;
        }

        private async Task EnsureAdminAsync()
        {
            await _permissionService.InitializeAsync();
            if (!_permissionService.IsAdministrator)
            {
                throw new UnauthorizedAccessException("Only System Administrators are authorized to bulk import item pictures.");
            }
        }

        public async Task<Dictionary<string, bool>> CheckItemsAsync(IEnumerable<string> itemIds)
        {
            await EnsureAdminAsync();
            return await _dataAccess.GetExistingItemPictureStatusAsync(itemIds);
        }

        public async Task<ItemPictureUploadResult> ImportSinglePictureAsync(
            string fileName,
            string itemId,
            byte[] imageBytes,
            string sourcePath,
            bool overwriteExisting)
        {
            await EnsureAdminAsync();

            if (string.IsNullOrWhiteSpace(itemId))
            {
                await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
                return new ItemPictureUploadResult { Success = false, Status = 2, Message = "Invalid Item ID." };
            }

            if (imageBytes == null || imageBytes.Length == 0)
            {
                await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
                return new ItemPictureUploadResult { Success = false, Status = 2, Message = "File is empty." };
            }

            if (imageBytes.Length > IItemPictureImportService.MaxPictureSizeBytes)
            {
                await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
                return new ItemPictureUploadResult
                {
                    Success = false,
                    Status = 2,
                    Message = $"Exceeds 500 KB limit ({imageBytes.Length / 1024.0:F1} KB)."
                };
            }

            if (!IsValidImageSignature(imageBytes))
            {
                await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
                return new ItemPictureUploadResult
                {
                    Success = false,
                    Status = 2,
                    Message = "Invalid or unsupported image content (expected JPG, PNG, or WEBP)."
                };
            }

            if (!overwriteExisting)
            {
                var statusMap = await _dataAccess.GetExistingItemPictureStatusAsync(new[] { itemId });
                if (!statusMap.TryGetValue(itemId.Trim(), out bool hasExisting))
                {
                    await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
                    return new ItemPictureUploadResult { Success = false, Status = 2, Message = "Item ID not found." };
                }

                if (hasExisting)
                {
                    return new ItemPictureUploadResult { Success = true, Status = 3, Message = "Skipped (already has picture)." };
                }
            }

            bool updated = await _dataAccess.UpdateItemPictureAsync(itemId, imageBytes);
            if (updated)
            {
                await _dataAccess.LogImportStatusAsync(fileName, 1, sourcePath);
                return new ItemPictureUploadResult { Success = true, Status = 1, Message = "Imported successfully." };
            }

            await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
            return new ItemPictureUploadResult { Success = false, Status = 2, Message = "Item ID not found." };
        }

        public async Task LogFailedFileAsync(string fileName, string sourcePath)
        {
            await EnsureAdminAsync();
            await _dataAccess.LogImportStatusAsync(fileName, 2, sourcePath);
        }

        public async Task LogBatchAuditAsync(int totalFiles, int successCount, int failureCount, int skippedCount, bool overwriteExisting)
        {
            await EnsureAdminAsync();

            var metadata = new Dictionary<string, object?>
            {
                ["TotalFiles"] = totalFiles,
                ["SuccessCount"] = successCount,
                ["FailureCount"] = failureCount,
                ["SkippedCount"] = skippedCount,
                ["OverwriteExisting"] = overwriteExisting,
                ["MaxPictureSizeKB"] = 500
            };

            string summary = $"Bulk imported item pictures: {successCount} succeeded, {failureCount} failed, {skippedCount} skipped (of {totalFiles} total, Overwrite={overwriteExisting}).";
            await _auditLog.LogActionAsync("Company", "Items", "BulkPictureImport", "Import", summary, null, metadata);
        }

        public async Task<List<PictureImportHistoryRow>> GetRecentImportHistoryAsync(int top = 100)
        {
            await EnsureAdminAsync();
            return await _dataAccess.GetRecentImportHistoryAsync(top);
        }

        private static bool IsValidImageSignature(byte[] bytes)
        {
            if (bytes.Length < 4) return false;

            // JPEG: FF D8 FF
            if (bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[2] == 0xFF)
                return true;

            // PNG: 89 50 4E 47 0D 0A 1A 0A
            if (bytes.Length >= 8 &&
                bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47 &&
                bytes[4] == 0x0D && bytes[5] == 0x0A && bytes[6] == 0x1A && bytes[7] == 0x0A)
                return true;

            // WEBP: RIFF....WEBP
            if (bytes.Length >= 12 &&
                bytes[0] == (byte)'R' && bytes[1] == (byte)'I' && bytes[2] == (byte)'F' && bytes[3] == (byte)'F' &&
                bytes[8] == (byte)'W' && bytes[9] == (byte)'E' && bytes[10] == (byte)'B' && bytes[11] == (byte)'P')
                return true;

            return false;
        }
    }
}
