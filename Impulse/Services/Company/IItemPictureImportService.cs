using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Company;

namespace Impulse.Services.Company
{
    public interface IItemPictureImportService
    {
        const long MaxPictureSizeBytes = 500 * 1024; // 500 KB

        Task<Dictionary<string, bool>> CheckItemsAsync(IEnumerable<string> itemIds);
        Task<ItemPictureUploadResult> ImportSinglePictureAsync(string fileName, string itemId, byte[] imageBytes, string sourcePath, bool overwriteExisting);
        Task LogFailedFileAsync(string fileName, string sourcePath);
        Task LogBatchAuditAsync(int totalFiles, int successCount, int failureCount, int skippedCount, bool overwriteExisting);
        Task<List<PictureImportHistoryRow>> GetRecentImportHistoryAsync(int top = 100);
    }
}
