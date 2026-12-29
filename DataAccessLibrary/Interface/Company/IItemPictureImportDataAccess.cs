using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Company;

namespace DataAccessLibrary.Interface.Company
{
    public interface IItemPictureImportDataAccess
    {
        Task<Dictionary<string, bool>> GetExistingItemPictureStatusAsync(IEnumerable<string> itemIds);
        Task<bool> UpdateItemPictureAsync(string itemId, byte[] imageBytes);
        Task LogImportStatusAsync(string fileName, byte status, string sourcePath);
        Task<List<PictureImportHistoryRow>> GetRecentImportHistoryAsync(int top = 100);
    }
}
