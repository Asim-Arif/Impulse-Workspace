using DataAccessLibrary.Models.ViewModels.Company;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace DataAccessLibrary.Interface.Company
{
    public interface IItemGroupsDataAccess
    {
        Task<List<ItemGroupsViewModel>> GetItemGroupsAsync(int? catalogType = null);
        Task<List<PurchaserLookupModel>> GetPurchasersAsync();
        Task<bool> InsertItemGroupAsync(ItemGroupsViewModel model);
        Task<bool> UpdateItemGroupAsync(ItemGroupsViewModel model);
        Task<bool> DeleteItemGroupAsync(int id);
    }
}
