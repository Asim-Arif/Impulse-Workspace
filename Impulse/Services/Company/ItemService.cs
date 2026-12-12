using DataAccessLibrary.Interface.Company;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Setup;

namespace Impulse.Services.Company
{
    public class ItemService : IItemService
    {
        private readonly IItemDataAccess _dataAccess;
        private readonly IAuditLogService _auditLog;

        public ItemService(IItemDataAccess dataAccess, IAuditLogService auditLog)
        {
            _dataAccess = dataAccess;
            _auditLog = auditLog;
        }

        public Task<List<ItemCategoryModel>> GetCategoriesAsync()       => _dataAccess.GetCategoriesAsync();
        public Task<List<ItemGroupModel>> GetItemGroupsAsync(int? catalogType = null) => _dataAccess.GetItemGroupsAsync(catalogType);
        public Task<List<ItemMainGroupModel>> GetMainGroupsAsync(int? catalogType = null) => _dataAccess.GetMainGroupsAsync(catalogType);
        public Task<List<UnitModel>> GetUnitsAsync()                     => _dataAccess.GetUnitsAsync();
        public Task<List<ItemTypeModel>> GetItemTypesAsync()             => _dataAccess.GetItemTypesAsync();
        public Task<ItemDto?> GetItemByIdAsync(string itemId)            => _dataAccess.GetItemByIdAsync(itemId);
        public Task<bool> ItemIdExistsAsync(string itemId)               => _dataAccess.ItemIdExistsAsync(itemId);
        public Task<List<ItemProcessModel>> GetItemProcessesAsync(string itemId)      => _dataAccess.GetItemProcessesAsync(itemId);
        public Task<List<ItemCatalogRefModel>> GetItemCatalogRefsAsync(string itemId) => _dataAccess.GetItemCatalogRefsAsync(itemId);
        public Task<List<ItemRMComponentModel>> GetItemRMComponentsAsync(string itemId) => _dataAccess.GetItemRMComponentsAsync(itemId);
        public Task<List<ItemLookAlikeModel>> GetItemLookAlikesAsync(string itemId)   => _dataAccess.GetItemLookAlikesAsync(itemId);
        public Task<List<ItemSetDetailModel>> GetItemSetDetailsAsync(string itemId)   => _dataAccess.GetItemSetDetailsAsync(itemId);
        public Task<List<ItemPartBomModel>> GetItemPartsBomAsync(string itemId)       => _dataAccess.GetItemPartsBomAsync(itemId);
        public Task<List<ItemSetLookupModel>> GetPartsCatalogLookupsAsync()           => _dataAccess.GetPartsCatalogLookupsAsync();
        public Task<List<PartsVariableGroupLookupModel>> GetPartsVariableGroupsLookupAsync() => _dataAccess.GetPartsVariableGroupsLookupAsync();
        public Task<List<ProcessGroupLookupModel>> GetProcessGroupsLookupAsync(int? catalogType = null) => _dataAccess.GetProcessGroupsLookupAsync(catalogType);
        public Task<List<ProcessItemLookupModel>> GetProcessesLookupAsync(int? groupId = null, int? catalogType = null) => _dataAccess.GetProcessesLookupAsync(groupId, catalogType);
        public Task<(int? GroupId, string? GroupName)> GetItemProcessFamilyAsync(string itemId) => _dataAccess.GetItemProcessFamilyAsync(itemId);
        public Task<List<ForeignCatalogLookupModel>> GetForeignCatalogsLookupAsync()  => _dataAccess.GetForeignCatalogsLookupAsync();
        public Task<List<MaterialLookupModel>> GetMaterialLookupsAsync()               => _dataAccess.GetMaterialLookupsAsync();
        public Task<List<ItemSearchLookupModel>> GetItemSearchLookupsAsync()           => _dataAccess.GetItemSearchLookupsAsync();
        public Task<List<ItemSetLookupModel>> GetItemSetLookupsAsync()                 => _dataAccess.GetItemSetLookupsAsync();
        public async Task<bool> SaveItemAsync(ItemDto item, bool isAdd)
        {
            ItemDto? before = null;
            if (!isAdd && !string.IsNullOrWhiteSpace(item.ItemID))
            {
                before = await _dataAccess.GetItemByIdAsync(item.ItemID);
            }

            bool ok = await _dataAccess.SaveItemAsync(item, isAdd);
            if (ok)
            {
                if (isAdd)
                {
                    await _auditLog.LogCreateAsync("Company", "Items", item.ItemID, item, $"Created item '{item.ItemID}' ({item.ItemName})");
                }
                else
                {
                    await _auditLog.LogUpdateAsync("Company", "Items", item.ItemID, before, item, $"Updated item '{item.ItemID}' ({item.ItemName})");
                }
            }
            return ok;
        }
    }
}
