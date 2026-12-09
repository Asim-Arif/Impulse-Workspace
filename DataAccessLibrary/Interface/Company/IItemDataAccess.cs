using DataAccessLibrary.Models.ViewModels.Company;

namespace DataAccessLibrary.Interface.Company
{
    public interface IItemDataAccess
    {
        // ── Lookups ──────────────────────────────────────────────────────────
        Task<List<ItemCategoryModel>> GetCategoriesAsync();
        Task<List<ItemGroupModel>> GetItemGroupsAsync(int? catalogType = null);
        Task<List<ItemMainGroupModel>> GetMainGroupsAsync(int? catalogType = null);
        Task<List<UnitModel>> GetUnitsAsync();
        Task<List<ItemTypeModel>> GetItemTypesAsync();

        // ── Read ─────────────────────────────────────────────────────────────
        Task<ItemDto?> GetItemByIdAsync(string itemId);
        Task<bool> ItemIdExistsAsync(string itemId);

        // ── Child collections ────────────────────────────────────────────────
        Task<List<ItemProcessModel>> GetItemProcessesAsync(string itemId);
        Task<List<ItemCatalogRefModel>> GetItemCatalogRefsAsync(string itemId);
        Task<List<ItemRMComponentModel>> GetItemRMComponentsAsync(string itemId);
        Task<List<ItemLookAlikeModel>> GetItemLookAlikesAsync(string itemId);
        Task<List<ItemSetDetailModel>> GetItemSetDetailsAsync(string itemId);
        Task<List<ItemPartBomModel>> GetItemPartsBomAsync(string itemId);
        Task<List<ItemSetLookupModel>> GetPartsCatalogLookupsAsync();
        Task<List<PartsVariableGroupLookupModel>> GetPartsVariableGroupsLookupAsync();
        Task<List<ProcessGroupLookupModel>> GetProcessGroupsLookupAsync(int? catalogType = null);
        Task<List<ProcessItemLookupModel>> GetProcessesLookupAsync(int? groupId = null, int? catalogType = null);
        Task<(int? GroupId, string? GroupName)> GetItemProcessFamilyAsync(string itemId);
        Task<List<ForeignCatalogLookupModel>> GetForeignCatalogsLookupAsync();
        Task<List<MaterialLookupModel>> GetMaterialLookupsAsync();
        Task<List<ItemSearchLookupModel>> GetItemSearchLookupsAsync();
        Task<List<ItemSetLookupModel>> GetItemSetLookupsAsync();

        // ── Persist ──────────────────────────────────────────────────────────
        Task<bool> SaveItemAsync(ItemDto item, bool isAdd);
    }
}
