using System.Collections.Generic;

namespace DataAccessLibrary.Models.ViewModels.Production
{
    public class LocationWiseStockStoreOption
    {
        public int EntryID { get; set; }
        public string StoreName { get; set; } = string.Empty;
    }

    public class LocationWiseStockSubCategoryOption
    {
        public int ID { get; set; }
        public string Description { get; set; } = string.Empty;
    }

    public class LocationWiseStockItemOption
    {
        public string ItemID { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public int? GroupID { get; set; }

        public string DisplayText => string.IsNullOrWhiteSpace(ItemName)
            ? ItemID
            : $"[{ItemID}] {ItemName}";
    }

    public class LocationWiseStockFilterLookups
    {
        public List<LocationWiseStockStoreOption> Stores { get; set; } = new();
        public List<LocationWiseStockSubCategoryOption> SubCategories { get; set; } = new();
        public List<LocationWiseStockItemOption> Items { get; set; } = new();
    }

    public class LocationWiseStockFilterSelection
    {
        public bool Confirmed { get; set; }
        public bool AllStores { get; set; } = true;
        public List<int> SelectedStoreIds { get; set; } = new();
        public int? SubCategoryGroupId { get; set; }
        public string? ItemId { get; set; }
    }
}
