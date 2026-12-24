using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Production;
using Impulse.Services;
using Impulse.Services.Production;
using Microsoft.AspNetCore.Components;

namespace Impulse.Shared.Components
{
    public partial class LocationWiseStockFilterModal : ComponentBase
    {
        [Inject] private IProductionStockReportService StockReportService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;

        [Parameter] public string Title { get; set; } = "Location Wise Stock";

        private bool IsVisible { get; set; }
        private bool IsLoading { get; set; }
        private bool _lookupsLoaded { get; set; }

        private LocationWiseStockFilterLookups Lookups { get; set; } = new();
        private string StoreSearchText { get; set; } = string.Empty;
        private bool SelectAllStores { get; set; } = true;
        private HashSet<int> SelectedStoreIds { get; set; } = new();

        private LocationWiseStockSubCategoryOption? SelectedSubCategory { get; set; }
        private LocationWiseStockItemOption? SelectedItem { get; set; }

        private TaskCompletionSource<LocationWiseStockFilterSelection>? _tcs;

        private IEnumerable<LocationWiseStockStoreOption> FilteredStores =>
            string.IsNullOrWhiteSpace(StoreSearchText)
                ? Lookups.Stores
                : Lookups.Stores.Where(s => s.StoreName.Contains(StoreSearchText.Trim(), StringComparison.OrdinalIgnoreCase));

        public async Task<LocationWiseStockFilterSelection> ShowAsync(string? title = null, string? preselectedItemId = null)
        {
            if (!string.IsNullOrWhiteSpace(title))
            {
                Title = title;
            }

            StoreSearchText = string.Empty;
            SelectAllStores = true;
            SelectedStoreIds.Clear();
            SelectedSubCategory = null;
            SelectedItem = null;
            IsVisible = true;
            _tcs = new TaskCompletionSource<LocationWiseStockFilterSelection>();
            StateHasChanged();

            if (!_lookupsLoaded)
            {
                IsLoading = true;
                StateHasChanged();
                try
                {
                    Lookups = await StockReportService.GetLocationWiseStockLookupsAsync();
                    _lookupsLoaded = true;
                }
                catch (Exception ex)
                {
                    NotificationService.ShowError("Filter Load Error", ex.Message);
                    Lookups = new LocationWiseStockFilterLookups();
                }
                finally
                {
                    IsLoading = false;
                    StateHasChanged();
                }
            }

            if (!string.IsNullOrWhiteSpace(preselectedItemId) && preselectedItemId != "0")
            {
                SelectedItem = Lookups.Items.FirstOrDefault(i =>
                    string.Equals(i.ItemID, preselectedItemId.Trim(), StringComparison.OrdinalIgnoreCase));
                StateHasChanged();
            }

            return await _tcs.Task;
        }

        private Task<IEnumerable<LocationWiseStockSubCategoryOption>> SearchSubCategories(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<LocationWiseStockSubCategoryOption>>(Lookups.SubCategories);

            string q = searchText.Trim();
            var matches = Lookups.SubCategories.Where(c =>
                c.Description.Contains(q, StringComparison.OrdinalIgnoreCase));
            return Task.FromResult(matches);
        }

        private Task<IEnumerable<LocationWiseStockItemOption>> SearchItems(string searchText)
        {
            IEnumerable<LocationWiseStockItemOption> pool = Lookups.Items;
            if (SelectedSubCategory != null)
            {
                pool = pool.Where(i => i.GroupID == SelectedSubCategory.ID);
            }

            if (!string.IsNullOrWhiteSpace(searchText))
            {
                string q = searchText.Trim();
                pool = pool.Where(i =>
                    i.ItemID.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                    i.ItemName.Contains(q, StringComparison.OrdinalIgnoreCase));
            }

            return Task.FromResult(pool.Take(1000));
        }

        private void OnSubCategoryChanged(LocationWiseStockSubCategoryOption? subCat)
        {
            SelectedSubCategory = subCat;
            // Clear selected item if it doesn't belong to the newly chosen sub category
            if (SelectedSubCategory != null && SelectedItem != null && SelectedItem.GroupID != SelectedSubCategory.ID)
            {
                SelectedItem = null;
            }
        }

        private void OnItemChanged(LocationWiseStockItemOption? item)
        {
            SelectedItem = item;
        }

        private void OnAllStoresChanged(ChangeEventArgs e)
        {
            SelectAllStores = e.Value is bool b && b;
            if (SelectAllStores)
            {
                SelectedStoreIds.Clear();
            }
        }

        private void OnStoreCheckedChanged(int storeId, ChangeEventArgs e)
        {
            bool isChecked = e.Value is bool b && b;
            if (isChecked)
            {
                SelectAllStores = false;
                SelectedStoreIds.Add(storeId);
            }
            else
            {
                SelectedStoreIds.Remove(storeId);
            }
        }

        private void CheckAllStores()
        {
            SelectAllStores = false;
            SelectedStoreIds = Lookups.Stores.Select(s => s.EntryID).ToHashSet();
        }

        private void UncheckAllStores()
        {
            SelectAllStores = false;
            SelectedStoreIds.Clear();
        }

        private void Submit()
        {
            if (!SelectAllStores && !SelectedStoreIds.Any())
            {
                NotificationService.ShowWarning("Selection Required", "Please select at least one store.");
                return;
            }

            IsVisible = false;
            _tcs?.TrySetResult(new LocationWiseStockFilterSelection
            {
                Confirmed = true,
                AllStores = SelectAllStores,
                SelectedStoreIds = SelectedStoreIds.OrderBy(id => id).ToList(),
                SubCategoryGroupId = SelectedSubCategory?.ID,
                ItemId = SelectedItem?.ItemID
            });
        }

        private void Cancel()
        {
            IsVisible = false;
            _tcs?.TrySetResult(new LocationWiseStockFilterSelection { Confirmed = false });
        }
    }
}
