using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services.Company;
using Microsoft.AspNetCore.Components;
using Radzen;

namespace Impulse.Components.Company.NewItemTabs
{
    public partial class PartsBomTab : ComponentBase
    {
        [Parameter] public ItemDto Item { get; set; } = new();

        [Inject] private IItemService ItemService { get; set; } = default!;
        [Inject] private NotificationService NotificationService { get; set; } = default!;

        protected List<ItemSetLookupModel> PartsCatalog { get; set; } = new();
        protected List<PartsVariableGroupLookupModel> VariableGroups { get; set; } = new();

        protected string SelectedPartType { get; set; } = "Fix";
        protected ItemSetLookupModel? SelectedPart { get; set; }
        protected PartsVariableGroupLookupModel? SelectedVariableGroup { get; set; }
        protected int QtyInput { get; set; } = 1;

        protected override async Task OnInitializedAsync()
        {
            var partsTask = ItemService.GetPartsCatalogLookupsAsync();
            var vgTask = ItemService.GetPartsVariableGroupsLookupAsync();
            await Task.WhenAll(partsTask, vgTask);

            PartsCatalog = partsTask.Result;
            VariableGroups = vgTask.Result;
        }

        protected void OnPartTypeChanged(ChangeEventArgs e)
        {
            SelectedPartType = e.Value?.ToString() ?? "Fix";
            SelectedPart = null;
            SelectedVariableGroup = null;
        }

        protected Task<IEnumerable<ItemSetLookupModel>> SearchParts(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<ItemSetLookupModel>>(PartsCatalog);

            return Task.FromResult(PartsCatalog.Where(p =>
                p.ItemID.Contains(searchText, StringComparison.OrdinalIgnoreCase) ||
                p.ItemName.Contains(searchText, StringComparison.OrdinalIgnoreCase)));
        }

        protected Task<IEnumerable<PartsVariableGroupLookupModel>> SearchVariableGroups(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<PartsVariableGroupLookupModel>>(VariableGroups);

            return Task.FromResult(VariableGroups.Where(vg =>
                vg.GroupName.Contains(searchText, StringComparison.OrdinalIgnoreCase)));
        }

        protected void OnPartSelected(ItemSetLookupModel? part) => SelectedPart = part;
        protected void OnVariableGroupSelected(PartsVariableGroupLookupModel? vg) => SelectedVariableGroup = vg;

        protected void AddPartRow()
        {
            if (QtyInput <= 0)
            {
                NotificationService.Notify(NotificationSeverity.Warning, "Validation", "Quantity must be at least 1.");
                return;
            }

            if (SelectedPartType == "Fix")
            {
                if (SelectedPart == null)
                {
                    NotificationService.Notify(NotificationSeverity.Warning, "Validation", "Please select a Part Item.");
                    return;
                }

                if (Item.PartsBom.Any(x => x.Part_Type == "Fix" && string.Equals(x.ItemID_Part, SelectedPart.ItemID, StringComparison.OrdinalIgnoreCase)))
                {
                    NotificationService.Notify(NotificationSeverity.Warning, "Duplicate", $"Part '{SelectedPart.ItemID}' is already in the Parts BOM.");
                    return;
                }

                Item.PartsBom.Add(new ItemPartBomModel
                {
                    ItemID = Item.ItemID,
                    Part_Type = "Fix",
                    ItemID_Part = SelectedPart.ItemID,
                    PartName = SelectedPart.ItemName,
                    PVG_RefID = 0,
                    Qty = QtyInput
                });
                SelectedPart = null;
            }
            else
            {
                if (SelectedVariableGroup == null)
                {
                    NotificationService.Notify(NotificationSeverity.Warning, "Validation", "Please select a Variable Part Group.");
                    return;
                }

                if (Item.PartsBom.Any(x => x.Part_Type == "Variable" && x.PVG_RefID == SelectedVariableGroup.EntryID))
                {
                    NotificationService.Notify(NotificationSeverity.Warning, "Duplicate", $"Variable Group '{SelectedVariableGroup.GroupName}' is already added.");
                    return;
                }

                Item.PartsBom.Add(new ItemPartBomModel
                {
                    ItemID = Item.ItemID,
                    Part_Type = "Variable",
                    ItemID_Part = string.Empty,
                    PVG_RefID = SelectedVariableGroup.EntryID,
                    VariableGroupName = SelectedVariableGroup.GroupName,
                    Qty = QtyInput
                });
                SelectedVariableGroup = null;
            }

            Item.PartsBomModified = true;
            QtyInput = 1;
        }

        protected void RemovePartRow(ItemPartBomModel row)
        {
            Item.PartsBom.Remove(row);
            Item.PartsBomModified = true;
        }
    }
}
