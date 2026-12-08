using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Parts
{
    public partial class PartsVariableGroups : ComponentBase
    {
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);
        protected bool IsLoading { get; set; } = true;
        protected bool IsSaving { get; set; }
        protected bool ShowModal { get; set; }
        protected string SearchText { get; set; } = string.Empty;

        protected List<PartsVariableGroupDto> AllGroups { get; set; } = new();
        protected List<PartsLookupItem> PartsCatalog { get; set; } = new();
        protected PartsVariableGroupDto EditingGroup { get; set; } = new();
        protected PartsLookupItem? SelectedPart { get; set; }
        protected int NewItemQty { get; set; } = 1;

        protected List<PartsVariableGroupDto> FilteredGroups => string.IsNullOrWhiteSpace(SearchText)
            ? AllGroups
            : AllGroups.Where(g =>
                g.GroupName.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                g.Items.Any(i => i.ItemID.Contains(SearchText, StringComparison.OrdinalIgnoreCase) ||
                                 i.ItemName.Contains(SearchText, StringComparison.OrdinalIgnoreCase))).ToList();

        protected override async Task OnInitializedAsync()
        {
            if (!IsPartsLicensed) return;
            await LoadDataAsync();
        }

        protected async Task LoadDataAsync()
        {
            IsLoading = true;
            try
            {
                var grpTask = PartsService.GetVariableGroupsAsync();
                var catTask = PartsService.GetPartsCatalogLookupAsync();
                await Task.WhenAll(grpTask, catTask);
                AllGroups = grpTask.Result;
                PartsCatalog = catTask.Result;
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error", ex.Message);
            }
            finally
            {
                IsLoading = false;
            }
        }

        protected void OpenAddModal()
        {
            EditingGroup = new PartsVariableGroupDto();
            SelectedPart = null;
            NewItemQty = 1;
            ShowModal = true;
        }

        protected void OpenEditModal(PartsVariableGroupDto grp)
        {
            EditingGroup = new PartsVariableGroupDto
            {
                EntryID = grp.EntryID,
                GroupName = grp.GroupName,
                Items = grp.Items.Select(i => new PartsVariableGroupItemDto
                {
                    EntryID = i.EntryID,
                    PVG_RefID = i.PVG_RefID,
                    ItemID = i.ItemID,
                    ItemName = i.ItemName,
                    Qty = i.Qty
                }).ToList()
            };
            SelectedPart = null;
            NewItemQty = 1;
            ShowModal = true;
        }

        protected void CloseModal() => ShowModal = false;

        protected Task<IEnumerable<PartsLookupItem>> SearchParts(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return Task.FromResult<IEnumerable<PartsLookupItem>>(PartsCatalog);

            return Task.FromResult(PartsCatalog.Where(p =>
                p.Code.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                p.Name.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        protected void OnPartSelected(PartsLookupItem? p) => SelectedPart = p;

        protected void AddItemToGroup()
        {
            if (SelectedPart == null)
            {
                NotificationService.ShowWarning("Validation", "Please select a Part Item.");
                return;
            }
            if (EditingGroup.Items.Any(i => string.Equals(i.ItemID, SelectedPart.Code, StringComparison.OrdinalIgnoreCase)))
            {
                NotificationService.ShowWarning("Duplicate", $"Part '{SelectedPart.Code}' is already in this group.");
                return;
            }

            EditingGroup.Items.Add(new PartsVariableGroupItemDto
            {
                ItemID = SelectedPart.Code,
                ItemName = SelectedPart.Name,
                Qty = NewItemQty <= 0 ? 1 : NewItemQty
            });
            SelectedPart = null;
            NewItemQty = 1;
        }

        protected void RemoveItemFromGroup(PartsVariableGroupItemDto item) => EditingGroup.Items.Remove(item);

        protected async Task SaveGroupAsync()
        {
            if (IsSaving) return;
            if (string.IsNullOrWhiteSpace(EditingGroup.GroupName))
            {
                NotificationService.ShowWarning("Validation", "Group Name is required.");
                return;
            }
            if (!EditingGroup.Items.Any())
            {
                NotificationService.ShowWarning("Validation", "Add at least one part to the group.");
                return;
            }

            IsSaving = true;
            try
            {
                await PartsService.SaveVariableGroupAsync(EditingGroup);
                NotificationService.ShowSuccess("Saved", $"Variable Group '{EditingGroup.GroupName}' saved.");
                ShowModal = false;
                await LoadDataAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Save Error", ex.Message);
            }
            finally
            {
                IsSaving = false;
            }
        }

        protected async Task DeleteGroupAsync(PartsVariableGroupDto grp)
        {
            bool confirmed = await NotificationService.ShowQuestionNotification("Confirm Delete", $"Delete Variable Group '{grp.GroupName}'?");
            if (!confirmed) return;

            var (ok, msg) = await PartsService.DeleteVariableGroupAsync(grp.EntryID);
            if (ok)
            {
                NotificationService.ShowSuccess("Deleted", msg);
                await LoadDataAsync();
            }
            else
            {
                NotificationService.ShowWarning("Cannot Delete", msg);
            }
        }
    }
}
