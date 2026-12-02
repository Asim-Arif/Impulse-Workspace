using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Company;
using Impulse.Services;
using Impulse.Services.Company;
using Impulse.Shared.Components;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;

namespace Impulse.Pages.Company
{
    public partial class SecuritySettings : ComponentBase
    {
        [Inject] private ISecuritySettingsService SecurityService { get; set; } = null!;
        [Inject] private INotificationService NotificationService { get; set; } = null!;

        private bool isLoading = true;
        private bool isSaving = false;
        private bool revealAll = false;
        private string searchText = string.Empty;

        private List<SecuritySettingItem> items = new();
        private readonly HashSet<int> revealedIds = new();
        private readonly TableSortState sortState = new();

        private int? editingEntryId;
        private string editPasswordValue = string.Empty;

        private IEnumerable<SecuritySettingItem> FilteredItems
        {
            get
            {
                IEnumerable<SecuritySettingItem> query = items;

                if (!string.IsNullOrWhiteSpace(searchText))
                {
                    string term = searchText.Trim();
                    query = query.Where(x =>
                        x.SettingName.Contains(term, StringComparison.OrdinalIgnoreCase));
                }

                return query.ApplySort(sortState);
            }
        }

        protected override async Task OnInitializedAsync()
        {
            await LoadSettingsAsync();
        }

        private async Task LoadSettingsAsync()
        {
            isLoading = true;
            editingEntryId = null;
            editPasswordValue = string.Empty;
            try
            {
                items = await SecurityService.GetAllAsync();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Error Loading Security Settings", ex.Message);
            }
            finally
            {
                isLoading = false;
            }
        }

        private void ToggleRevealAll()
        {
            revealAll = !revealAll;
            if (!revealAll)
            {
                revealedIds.Clear();
            }
        }

        private void ToggleRevealRow(int entryId)
        {
            if (revealAll)
            {
                revealAll = false;
                revealedIds.Clear();
                foreach (var item in items)
                {
                    if (item.EntryID != entryId)
                        revealedIds.Add(item.EntryID);
                }
                return;
            }

            if (!revealedIds.Add(entryId))
            {
                revealedIds.Remove(entryId);
            }
        }

        private void StartEdit(SecuritySettingItem item)
        {
            editingEntryId = item.EntryID;
            editPasswordValue = item.DecryptedPassword;
        }

        private void CancelEdit()
        {
            editingEntryId = null;
            editPasswordValue = string.Empty;
        }

        private async Task HandleEditKeyDown(KeyboardEventArgs e)
        {
            if (e.Key == "Escape")
            {
                CancelEdit();
            }
            else if (e.Key == "Enter" && editingEntryId.HasValue)
            {
                var item = items.FirstOrDefault(x => x.EntryID == editingEntryId.Value);
                if (item != null)
                {
                    await SaveEditAsync(item);
                }
            }
        }

        private async Task SaveEditAsync(SecuritySettingItem item)
        {
            isSaving = true;
            try
            {
                string newPlain = editPasswordValue ?? string.Empty;
                await SecurityService.UpdatePasswordAsync(item.EntryID, newPlain);
                item.DecryptedPassword = newPlain;
                item.RawPassword = newPlain;
                item.PasswordEncrypted = false;

                NotificationService.ShowSuccess("Password Updated", $"Updated security password for '{item.SettingName}'.");
                CancelEdit();
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Update Failed", ex.Message);
            }
            finally
            {
                isSaving = false;
            }
        }
    }
}
