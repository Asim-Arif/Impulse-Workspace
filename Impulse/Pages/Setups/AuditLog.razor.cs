using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.Setup;
using Impulse.Services.Setup;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;
using Radzen;

namespace Impulse.Pages.Setups
{
    public partial class AuditLog : ComponentBase
    {
        [Inject] public IAuditLogService AuditLogService { get; set; } = default!;
        [Inject] public Radzen.NotificationService NotificationService { get; set; } = default!;

        public AuditLogFilterModel Filter { get; set; } = new()
        {
            DateFrom = DateTime.Today.AddDays(-7),
            DateTo = DateTime.Today,
            PageNumber = 1,
            PageSize = 50
        };

        public List<AppAuditLogModel> AuditItems { get; set; } = new();
        public int TotalCount { get; set; }
        public int TotalPages => Math.Max(1, (int)Math.Ceiling((double)TotalCount / Math.Max(1, Filter.PageSize)));
        public bool IsLoading { get; set; }

        public List<string> DistinctUsers { get; set; } = new();
        public List<string> DistinctModules { get; set; } = new();
        public List<string> DistinctScreens { get; set; } = new();
        public List<string> DistinctTables { get; set; } = new();

        public AppAuditLogModel? SelectedLog { get; set; }
        public List<AuditFieldDiffItem> SelectedDiffRows { get; set; } = new();

        protected override async Task OnInitializedAsync()
        {
            await LoadFilterLookupsAsync();
            await SearchAsync();
        }

        private async Task LoadFilterLookupsAsync()
        {
            try
            {
                DistinctUsers = await AuditLogService.GetDistinctUsersAsync();
                DistinctModules = await AuditLogService.GetDistinctModulesAsync();
                DistinctScreens = await AuditLogService.GetDistinctScreensAsync();
                DistinctTables = await AuditLogService.GetDistinctTablesAsync();
            }
            catch
            {
                // Non-critical lookup load
            }
        }

        public async Task SearchFromFirstPageAsync()
        {
            Filter.PageNumber = 1;
            await SearchAsync();
        }

        public async Task SearchAsync()
        {
            IsLoading = true;
            try
            {
                var res = await AuditLogService.SearchAsync(Filter);
                AuditItems = res.Items;
                TotalCount = res.TotalCount;

                if (TotalCount > 0 && !AuditItems.Any() && Filter.PageNumber > TotalPages)
                {
                    Filter.PageNumber = TotalPages;
                    res = await AuditLogService.SearchAsync(Filter);
                    AuditItems = res.Items;
                    TotalCount = res.TotalCount;
                }
            }
            catch (Exception ex)
            {
                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Error,
                    Summary = "Audit Trail Error",
                    Detail = ex.Message,
                    Duration = 5000
                });
            }
            finally
            {
                IsLoading = false;
            }
        }

        public async Task ResetFiltersAsync()
        {
            Filter = new AuditLogFilterModel
            {
                DateFrom = DateTime.Today.AddDays(-7),
                DateTo = DateTime.Today,
                PageNumber = 1,
                PageSize = 50
            };
            await LoadFilterLookupsAsync();
            await SearchAsync();
        }

        public async Task OnSearchKeyDown(KeyboardEventArgs e)
        {
            if (e.Key == "Enter")
            {
                await SearchFromFirstPageAsync();
            }
        }

        public async Task PrevPageAsync()
        {
            if (Filter.PageNumber > 1)
            {
                Filter.PageNumber--;
                await SearchAsync();
            }
        }

        public async Task NextPageAsync()
        {
            if (Filter.PageNumber < TotalPages)
            {
                Filter.PageNumber++;
                await SearchAsync();
            }
        }

        public void OpenDiffModal(AppAuditLogModel row)
        {
            SelectedLog = row;
            SelectedDiffRows = AuditDiffHelper.ParseDiffRows(row.OldValuesJson, row.NewValuesJson);
        }

        public void CloseDiffModal()
        {
            SelectedLog = null;
            SelectedDiffRows.Clear();
        }

        public static string GetActionBadgeClass(string? action) => (action ?? string.Empty).ToLowerInvariant() switch
        {
            "create" => "bg-success",
            "update" => "bg-primary",
            "delete" => "bg-danger",
            "approve" => "bg-info text-dark",
            "reject" => "bg-warning text-dark",
            "cancel" => "bg-secondary",
            _ => "bg-dark"
        };
    }
}
