using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Parts;
using Impulse.Constants;
using Impulse.Models.License;
using Impulse.Services;
using Impulse.Services.Licensing;
using Impulse.Services.Parts;
using Microsoft.AspNetCore.Components;

namespace Impulse.Pages.Parts
{
    public partial class PartsDashboard : ComponentBase
    {
        [Inject] private ILicenseService LicenseService { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;
        [Inject] private IPartsService PartsService { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;

        protected bool IsPartsLicensed => LicenseService.IsModuleAllowed(AppModule.Parts);

        // Prompt modal for filtered reports
        protected bool ShowReportPromptModal { get; set; }
        protected string ReportPromptMode { get; set; } = string.Empty;
        protected string ReportPromptTitle { get; set; } = string.Empty;
        protected List<PartsLookupItem> MainItemsLookup { get; set; } = new();
        protected List<PartsLookupItem> PartsLookup { get; set; } = new();
        protected List<(int ProcessID, string ProcessName)> ProcessesLookup { get; set; } = new();
        protected PartsLookupItem? SelectedPromptMainItem { get; set; }
        protected PartsLookupItem? SelectedPromptPart { get; set; }
        protected int SelectedPromptProcessId { get; set; }
        private bool _lookupsLoaded;

        protected async Task PrintSimpleReportAsync(string reportName, string? selectionFormula = null)
        {
            await ReportNavigationService.PrintReportAsync(new ReportRequest
            {
                ReportName = reportName,
                SelectionFormula = selectionFormula ?? string.Empty
            });
        }

        protected Task PrintPartwiseMainItemsAsync()
            => PrintSimpleReportAsync(
                ReportNames.Parts.PartwiseMainItems,
                "{Items_Parts.InactivePart}=False AND {Items_Parts.Part_Type}='Fix'");

        private async Task EnsureLookupsLoadedAsync()
        {
            if (_lookupsLoaded) return;
            MainItemsLookup = await PartsService.GetMainItemsCatalogLookupAsync();
            PartsLookup = await PartsService.GetPartsCatalogLookupAsync();
            ProcessesLookup = await PartsService.GetPartsProcessesLookupAsync();
            _lookupsLoaded = true;
        }

        protected async Task OpenItemPartsDetailModalAsync()
        {
            await EnsureLookupsLoadedAsync();
            ReportPromptMode = "item-parts";
            ReportPromptTitle = "Print Item Parts Detail";
            SelectedPromptMainItem = null;
            ShowReportPromptModal = true;
        }

        protected async Task OpenPartwiseItemsModalAsync()
        {
            await EnsureLookupsLoadedAsync();
            ReportPromptMode = "partwise-items";
            ReportPromptTitle = "Print Part-wise Items List";
            SelectedPromptPart = null;
            ShowReportPromptModal = true;
        }

        protected async Task OpenCncStatusModalAsync()
        {
            await EnsureLookupsLoadedAsync();
            ReportPromptMode = "cnc-status";
            ReportPromptTitle = "Print CNC Production Status";
            SelectedPromptMainItem = null;
            SelectedPromptPart = null;
            SelectedPromptProcessId = 0;
            ShowReportPromptModal = true;
        }

        protected Task<IEnumerable<PartsLookupItem>> SearchMainItemsAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? MainItemsLookup : MainItemsLookup.Where(m => m.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected Task<IEnumerable<PartsLookupItem>> SearchPartsAsync(string text)
            => Task.FromResult(string.IsNullOrWhiteSpace(text) ? PartsLookup : PartsLookup.Where(p => p.DisplayText.Contains(text, StringComparison.OrdinalIgnoreCase)));

        protected async Task ConfirmPromptReportAsync()
        {
            if (ReportPromptMode == "item-parts")
            {
                if (SelectedPromptMainItem == null)
                {
                    NotificationService.ShowWarning("Validation", "Please select a Main Item.");
                    return;
                }
                ShowReportPromptModal = false;
                await PrintSimpleReportAsync(
                    ReportNames.Parts.Items_Parts_Detail,
                    $"{{Items_CC.ItemID}}='{SelectedPromptMainItem.Code.Replace("'", "''")}'");
            }
            else if (ReportPromptMode == "partwise-items")
            {
                if (SelectedPromptPart == null)
                {
                    NotificationService.ShowWarning("Validation", "Please select a Part.");
                    return;
                }
                ShowReportPromptModal = false;
                await PrintSimpleReportAsync(
                    ReportNames.Parts.PartsList_Itemwise,
                    $"{{Items_Parts.ItemID_Part}}='{SelectedPromptPart.Code.Replace("'", "''")}'");
            }
            else if (ReportPromptMode == "cnc-status")
            {
                var parts = new List<string>();
                if (SelectedPromptMainItem != null)
                    parts.Add($"{{VParts_Production_Processwise.ItemID}}='{SelectedPromptMainItem.Code.Replace("'", "''")}'");
                if (SelectedPromptPart != null)
                    parts.Add($"{{VParts_Production_Processwise.ItemID_Part}}='{SelectedPromptPart.Code.Replace("'", "''")}'");
                if (SelectedPromptProcessId > 0)
                    parts.Add($"{{VParts_Production_Processwise.ProcessID}}={SelectedPromptProcessId}");

                ShowReportPromptModal = false;
                await PrintSimpleReportAsync(
                    ReportNames.Parts.ItemParts_WO_Status_ProcessWise,
                    string.Join(" AND ", parts));
            }
        }
    }
}
