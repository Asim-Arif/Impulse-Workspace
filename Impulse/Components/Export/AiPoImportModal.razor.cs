using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Export;
using Impulse.Services.Export;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Forms;
using Radzen;

namespace Impulse.Components.Export
{
    public partial class AiPoImportModal : ComponentBase
    {
        [Parameter] public bool IsOpen { get; set; }
        [Parameter] public EventCallback<bool> IsOpenChanged { get; set; }
        [Parameter] public List<CustomerLookupModel> Customers { get; set; } = new();
        [Parameter] public CustomerLookupModel? PreselectedCustomer { get; set; }
        [Parameter] public int ExistingItemCount { get; set; }
        [Parameter] public EventCallback<AiPoImportApplyPayload> OnApply { get; set; }

        [Inject] private IAiPurchaseOrderImportService AiImportService { get; set; } = default!;
        [Inject] private ICustomerOrderService CustomerOrderService { get; set; } = default!;
        [Inject] private NotificationService NotificationService { get; set; } = default!;

        protected bool IsAiConfigured => AiImportService.IsConfigured();
        protected bool IsExtracting { get; set; }
        protected string? UploadedFileName { get; set; }
        protected string? ErrorMessage { get; set; }

        protected AiExtractedPoResult? Extracted { get; set; }
        protected List<AiMatchedPoLine> MatchedLines { get; set; } = new();
        protected List<CustomerOrderItemViewModel> CurrentCatalog { get; set; } = new();

        protected CustomerLookupModel? SelectedCustomer { get; set; }
        protected string EditableOrderNo { get; set; } = string.Empty;
        protected DateTime? EditableOrderDate { get; set; }
        protected DateTime? EditableDeliveryDate { get; set; }
        protected string EditableCurrency { get; set; } = string.Empty;
        protected string EditableTradeTerms { get; set; } = string.Empty;
        protected string EditablePaymentTerms { get; set; } = string.Empty;
        protected string EditableShippingMode { get; set; } = string.Empty;
        protected bool ReplaceExistingItems { get; set; }
        protected bool IsDuplicateOrderNo { get; set; }

        protected decimal ExtractedLinesTotal => MatchedLines.Sum(x => x.Qty * x.PoPrice);
        protected int MatchedCount => MatchedLines.Count(x => x.MatchStatus != "Unmatched");
        protected int UnmatchedCount => MatchedLines.Count(x => x.MatchStatus == "Unmatched");
        protected int PriceMismatchCount => MatchedLines.Count(x => x.HasPriceMismatch);
        protected bool AllIncluded => MatchedLines.Count > 0 && MatchedLines.All(x => x.Include);

        private const long MaxFileSizeBytes = 15 * 1024 * 1024;

        protected async Task OnFileSelectedAsync(InputFileChangeEventArgs e)
        {
            var file = e.File;
            if (file == null) return;

            ErrorMessage = null;
            Extracted = null;
            MatchedLines.Clear();
            IsDuplicateOrderNo = false;
            UploadedFileName = file.Name;

            if (file.Size > MaxFileSizeBytes)
            {
                ErrorMessage = "File exceeds the 15 MB limit.";
                return;
            }

            string ext = Path.GetExtension(file.Name).ToLowerInvariant();
            string mime = ext switch
            {
                ".pdf" => "application/pdf",
                ".png" => "image/png",
                ".jpg" or ".jpeg" => "image/jpeg",
                _ => file.ContentType ?? "application/pdf"
            };

            IsExtracting = true;
            StateHasChanged();

            try
            {
                using var ms = new MemoryStream();
                await file.OpenReadStream(MaxFileSizeBytes).CopyToAsync(ms);
                var bytes = ms.ToArray();

                var (success, result, err) = await AiImportService.ExtractFromDocumentAsync(bytes, mime, file.Name);
                if (!success || result == null)
                {
                    ErrorMessage = err ?? "Could not extract Purchase Order from this document.";
                    return;
                }

                Extracted = result;
                EditableOrderNo = (result.OrderNo ?? string.Empty).Trim();
                EditableOrderDate = TryParseDate(result.OrderDate) ?? DateTime.Today;
                EditableDeliveryDate = TryParseDate(result.DeliveryDate);
                EditableCurrency = (result.Currency ?? string.Empty).Trim();
                EditableTradeTerms = (result.TradeTerms ?? string.Empty).Trim();
                EditablePaymentTerms = (result.PaymentTerms ?? string.Empty).Trim();
                EditableShippingMode = (result.ShippingMode ?? string.Empty).Trim();

                // Pick preselected customer or fuzzy-match extracted customer name
                SelectedCustomer = PreselectedCustomer ?? AiImportService.FindBestCustomerMatch(result.CustomerName, Customers);
                await ReloadCatalogAndMatchAsync();
                await CheckDuplicateOrderAsync();

                NotificationService.Notify(new NotificationMessage
                {
                    Severity = NotificationSeverity.Success,
                    Summary = "PO Extracted",
                    Detail = $"Extracted {MatchedLines.Count} line item(s) ({MatchedCount} matched).",
                    Duration = 4000
                });
            }
            catch (Exception ex)
            {
                ErrorMessage = $"Error processing file: {ex.Message}";
            }
            finally
            {
                IsExtracting = false;
                StateHasChanged();
            }
        }

        protected Task<IEnumerable<CustomerLookupModel>> SearchCustomersAsync(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<CustomerLookupModel>>(Customers);

            var filtered = Customers.Where(c =>
                (!string.IsNullOrEmpty(c.CustCode) && c.CustCode.Contains(searchText, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrEmpty(c.Name) && c.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase)));
            return Task.FromResult(filtered);
        }

        protected async Task OnCustomerChangedAsync(CustomerLookupModel? customer)
        {
            SelectedCustomer = customer;
            await ReloadCatalogAndMatchAsync();
        }

        private async Task ReloadCatalogAndMatchAsync()
        {
            CurrentCatalog.Clear();
            if (SelectedCustomer != null && !string.IsNullOrWhiteSpace(SelectedCustomer.CustCode))
            {
                try
                {
                    var countries = await CustomerOrderService.GetCountriesForCustomerAsync(SelectedCustomer.CustCode);
                    var country = !string.IsNullOrWhiteSpace(Extracted?.Country)
                        ? countries.FirstOrDefault(c => string.Equals(c, Extracted.Country.Trim(), StringComparison.OrdinalIgnoreCase)) ?? countries.FirstOrDefault() ?? string.Empty
                        : countries.FirstOrDefault() ?? string.Empty;

                    var rawCatalog = await CustomerOrderService.GetCustomerCatalogItemsAsync(SelectedCustomer.CustCode, country) ?? new();
                    CurrentCatalog = rawCatalog
                        .OrderBy(c => c.CompItemCode, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.ItemCode, StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }
                catch
                {
                    CurrentCatalog = new();
                }
            }

            if (Extracted != null)
            {
                MatchedLines = await AiImportService.MatchLinesAsync(Extracted.Items, CurrentCatalog);
            }
        }

        protected async Task CheckDuplicateOrderAsync()
        {
            IsDuplicateOrderNo = false;
            if (!string.IsNullOrWhiteSpace(EditableOrderNo))
            {
                try
                {
                    IsDuplicateOrderNo = await CustomerOrderService.IsOrderNoExistsAsync(EditableOrderNo.Trim());
                }
                catch
                {
                    IsDuplicateOrderNo = false;
                }
            }
        }

        protected Task<IEnumerable<CustomerOrderItemViewModel>> SearchCatalogItemsAsync(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
                return Task.FromResult<IEnumerable<CustomerOrderItemViewModel>>(CurrentCatalog);

            var q = searchText.Trim();
            var filtered = CurrentCatalog.Where(c =>
                (!string.IsNullOrEmpty(c.CompItemCode) && c.CompItemCode.Contains(q, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrEmpty(c.ItemCode) && c.ItemCode.Contains(q, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrEmpty(c.Description) && c.Description.Contains(q, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrEmpty(c.ItemName) && c.ItemName.Contains(q, StringComparison.OrdinalIgnoreCase)));
            return Task.FromResult(filtered);
        }

        protected void OnCatalogTypeaheadSelected(AiMatchedPoLine row, CustomerOrderItemViewModel? cat)
        {
            row.SelectedCatalogItem = cat;
            if (cat == null)
            {
                row.CompItemCode = string.Empty;
                row.MatchStatus = "Unmatched";
                row.CatalogPrice = 0;
                return;
            }

            row.CompItemCode = cat.CompItemCode;
            row.ItemCode = !string.IsNullOrWhiteSpace(cat.ItemCode) ? cat.ItemCode : row.RawCustomerCode;
            row.CatalogPrice = cat.Price;
            if (!string.IsNullOrWhiteSpace(cat.Unit)) row.Unit = cat.Unit;
            if (!string.IsNullOrWhiteSpace(cat.Description)) row.Description = cat.Description;
            row.MatchStatus = "Manual";
        }

        protected void ToggleAllIncluded(ChangeEventArgs e)
        {
            bool check = e.Value is bool b && b;
            foreach (var row in MatchedLines) row.Include = check;
        }

        protected void SetAllUseCatalogPrice(bool useCatalog)
        {
            foreach (var row in MatchedLines.Where(x => x.HasPriceMismatch))
            {
                row.UseCatalogPrice = useCatalog;
            }
        }

        protected async Task ApplyAsync()
        {
            var selectedRows = MatchedLines.Where(x => x.Include).ToList();
            if (selectedRows.Count == 0) return;

            var items = new List<CustomerOrderItemViewModel>();
            int sort = 1;
            foreach (var row in selectedRows)
            {
                items.Add(new CustomerOrderItemViewModel
                {
                    ItemCode = !string.IsNullOrWhiteSpace(row.ItemCode) ? row.ItemCode : row.RawCustomerCode,
                    CompItemCode = row.CompItemCode,
                    ItemName = row.ItemName,
                    Description = row.Description,
                    Unit = string.IsNullOrWhiteSpace(row.Unit) ? "Pcs" : row.Unit,
                    Qty = row.Qty,
                    Price = row.EffectivePrice,
                    CustomPrice = row.EffectivePrice,
                    DeliveryDT = row.DeliveryDT,
                    Remarks = row.Remarks,
                    SortNo = sort++,
                    Item_Finishing_Type = 0,
                    Item_Finishing_Type_Text = "Finished"
                });
            }

            var payload = new AiPoImportApplyPayload
            {
                Customer = SelectedCustomer,
                Country = Extracted?.Country,
                OrderNo = EditableOrderNo,
                OrderDate = EditableOrderDate,
                DeliveryDate = EditableDeliveryDate,
                Currency = EditableCurrency,
                TradeTerms = EditableTradeTerms,
                PaymentTerms = EditablePaymentTerms,
                ShippingMode = EditableShippingMode,
                ReplaceExistingItems = ReplaceExistingItems,
                Items = items
            };

            await OnApply.InvokeAsync(payload);
            await CloseAsync();
        }

        protected async Task CloseAsync()
        {
            Extracted = null;
            MatchedLines.Clear();
            UploadedFileName = null;
            ErrorMessage = null;
            IsDuplicateOrderNo = false;
            await IsOpenChanged.InvokeAsync(false);
        }

        private static DateTime? TryParseDate(string? s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            if (DateTime.TryParseExact(s.Trim(), new[] { "yyyy-MM-dd", "dd.MM.yyyy", "yyyy/MM/dd", "dd/MM/yyyy" },
                CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
            {
                return dt;
            }
            return DateTime.TryParse(s.Trim(), out var fallback) ? fallback : null;
        }
    }
}
