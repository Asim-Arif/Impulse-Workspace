using System;
using System.Collections.Generic;
using DataAccessLibrary.Models.ViewModels.Export;

namespace Impulse.Services.Export
{
    public class AiExtractedPoResult
    {
        public string? CustomerName { get; set; }
        public string? Country { get; set; }
        public string? OrderNo { get; set; }
        public string? OrderDate { get; set; }      // YYYY-MM-DD
        public string? DeliveryDate { get; set; }   // YYYY-MM-DD
        public string? Currency { get; set; }
        public string? TradeTerms { get; set; }
        public string? PaymentTerms { get; set; }
        public string? ShippingMode { get; set; }
        public decimal? GrandTotal { get; set; }
        public List<AiExtractedPoLine> Items { get; set; } = new();
    }

    public class AiExtractedPoLine
    {
        public string? LineNo { get; set; }
        public string? CustomerItemCode { get; set; }
        public string? VendorItemCode { get; set; }
        public string? Description { get; set; }
        public decimal Qty { get; set; }
        public string? Unit { get; set; }
        public decimal Price { get; set; }
        public decimal? LineTotal { get; set; }
        public string? DeliveryDate { get; set; }   // YYYY-MM-DD
        public string? Remarks { get; set; }
    }

    public class AiMatchedPoLine
    {
        public int RowIndex { get; set; }
        public bool Include { get; set; } = true;
        public string MatchStatus { get; set; } = "Unmatched"; // ExactCatalog | NormalizedCatalog | InternalItem | Manual | Unmatched
        public string RawCustomerCode { get; set; } = string.Empty;
        public string RawVendorCode { get; set; } = string.Empty;
        public string ItemCode { get; set; } = string.Empty;
        public string CompItemCode { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string Unit { get; set; } = "Pcs";
        public decimal Qty { get; set; }
        public decimal PoPrice { get; set; }
        public decimal CatalogPrice { get; set; }
        public bool UseCatalogPrice { get; set; } = false;
        public decimal EffectivePrice => UseCatalogPrice && CatalogPrice > 0 ? CatalogPrice : PoPrice;
        public bool HasPriceMismatch => CatalogPrice > 0 && PoPrice > 0 && Math.Abs(PoPrice - CatalogPrice) > 0.001m;
        public decimal LineTotal => Qty * EffectivePrice;
        public DateTime DeliveryDT { get; set; } = new DateTime(1900, 1, 1);
        public string Remarks { get; set; } = string.Empty;
        public CustomerOrderItemViewModel? SelectedCatalogItem { get; set; }
    }

    public class AiPoImportApplyPayload
    {
        public CustomerLookupModel? Customer { get; set; }
        public string? Country { get; set; }
        public string? OrderNo { get; set; }
        public DateTime? OrderDate { get; set; }
        public DateTime? DeliveryDate { get; set; }
        public string? Currency { get; set; }
        public string? TradeTerms { get; set; }
        public string? PaymentTerms { get; set; }
        public string? ShippingMode { get; set; }
        public bool ReplaceExistingItems { get; set; } = false;
        public List<CustomerOrderItemViewModel> Items { get; set; } = new();
    }
}
