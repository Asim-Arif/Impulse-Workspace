using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Export;

namespace Impulse.Services.Export
{
    public interface IAiPurchaseOrderImportService
    {
        bool IsConfigured();
        Task<(bool Success, AiExtractedPoResult? Result, string? ErrorMessage)> ExtractFromDocumentAsync(byte[] fileBytes, string mimeType, string fileName);
        Task<List<AiMatchedPoLine>> MatchLinesAsync(List<AiExtractedPoLine> extractedLines, List<CustomerOrderItemViewModel> customerCatalog);
        CustomerLookupModel? FindBestCustomerMatch(string? extractedCustomerName, List<CustomerLookupModel> customers);
    }
}
