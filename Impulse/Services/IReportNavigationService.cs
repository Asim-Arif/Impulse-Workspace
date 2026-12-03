namespace Impulse.Services
{
    public enum PtcReportVariant
    {
        Standard,
        Mini,
        WithPrice
    }

    public interface IReportNavigationService
    {
        Task PrintVoucher(string voucherNo);
        Task PrintReportAsync_Old(string reportName, string selectionFormula);
        Task PrintReportAsync(ReportRequest reportRequest);
        Task PrintPtcAsync(string? lotNo, PtcReportVariant variant = PtcReportVariant.Standard);
    }
}
