using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Models.ViewModels.Export;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;
using Radzen;

namespace Impulse.Components.Export.NewCustomInvoiceTabs
{
    public partial class OtherChargesTab
    {
        [Inject] private NotificationService NotificationService { get; set; } = default!;

        [Parameter] public List<CustomInvoiceOtherChargeModel> OtherCharges { get; set; } = new();
        [Parameter] public List<int>? DeletedOtherChargeIds { get; set; }
        [Parameter] public EventCallback OnChargesUpdated { get; set; }

        private CustomInvoiceOtherChargeModel NewCharge = new() { SNo = 1, Custom = true };
        private int _lastCount = -1;

        protected override void OnParametersSet()
        {
            if (OtherCharges.Count != _lastCount)
            {
                _lastCount = OtherCharges.Count;
                NewCharge.SNo = OtherCharges.Any() ? OtherCharges.Max(x => x.SNo) + 1 : 1;
            }
        }

        private async Task HandleKeyPress(KeyboardEventArgs e)
        {
            if (e.Key == "Enter")
            {
                await AddCharge();
            }
        }

        private async Task AddCharge()
        {
            if (string.IsNullOrWhiteSpace(NewCharge.ChargesDetail))
            {
                NotificationService.Notify(NotificationSeverity.Warning, "Validation", "Please enter a charge description.");
                return;
            }

            int insertSno = NewCharge.SNo > 0 ? NewCharge.SNo : OtherCharges.Count + 1;
            if (insertSno > OtherCharges.Count + 1)
            {
                insertSno = OtherCharges.Count + 1;
            }

            // Shift existing items at or after insertSno so S.No ordering matches legacy VB6 behavior
            foreach (var existing in OtherCharges.Where(x => x.SNo >= insertSno))
            {
                existing.SNo++;
            }

            OtherCharges.Add(new CustomInvoiceOtherChargeModel
            {
                EntryID = 0,
                SNo = insertSno,
                ChargesDetail = NewCharge.ChargesDetail.Trim(),
                ChargesAmt = NewCharge.ChargesAmt,
                Custom = true
            });

            ResequenceCharges();
            _lastCount = OtherCharges.Count;
            NewCharge = new CustomInvoiceOtherChargeModel { SNo = OtherCharges.Count + 1, Custom = true };
            await OnChargesUpdated.InvokeAsync();
        }

        private async Task RemoveCharge(CustomInvoiceOtherChargeModel charge)
        {
            OtherCharges.Remove(charge);
            if (charge.EntryID > 0 && DeletedOtherChargeIds != null && !DeletedOtherChargeIds.Contains(charge.EntryID))
            {
                DeletedOtherChargeIds.Add(charge.EntryID);
            }

            ResequenceCharges();
            _lastCount = OtherCharges.Count;
            NewCharge.SNo = OtherCharges.Count + 1;

            await OnChargesUpdated.InvokeAsync();
        }

        private void ResequenceCharges()
        {
            int sno = 1;
            foreach (var c in OtherCharges.OrderBy(x => x.SNo))
            {
                c.SNo = sno++;
            }
        }
    }
}
