using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class VendOrderService : IVendOrderService
    {
        private readonly IVendOrderDataAccess _vendOrderDataAccess;
        private readonly IAuditLogService _auditLog;

        public VendOrderService(IVendOrderDataAccess vendOrderDataAccess, IAuditLogService auditLog)
        {
            _vendOrderDataAccess = vendOrderDataAccess;
            _auditLog = auditLog;
        }

        public Task<IEnumerable<RMPOListViewModel>> GetRMPOListAsync(RMPOListSearchFilter filter)
        {
            return _vendOrderDataAccess.GetRMPOListAsync(filter);
        }

        public Task UpdatePDFAttachmentAsync(string orderNo, byte[] pdfData)
        {
            return _vendOrderDataAccess.UpdatePDFAttachmentAsync(orderNo, pdfData);
        }

        public Task<VendOrderViewModel> GetVendOrderAsync(string orderNo)
        {
            return _vendOrderDataAccess.GetVendOrderAsync(orderNo);
        }

        public async Task<string> SaveVendOrderAsync(VendOrderViewModel model)
        {
            if (string.IsNullOrWhiteSpace(model.OrderNo))
            {
                string newOrderNo = await _vendOrderDataAccess.InsertVendOrderAsync(model);
                if (!string.IsNullOrWhiteSpace(newOrderNo))
                {
                    await _auditLog.LogCreateAsync("Stock", "VendOrders", newOrderNo, model, $"Created RM Purchase Order '{newOrderNo}'");
                }
                return newOrderNo;
            }
            else
            {
                var before = await _vendOrderDataAccess.GetVendOrderAsync(model.OrderNo);
                await _vendOrderDataAccess.UpdateVendOrderAsync(model);
                await _auditLog.LogUpdateAsync("Stock", "VendOrders", model.OrderNo, before, model, $"Updated RM Purchase Order '{model.OrderNo}'");
                return model.OrderNo;
            }
        }

        public async Task<bool> DeleteVendOrderAsync(string orderNo)
        {
            var before = await _vendOrderDataAccess.GetVendOrderAsync(orderNo);
            bool ok = await _vendOrderDataAccess.DeleteVendOrderAsync(orderNo);
            if (ok)
            {
                await _auditLog.LogDeleteAsync("Stock", "VendOrders", orderNo, before, $"Deleted RM Purchase Order '{orderNo}'");
            }
            return ok;
        }

        public Task<string> GetNextOrderNoAsync()
        {
            return _vendOrderDataAccess.GetNextOrderNoAsync();
        }
    }
}
