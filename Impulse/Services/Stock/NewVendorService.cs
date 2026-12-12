using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace Impulse.Services.Stock
{
    public class NewVendorService : INewVendorService
    {
        private readonly INewVendorDataAccess _newVendorDataAccess;
        private readonly IAuditLogService _auditLog;

        public NewVendorService(INewVendorDataAccess newVendorDataAccess, IAuditLogService auditLog)
        {
            _newVendorDataAccess = newVendorDataAccess;
            _auditLog = auditLog;
        }

        public Task<List<NewVendorViewModel>> GetVendorsAsync()
        {
            return _newVendorDataAccess.GetVendorsAsync();
        }

        public Task<NewVendorViewModel> GetVendorByIdAsync(int id)
        {
            return _newVendorDataAccess.GetVendorByIdAsync(id);
        }

        public Task<string> GetNextMakerNoAsync()
        {
            return _newVendorDataAccess.GetNextMakerNoAsync();
        }

        public async Task<int> InsertVendorAsync(NewVendorViewModel model)
        {
            int id = await _newVendorDataAccess.InsertVendorAsync(model);
            if (id > 0)
            {
                await _auditLog.LogCreateAsync("Stock", "Vendor", id.ToString(), model,
                    $"Created Vendor '{model.VendorName}' (#{id})");
            }
            return id;
        }

        public async Task UpdateVendorAsync(NewVendorViewModel model)
        {
            var before = model.VendID > 0 ? await _newVendorDataAccess.GetVendorByIdAsync(model.VendID) : null;
            await _newVendorDataAccess.UpdateVendorAsync(model);
            await _auditLog.LogUpdateAsync("Stock", "Vendor", model.VendID.ToString(), before, model,
                $"Updated Vendor '{model.VendorName}' (#{model.VendID})");
        }

        public async Task DeleteVendorAsync(int id)
        {
            var before = await _newVendorDataAccess.GetVendorByIdAsync(id);
            await _newVendorDataAccess.DeleteVendorAsync(id);
            await _auditLog.LogDeleteAsync("Stock", "Vendor", id.ToString(), before ?? (object)new { VendID = id },
                $"Deleted Vendor '{before?.VendorName ?? id.ToString()}' (#{id})");
        }

        public async Task ToggleVendorStatusAsync(string accNo, bool makeActive)
        {
            await _newVendorDataAccess.ToggleVendorStatusAsync(accNo, makeActive);
            await _auditLog.LogUpdateAsync("Stock", "Vendor", accNo,
                new { Active = !makeActive },
                new { Active = makeActive },
                $"{(makeActive ? "Activated" : "Deactivated")} Vendor Account '{accNo}'");
        }
    }
}
