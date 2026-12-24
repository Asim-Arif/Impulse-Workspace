using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Payroll;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace DataAccessLibrary.Interface.Payroll
{
    public interface IShortTermSheetDataAccess
    {
        Task<List<ShortTermSheetItemViewModel>> GetShortTermSheetDataAsync(DateTime date, string deptId);
        Task SaveShortTermSheetEntriesAsync(DateTime date, IEnumerable<ShortTermSheetSaveDto> items);
        Task<ShortTermPostingStatusModel> GetPostingStatusAsync(DateTime date, string deptId);
        Task<string> SavePostingRecordAtomicAsync(
            DateTime sheetMonthDate,
            DateTime postingDate,
            string deptId,
            VoucherViewModel? voucher,
            string chqNo,
            DateTime chqDT,
            int postingType,
            string userName,
            string machineName,
            IEnumerable<ShortTermSheetItemViewModel> items);
    }
}

