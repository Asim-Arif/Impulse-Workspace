using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Models.Setup;

namespace DataAccessLibrary.Interface.Setup
{
    public interface IUserDataAccess
    {
        Task<List<UserModel>> GetUsersAsync(string? search = null, bool? activeOnly = null);
        Task<UserModel?> GetUserByIdAsync(int userId);
        Task<UserModel?> GetUserByUserNameAsync(string userName);
        Task<int> CreateUserAsync(UserModel user);
        Task<bool> UpdateUserAsync(UserModel user);
        Task<bool> ToggleUserStatusAsync(int userId, bool inActive);
        Task<bool> ResetPasswordAsync(int userId, string newPassword);
        Task<bool> DeleteUserAsync(int userId);
        Task<int> CopyUserAsync(int fromUserId, string newUserName, string? password = null, string? fullUserName = null);
        Task<int> GetTotalUsersCountAsync();
        Task<int> GetActiveUsersCountAsync();
        Task<List<UserCustomerPermissionModel>> GetCustomersWithUserAssignmentAsync(int userId);
        Task<List<UserStorePermissionModel>> GetStoresWithUserAssignmentAsync(int userId);
        Task<bool> SaveUserCustomersAsync(int userId, IEnumerable<string> custCodes);
        Task<bool> SaveUserStoresAsync(int userId, IEnumerable<int> storeIds);
        Task<List<UserAllowedComputerModel>> GetAllowedComputersAsync(int userId);
        Task<int> AddAllowedComputerAsync(int userId, string machineName);
        Task<bool> RemoveAllowedComputerAsync(int entryId);
    }
}
