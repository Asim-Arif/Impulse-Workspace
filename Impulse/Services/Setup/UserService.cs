using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.Setup;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Setup
{
    public class UserService : IUserService
    {
        private readonly IUserDataAccess _userDataAccess;
        private readonly IAuditLogService _auditLog;
        private readonly ILogger<UserService> _logger;

        public UserService(IUserDataAccess userDataAccess, IAuditLogService auditLog, ILogger<UserService> logger)
        {
            _userDataAccess = userDataAccess;
            _auditLog = auditLog;
            _logger = logger;
        }

        public async Task<List<UserModel>> GetUsersAsync(string? search = null, bool? activeOnly = null)
        {
            return await _userDataAccess.GetUsersAsync(search, activeOnly);
        }

        public async Task<UserModel?> GetUserByIdAsync(int userId)
        {
            return await _userDataAccess.GetUserByIdAsync(userId);
        }

        public async Task<UserModel?> GetUserByUserNameAsync(string userName)
        {
            return await _userDataAccess.GetUserByUserNameAsync(userName);
        }

        public async Task<(bool Success, string Message, int UserId)> CreateUserAsync(UserModel user)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(user.UserName))
                {
                    return (false, "Username is required.", 0);
                }

                user.UserName = user.UserName.Trim();

                // Check duplicate username
                var existing = await _userDataAccess.GetUserByUserNameAsync(user.UserName);
                if (existing != null)
                {
                    return (false, $"A user with username '{user.UserName}' already exists.", 0);
                }

                var newId = await _userDataAccess.CreateUserAsync(user);
                user.UserID = newId;
                await _auditLog.LogCreateAsync("Setup", "Users", $"{user.UserName} (#{newId})", user, $"Created user account '{user.UserName}'");
                return (true, "User created successfully.", newId);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error creating user {UserName}", user.UserName);
                return (false, $"Failed to create user: {ex.Message}", 0);
            }
        }

        public async Task<(bool Success, string Message)> UpdateUserAsync(UserModel user)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(user.UserName))
                {
                    return (false, "Username is required.");
                }

                user.UserName = user.UserName.Trim();

                // Check duplicate username for other user
                var existing = await _userDataAccess.GetUserByUserNameAsync(user.UserName);
                if (existing != null && existing.UserID != user.UserID)
                {
                    return (false, $"Username '{user.UserName}' is already assigned to another account.");
                }

                var before = await _userDataAccess.GetUserByIdAsync(user.UserID);
                var success = await _userDataAccess.UpdateUserAsync(user);
                if (success)
                {
                    await _auditLog.LogUpdateAsync("Setup", "Users", $"{user.UserName} (#{user.UserID})", before, user);
                }
                return success ? (true, "User updated successfully.") : (false, "No changes were recorded.");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error updating user ID {UserID}", user.UserID);
                return (false, $"Failed to update user: {ex.Message}");
            }
        }

        public async Task<bool> ToggleUserStatusAsync(int userId, bool inActive)
        {
            var before = await _userDataAccess.GetUserByIdAsync(userId);
            var ok = await _userDataAccess.ToggleUserStatusAsync(userId, inActive);
            if (ok)
            {
                string key = before != null ? $"{before.UserName} (#{userId})" : $"#{userId}";
                await _auditLog.LogActionAsync("Setup", "Users", key, "Update",
                    inActive ? $"Deactivated user account {key}" : $"Activated user account {key}",
                    new Dictionary<string, object?> { ["InActive"] = before?.InActive },
                    new Dictionary<string, object?> { ["InActive"] = inActive });
            }
            return ok;
        }

        public async Task<(bool Success, string Message)> ResetPasswordAsync(int userId, string newPassword)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(newPassword))
                {
                    return (false, "New password cannot be empty.");
                }

                var target = await _userDataAccess.GetUserByIdAsync(userId);
                var success = await _userDataAccess.ResetPasswordAsync(userId, newPassword.Trim());
                if (success)
                {
                    string key = target != null ? $"{target.UserName} (#{userId})" : $"#{userId}";
                    await _auditLog.LogActionAsync("Setup", "Users", key, "Update", $"Password reset for user {key}");
                }
                return success ? (true, "Password updated successfully.") : (false, "Failed to update password.");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error resetting password for user {UserID}", userId);
                return (false, $"Error resetting password: {ex.Message}");
            }
        }

        public async Task<bool> DeleteUserAsync(int userId)
        {
            var before = await _userDataAccess.GetUserByIdAsync(userId);
            var ok = await _userDataAccess.DeleteUserAsync(userId);
            if (ok)
            {
                string key = before != null ? $"{before.UserName} (#{userId})" : $"#{userId}";
                await _auditLog.LogDeleteAsync("Setup", "Users", key, before, $"Deleted user account {key}");
            }
            return ok;
        }

        public async Task<(int TotalUsers, int ActiveUsers, int InactiveUsers)> GetUserStatisticsAsync()
        {
            var total = await _userDataAccess.GetTotalUsersCountAsync();
            var active = await _userDataAccess.GetActiveUsersCountAsync();
            var inactive = Math.Max(0, total - active);
            return (total, active, inactive);
        }

        public async Task<(bool Success, string Message, int NewUserId)> CopyUserAsync(int fromUserId, string newUserName, string? password = null, string? fullUserName = null)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(newUserName))
                {
                    return (false, "New username is required.", 0);
                }

                newUserName = newUserName.Trim();

                // Check duplicate username
                var existing = await _userDataAccess.GetUserByUserNameAsync(newUserName);
                if (existing != null)
                {
                    return (false, $"A user with username '{newUserName}' already exists.", 0);
                }

                var sourceUser = await _userDataAccess.GetUserByIdAsync(fromUserId);
                if (sourceUser == null)
                {
                    return (false, $"Source user ID #{fromUserId} could not be found.", 0);
                }

                var newUserId = await _userDataAccess.CopyUserAsync(fromUserId, newUserName, password?.Trim(), fullUserName?.Trim());
                return (true, $"User profile '{sourceUser.UserName}' successfully copied to '{newUserName}'.", newUserId);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error copying user ID {FromUserId} to {NewUserName}", fromUserId, newUserName);
                return (false, $"Failed to copy user: {ex.Message}", 0);
            }
        }

        public async Task<List<UserCustomerPermissionModel>> GetCustomersWithUserAssignmentAsync(int userId)
        {
            return await _userDataAccess.GetCustomersWithUserAssignmentAsync(userId);
        }

        public async Task<List<UserStorePermissionModel>> GetStoresWithUserAssignmentAsync(int userId)
        {
            return await _userDataAccess.GetStoresWithUserAssignmentAsync(userId);
        }

        public async Task<(bool Success, string Message)> SaveUserCustomersAsync(int userId, IEnumerable<string> custCodes)
        {
            try
            {
                var success = await _userDataAccess.SaveUserCustomersAsync(userId, custCodes);
                return success
                    ? (true, "Customer access permissions saved successfully.")
                    : (false, "Failed to save customer access permissions.");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in SaveUserCustomersAsync for User ID {UserId}", userId);
                return (false, $"Error saving customer permissions: {ex.Message}");
            }
        }

        public async Task<(bool Success, string Message)> SaveUserStoresAsync(int userId, IEnumerable<int> storeIds)
        {
            try
            {
                var success = await _userDataAccess.SaveUserStoresAsync(userId, storeIds);
                return success
                    ? (true, "Store access permissions saved successfully.")
                    : (false, "Failed to save store access permissions.");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in SaveUserStoresAsync for User ID {UserId}", userId);
                return (false, $"Error saving store permissions: {ex.Message}");
            }
        }
    }
}
