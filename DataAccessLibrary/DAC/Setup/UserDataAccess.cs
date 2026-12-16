using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using Dapper;
using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.Setup;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;

namespace DataAccessLibrary.DAC.Setup
{
    public class UserDataAccess : IUserDataAccess
    {
        private readonly string _connectionString;
        private readonly ILogger<UserDataAccess> _logger;

        public UserDataAccess(IConfiguration configuration, ILogger<UserDataAccess> logger)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
            _logger = logger;
        }

        private IDbConnection CreateConnection() => new SqlConnection(_connectionString);

        public async Task<List<UserModel>> GetUsersAsync(string? search = null, bool? activeOnly = null)
        {
            try
            {
                using var db = CreateConnection();
                var sql = @"
                    SELECT 
                        u.UserID,
                        u.UserName,
                        u.Password,
                        u.FullUserName,
                        u.EmpID,
                        COALESCE(u.InActive, 0) AS InActive,
                        COALESCE(u.UserManagement, 0) AS UserManagement,
                        COALESCE(u.ChangePassword, 0) AS ChangePassword,
                        COALESCE(u.AllowOutsideAccess, 0) AS AllowOutsideAccess,
                        COALESCE(u.CompanyMainLink, 0) AS CompanyMainLink,
                        COALESCE(u.FinancialMainLink, 0) AS FinancialMainLink,
                        COALESCE(u.PayrollMainLink, 0) AS PayrollMainLink,
                        COALESCE(u.ExportMainLink, 0) AS ExportMainLink,
                        COALESCE(u.StockMainLink, 0) AS StockMainLink,
                        COALESCE(u.ProductionMainLink, 0) AS ProductionMainLink,
                        COALESCE(u.DashBoardMainLink, 0) AS DashBoardMainLink,
                        COALESCE(u.QMSMainLink, 0) AS QMSMainLink,
                        COALESCE(u.FixedAssetsMainLink, 0) AS FixedAssetsMainLink,
                        COALESCE(u.BudgetingMainLink, 0) AS BudgetingMainLink,
                        COALESCE(u.GateMainLink, 0) AS GateMainLink,
                        COALESCE(u.SamplingMainLink, 0) AS SamplingMainLink,
                        COALESCE(u.HelpMainLink, 0) AS HelpMainLink,
                        COALESCE(u.IntraOfficeMainLink, 0) AS IntraOfficeMainLink,
                        COALESCE(u.SetupMainLink, 0) AS SetupMainLink,
                        COALESCE(u.OpenCommandCenter, 0) AS OpenCommandCenter,
                        COALESCE(u.RestrictedItemProfile, 0) AS RestrictedItemProfile,
                        COALESCE(u.GeneralInfoItemProfile, 0) AS GeneralInfoItemProfile,
                        COALESCE(u.ProcessesItemProfile, 0) AS ProcessesItemProfile,
                        COALESCE(u.WeightItemProfile, 0) AS WeightItemProfile,
                        COALESCE(u.PriceItemProfile, 0) AS PriceItemProfile,
                        COALESCE(u.ReferencesItemProfile, 0) AS ReferencesItemProfile,
                        COALESCE(u.PictureItemProfile, 0) AS PictureItemProfile,
                        COALESCE(u.RMItemProfile, 0) AS RMItemProfile,
                        COALESCE(u.ShipInfoItemProfile, 0) AS ShipInfoItemProfile,
                        COALESCE(u.RestrictCompanyCatalogEditing, 0) AS RestrictCompanyCatalogEditing,
                        COALESCE(u.AuthorizeVouchers, 0) AS AuthorizeVouchers,
                        COALESCE(u.AuthorizeIssuance, 0) AS AuthorizeIssuance,
                        COALESCE(u.PostMakerBill, 0) AS PostMakerBill,
                        COALESCE(u.ChangeRateonIssuance, 0) AS ChangeRateonIssuance,
                        COALESCE(u.ChangeRateMakerAssign, 0) AS ChangeRateMakerAssign,
                        COALESCE(u.MakerBill_EditRate, 0) AS MakerBill_EditRate,
                        COALESCE(u.HideRateMakerAssign, 0) AS HideRateMakerAssign,
                        COALESCE(u.AddEditCustomerComplaint, 0) AS AddEditCustomerComplaint,
                        COALESCE(u.EditFollowUp, 0) AS EditFollowUp,
                        COALESCE(u.CloseCAPA, 0) AS CloseCAPA,
                        COALESCE(u.BackupData, 0) AS BackupData,
                        COALESCE(u.RestoreData, 0) AS RestoreData,
                        COALESCE(u.HicoVisible, 0) AS HicoVisible,
                        COALESCE(u.AddProdPlan, 0) AS AddProdPlan,
                        COALESCE(u.ShowTips, 0) AS ShowTips,
                        COALESCE(u.Show_Customer_Order_No, 0) AS Show_Customer_Order_No,
                        e.name AS EmployeeName,
                        e.Designation,
                        d.name AS DepartmentName,
                        e.Phone1 AS CellNo
                    FROM Users u
                    LEFT JOIN Employees e ON u.EmpID = e.empid
                    LEFT JOIN Departments d ON e.deptid = d.deptid
                    WHERE (@Search IS NULL OR u.UserName LIKE @SearchParam OR u.FullUserName LIKE @SearchParam OR e.name LIKE @SearchParam OR d.name LIKE @SearchParam)
                      AND (@ActiveOnly IS NULL OR (@ActiveOnly = 1 AND COALESCE(u.InActive, 0) = 0) OR (@ActiveOnly = 0 AND COALESCE(u.InActive, 0) = 1))
                    ORDER BY u.UserName ASC";

                var searchParam = string.IsNullOrWhiteSpace(search) ? null : $"%{search.Trim()}%";
                var result = await db.QueryAsync<UserModel>(sql, new { Search = search, SearchParam = searchParam, ActiveOnly = activeOnly });
                var users = result.ToList();

                if (users.Count > 0)
                {
                    const string rolesSql = "SELECT UserID, User_Role FROM Users_User_Roles ORDER BY UserID, User_Role";
                    var roleRows = await db.QueryAsync<(int UserID, string User_Role)>(rolesSql);
                    var roleMap = roleRows
                        .GroupBy(r => r.UserID)
                        .ToDictionary(g => g.Key, g => g.Select(r => r.User_Role).ToList());

                    foreach (var user in users)
                    {
                        if (roleMap.TryGetValue(user.UserID, out var roles))
                        {
                            user.AssignedRoles = roles;
                        }
                    }

                    const string exemptListSql = @"
                        IF COL_LENGTH('dbo.Users', 'ExemptIdleTimeout') IS NOT NULL
                        BEGIN
                            EXEC sp_executesql N'SELECT UserID, COALESCE(ExemptIdleTimeout, 0) AS ExemptIdleTimeout FROM dbo.Users';
                        END";
                    var exemptRows = await db.QueryAsync<(int UserID, bool ExemptIdleTimeout)>(exemptListSql);
                    var exemptMap = exemptRows.ToDictionary(r => r.UserID, r => r.ExemptIdleTimeout);
                    foreach (var user in users)
                    {
                        if (exemptMap.TryGetValue(user.UserID, out var exempt))
                        {
                            user.ExemptIdleTimeout = exempt;
                        }
                    }
                }

                return users;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error fetching users list");
                return new List<UserModel>();
            }
        }

        public async Task<UserModel?> GetUserByIdAsync(int userId)
        {
            try
            {
                using var db = CreateConnection();
                var sql = @"
                    SELECT 
                        u.UserID,
                        u.UserName,
                        u.Password,
                        u.FullUserName,
                        u.EmpID,
                        COALESCE(u.InActive, 0) AS InActive,
                        COALESCE(u.UserManagement, 0) AS UserManagement,
                        COALESCE(u.ChangePassword, 0) AS ChangePassword,
                        COALESCE(u.AllowOutsideAccess, 0) AS AllowOutsideAccess,
                        COALESCE(u.CompanyMainLink, 0) AS CompanyMainLink,
                        COALESCE(u.FinancialMainLink, 0) AS FinancialMainLink,
                        COALESCE(u.PayrollMainLink, 0) AS PayrollMainLink,
                        COALESCE(u.ExportMainLink, 0) AS ExportMainLink,
                        COALESCE(u.StockMainLink, 0) AS StockMainLink,
                        COALESCE(u.ProductionMainLink, 0) AS ProductionMainLink,
                        COALESCE(u.DashBoardMainLink, 0) AS DashBoardMainLink,
                        COALESCE(u.QMSMainLink, 0) AS QMSMainLink,
                        COALESCE(u.FixedAssetsMainLink, 0) AS FixedAssetsMainLink,
                        COALESCE(u.BudgetingMainLink, 0) AS BudgetingMainLink,
                        COALESCE(u.GateMainLink, 0) AS GateMainLink,
                        COALESCE(u.SamplingMainLink, 0) AS SamplingMainLink,
                        COALESCE(u.HelpMainLink, 0) AS HelpMainLink,
                        COALESCE(u.IntraOfficeMainLink, 0) AS IntraOfficeMainLink,
                        COALESCE(u.SetupMainLink, 0) AS SetupMainLink,
                        COALESCE(u.OpenCommandCenter, 0) AS OpenCommandCenter,
                        COALESCE(u.RestrictedItemProfile, 0) AS RestrictedItemProfile,
                        COALESCE(u.GeneralInfoItemProfile, 0) AS GeneralInfoItemProfile,
                        COALESCE(u.ProcessesItemProfile, 0) AS ProcessesItemProfile,
                        COALESCE(u.WeightItemProfile, 0) AS WeightItemProfile,
                        COALESCE(u.PriceItemProfile, 0) AS PriceItemProfile,
                        COALESCE(u.ReferencesItemProfile, 0) AS ReferencesItemProfile,
                        COALESCE(u.PictureItemProfile, 0) AS PictureItemProfile,
                        COALESCE(u.RMItemProfile, 0) AS RMItemProfile,
                        COALESCE(u.ShipInfoItemProfile, 0) AS ShipInfoItemProfile,
                        COALESCE(u.RestrictCompanyCatalogEditing, 0) AS RestrictCompanyCatalogEditing,
                        COALESCE(u.AuthorizeVouchers, 0) AS AuthorizeVouchers,
                        COALESCE(u.AuthorizeIssuance, 0) AS AuthorizeIssuance,
                        COALESCE(u.PostMakerBill, 0) AS PostMakerBill,
                        COALESCE(u.ChangeRateonIssuance, 0) AS ChangeRateonIssuance,
                        COALESCE(u.ChangeRateMakerAssign, 0) AS ChangeRateMakerAssign,
                        COALESCE(u.MakerBill_EditRate, 0) AS MakerBill_EditRate,
                        COALESCE(u.HideRateMakerAssign, 0) AS HideRateMakerAssign,
                        COALESCE(u.AddEditCustomerComplaint, 0) AS AddEditCustomerComplaint,
                        COALESCE(u.EditFollowUp, 0) AS EditFollowUp,
                        COALESCE(u.CloseCAPA, 0) AS CloseCAPA,
                        COALESCE(u.BackupData, 0) AS BackupData,
                        COALESCE(u.RestoreData, 0) AS RestoreData,
                        COALESCE(u.HicoVisible, 0) AS HicoVisible,
                        COALESCE(u.AddProdPlan, 0) AS AddProdPlan,
                        COALESCE(u.ShowTips, 0) AS ShowTips,
                        COALESCE(u.Show_Customer_Order_No, 0) AS Show_Customer_Order_No,
                        e.name AS EmployeeName,
                        e.Designation,
                        d.name AS DepartmentName,
                        e.Phone1 AS CellNo
                    FROM Users u
                    LEFT JOIN Employees e ON u.EmpID = e.empid
                    LEFT JOIN Departments d ON e.deptid = d.deptid
                    WHERE u.UserID = @UserID";

                var user = await db.QueryFirstOrDefaultAsync<UserModel>(sql, new { UserID = userId });
                if (user != null)
                {
                    const string rolesSql = "SELECT User_Role FROM Users_User_Roles WHERE UserID = @UserID ORDER BY User_Role";
                    var roles = await db.QueryAsync<string>(rolesSql, new { UserID = userId });
                    user.AssignedRoles = roles.ToList();

                    const string partsColsSql = @"
                        IF COL_LENGTH('dbo.Users', 'PartsMainLink') IS NOT NULL AND COL_LENGTH('dbo.Users', 'PartsProductionMainLink') IS NOT NULL
                        BEGIN
                            EXEC sp_executesql
                                N'SELECT COALESCE(PartsMainLink, 0) AS PartsMainLink, COALESCE(PartsProductionMainLink, 0) AS PartsProductionMainLink FROM dbo.Users WHERE UserID = @UserID',
                                N'@UserID int',
                                @UserID = @UserID;
                        END";
                    var partsFlags = await db.QueryFirstOrDefaultAsync<(bool PartsMainLink, bool PartsProductionMainLink)>(partsColsSql, new { UserID = userId });
                    user.PartsMainLink = partsFlags.PartsMainLink;
                    user.PartsProductionMainLink = partsFlags.PartsProductionMainLink;

                    const string exemptSql = @"
                        IF COL_LENGTH('dbo.Users', 'ExemptIdleTimeout') IS NOT NULL
                        BEGIN
                            EXEC sp_executesql
                                N'SELECT COALESCE(ExemptIdleTimeout, 0) FROM dbo.Users WHERE UserID = @UserID',
                                N'@UserID int',
                                @UserID = @UserID;
                        END";
                    user.ExemptIdleTimeout = await db.QueryFirstOrDefaultAsync<bool>(exemptSql, new { UserID = userId });
                }
                return user;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error fetching user by ID {UserID}", userId);
                return null;
            }
        }

        public async Task<UserModel?> GetUserByUserNameAsync(string userName)
        {
            try
            {
                using var db = CreateConnection();
                var sql = "SELECT * FROM Users WHERE UserName = @UserName";
                var user = await db.QueryFirstOrDefaultAsync<UserModel>(sql, new { UserName = userName });
                if (user != null)
                {
                    const string rolesSql = "SELECT User_Role FROM Users_User_Roles WHERE UserID = @UserID ORDER BY User_Role";
                    var roles = await db.QueryAsync<string>(rolesSql, new { UserID = user.UserID });
                    user.AssignedRoles = roles.ToList();
                }
                return user;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error fetching user by UserName {UserName}", userName);
                return null;
            }
        }

        public async Task<int> CreateUserAsync(UserModel user)
        {
            try
            {
                using var db = CreateConnection();
                var sql = @"
                    INSERT INTO Users (
                        UserName, Password, FullUserName, EmpID, InActive,
                        UserManagement, ChangePassword, AllowOutsideAccess,
                        CompanyMainLink, FinancialMainLink, PayrollMainLink, ExportMainLink, StockMainLink, ProductionMainLink, DashBoardMainLink, QMSMainLink, FixedAssetsMainLink, BudgetingMainLink, GateMainLink, SamplingMainLink, HelpMainLink, IntraOfficeMainLink, SetupMainLink, OpenCommandCenter,
                        RestrictedItemProfile, GeneralInfoItemProfile, ProcessesItemProfile, WeightItemProfile, PriceItemProfile, ReferencesItemProfile, PictureItemProfile, RMItemProfile, ShipInfoItemProfile, RestrictCompanyCatalogEditing,
                        AuthorizeVouchers, AuthorizeIssuance, PostMakerBill, ChangeRateonIssuance, ChangeRateMakerAssign, MakerBill_EditRate, HideRateMakerAssign, AddEditCustomerComplaint, EditFollowUp, CloseCAPA,
                        BackupData, RestoreData, HicoVisible, AddProdPlan, ShowTips, Show_Customer_Order_No
                    ) VALUES (
                        @UserName, @Password, @FullUserName, @EmpID, @InActive,
                        @UserManagement, @ChangePassword, @AllowOutsideAccess,
                        @CompanyMainLink, @FinancialMainLink, @PayrollMainLink, @ExportMainLink, @StockMainLink, @ProductionMainLink, @DashBoardMainLink, @QMSMainLink, @FixedAssetsMainLink, @BudgetingMainLink, @GateMainLink, @SamplingMainLink, @HelpMainLink, @IntraOfficeMainLink, @SetupMainLink, @OpenCommandCenter,
                        @RestrictedItemProfile, @GeneralInfoItemProfile, @ProcessesItemProfile, @WeightItemProfile, @PriceItemProfile, @ReferencesItemProfile, @PictureItemProfile, @RMItemProfile, @ShipInfoItemProfile, @RestrictCompanyCatalogEditing,
                        @AuthorizeVouchers, @AuthorizeIssuance, @PostMakerBill, @ChangeRateonIssuance, @ChangeRateMakerAssign, @MakerBill_EditRate, @HideRateMakerAssign, @AddEditCustomerComplaint, @EditFollowUp, @CloseCAPA,
                        @BackupData, @RestoreData, @HicoVisible, @AddProdPlan, @ShowTips, @Show_Customer_Order_No
                    );
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";

                int newUserId = await db.ExecuteScalarAsync<int>(sql, user);
                if (newUserId > 0)
                {
                    await SavePartsUserFlagsIfPresentAsync(db, newUserId, user.PartsMainLink, user.PartsProductionMainLink);
                    await SaveExemptIdleTimeoutIfPresentAsync(db, newUserId, user.ExemptIdleTimeout);
                }
                return newUserId;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error creating user {UserName}", user.UserName);
                throw;
            }
        }

        public async Task<bool> UpdateUserAsync(UserModel user)
        {
            try
            {
                using var db = CreateConnection();
                var sql = @"
                    UPDATE Users SET
                        UserName = @UserName,
                        FullUserName = @FullUserName,
                        EmpID = @EmpID,
                        InActive = @InActive,
                        UserManagement = @UserManagement,
                        ChangePassword = @ChangePassword,
                        AllowOutsideAccess = @AllowOutsideAccess,
                        CompanyMainLink = @CompanyMainLink,
                        FinancialMainLink = @FinancialMainLink,
                        PayrollMainLink = @PayrollMainLink,
                        ExportMainLink = @ExportMainLink,
                        StockMainLink = @StockMainLink,
                        ProductionMainLink = @ProductionMainLink,
                        DashBoardMainLink = @DashBoardMainLink,
                        QMSMainLink = @QMSMainLink,
                        FixedAssetsMainLink = @FixedAssetsMainLink,
                        BudgetingMainLink = @BudgetingMainLink,
                        GateMainLink = @GateMainLink,
                        SamplingMainLink = @SamplingMainLink,
                        HelpMainLink = @HelpMainLink,
                        IntraOfficeMainLink = @IntraOfficeMainLink,
                        SetupMainLink = @SetupMainLink,
                        OpenCommandCenter = @OpenCommandCenter,
                        RestrictedItemProfile = @RestrictedItemProfile,
                        GeneralInfoItemProfile = @GeneralInfoItemProfile,
                        ProcessesItemProfile = @ProcessesItemProfile,
                        WeightItemProfile = @WeightItemProfile,
                        PriceItemProfile = @PriceItemProfile,
                        ReferencesItemProfile = @ReferencesItemProfile,
                        PictureItemProfile = @PictureItemProfile,
                        RMItemProfile = @RMItemProfile,
                        ShipInfoItemProfile = @ShipInfoItemProfile,
                        RestrictCompanyCatalogEditing = @RestrictCompanyCatalogEditing,
                        AuthorizeVouchers = @AuthorizeVouchers,
                        AuthorizeIssuance = @AuthorizeIssuance,
                        PostMakerBill = @PostMakerBill,
                        ChangeRateonIssuance = @ChangeRateonIssuance,
                        ChangeRateMakerAssign = @ChangeRateMakerAssign,
                        MakerBill_EditRate = @MakerBill_EditRate,
                        HideRateMakerAssign = @HideRateMakerAssign,
                        AddEditCustomerComplaint = @AddEditCustomerComplaint,
                        EditFollowUp = @EditFollowUp,
                        CloseCAPA = @CloseCAPA,
                        BackupData = @BackupData,
                        RestoreData = @RestoreData,
                        HicoVisible = @HicoVisible,
                        AddProdPlan = @AddProdPlan,
                        ShowTips = @ShowTips,
                        Show_Customer_Order_No = @Show_Customer_Order_No
                    WHERE UserID = @UserID";

                var rows = await db.ExecuteAsync(sql, user);
                if (rows > 0)
                {
                    await SavePartsUserFlagsIfPresentAsync(db, user.UserID, user.PartsMainLink, user.PartsProductionMainLink);
                    await SaveExemptIdleTimeoutIfPresentAsync(db, user.UserID, user.ExemptIdleTimeout);
                }
                return rows > 0;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error updating user ID {UserID}", user.UserID);
                throw;
            }
        }

        private static async Task SavePartsUserFlagsIfPresentAsync(IDbConnection db, int userId, bool partsMainLink, bool partsProductionMainLink)
        {
            const string partsUpdateSql = @"
                IF COL_LENGTH('dbo.Users', 'PartsMainLink') IS NOT NULL AND COL_LENGTH('dbo.Users', 'PartsProductionMainLink') IS NOT NULL
                BEGIN
                    EXEC sp_executesql
                        N'UPDATE dbo.Users SET PartsMainLink = @PartsMainLink, PartsProductionMainLink = @PartsProductionMainLink WHERE UserID = @UserID',
                        N'@PartsMainLink bit, @PartsProductionMainLink bit, @UserID int',
                        @PartsMainLink = @PartsMainLink, @PartsProductionMainLink = @PartsProductionMainLink, @UserID = @UserID;
                END";
            await db.ExecuteAsync(partsUpdateSql, new { UserID = userId, PartsMainLink = partsMainLink, PartsProductionMainLink = partsProductionMainLink });
        }

        private static async Task SaveExemptIdleTimeoutIfPresentAsync(IDbConnection db, int userId, bool exemptIdleTimeout)
        {
            const string exemptUpdateSql = @"
                IF COL_LENGTH('dbo.Users', 'ExemptIdleTimeout') IS NOT NULL
                BEGIN
                    EXEC sp_executesql
                        N'UPDATE dbo.Users SET ExemptIdleTimeout = @ExemptIdleTimeout WHERE UserID = @UserID',
                        N'@ExemptIdleTimeout bit, @UserID int',
                        @ExemptIdleTimeout = @ExemptIdleTimeout, @UserID = @UserID;
                END";
            await db.ExecuteAsync(exemptUpdateSql, new { UserID = userId, ExemptIdleTimeout = exemptIdleTimeout });
        }

        public async Task<bool> ToggleUserStatusAsync(int userId, bool inActive)
        {
            try
            {
                using var db = CreateConnection();
                var sql = "UPDATE Users SET InActive = @InActive WHERE UserID = @UserID";
                var rows = await db.ExecuteAsync(sql, new { UserID = userId, InActive = inActive });
                return rows > 0;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error toggling status for user ID {UserID}", userId);
                return false;
            }
        }

        public async Task<bool> ResetPasswordAsync(int userId, string newPassword)
        {
            try
            {
                using var db = CreateConnection();
                var sql = "UPDATE Users SET Password = @Password WHERE UserID = @UserID";
                var rows = await db.ExecuteAsync(sql, new { UserID = userId, Password = newPassword });
                return rows > 0;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error resetting password for user ID {UserID}", userId);
                return false;
            }
        }

        public async Task<bool> DeleteUserAsync(int userId)
        {
            try
            {
                using var db = CreateConnection();
                var sql = "DELETE FROM Users WHERE UserID = @UserID";
                var rows = await db.ExecuteAsync(sql, new { UserID = userId });
                return rows > 0;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error deleting user ID {UserID}", userId);
                return false;
            }
        }

        public async Task<int> GetTotalUsersCountAsync()
        {
            try
            {
                using var db = CreateConnection();
                var sql = "SELECT COUNT(1) FROM Users";
                return await db.ExecuteScalarAsync<int>(sql);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error getting total users count");
                return 0;
            }
        }

        public async Task<int> GetActiveUsersCountAsync()
        {
            try
            {
                using var db = CreateConnection();
                var sql = "SELECT COUNT(1) FROM Users WHERE COALESCE(InActive, 0) = 0";
                return await db.ExecuteScalarAsync<int>(sql);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error getting active users count");
                return 0;
            }
        }

        public async Task<int> CopyUserAsync(int fromUserId, string newUserName, string? password = null, string? fullUserName = null)
        {
            try
            {
                using var db = CreateConnection();
                var parameters = new DynamicParameters();
                parameters.Add("@FromID", fromUserId);
                parameters.Add("@NewUserName", newUserName);

                await db.ExecuteAsync("SP_CopyUser", parameters, commandType: CommandType.StoredProcedure);

                var newId = await db.QueryFirstOrDefaultAsync<int>(
                    "SELECT UserID FROM Users WHERE UserName = @NewUserName",
                    new { NewUserName = newUserName }
                );

                if (newId > 0)
                {
                    const string copyRolesSql = @"
                        DELETE FROM Users_User_Roles WHERE UserID = @TargetUserId;
                        INSERT INTO Users_User_Roles (UserID, User_Role)
                        SELECT @TargetUserId, User_Role
                        FROM Users_User_Roles
                        WHERE UserID = @SourceUserId;";
                    await db.ExecuteAsync(copyRolesSql, new { SourceUserId = fromUserId, TargetUserId = newId });

                    const string copyCustomersSql = @"
                        DELETE FROM Users_Customers WHERE UserID = @TargetUserId;
                        INSERT INTO Users_Customers (UserID, CustCode)
                        SELECT @TargetUserId, CustCode
                        FROM Users_Customers
                        WHERE UserID = @SourceUserId;";
                    await db.ExecuteAsync(copyCustomersSql, new { SourceUserId = fromUserId, TargetUserId = newId });

                    const string copyStoresSql = @"
                        DELETE FROM Users_Stores WHERE UserID = @TargetUserId;
                        INSERT INTO Users_Stores (UserID, Store_RefID)
                        SELECT @TargetUserId, Store_RefID
                        FROM Users_Stores
                        WHERE UserID = @SourceUserId;";
                    await db.ExecuteAsync(copyStoresSql, new { SourceUserId = fromUserId, TargetUserId = newId });
                }

                if (newId > 0 && (!string.IsNullOrWhiteSpace(password) || !string.IsNullOrWhiteSpace(fullUserName)))
                {
                    var updates = new List<string>();
                    var updateParams = new DynamicParameters();
                    updateParams.Add("@UserID", newId);

                    if (!string.IsNullOrWhiteSpace(password))
                    {
                        updates.Add("Password = @Password");
                        updateParams.Add("@Password", password);
                    }
                    if (!string.IsNullOrWhiteSpace(fullUserName))
                    {
                        updates.Add("FullUserName = @FullUserName");
                        updateParams.Add("@FullUserName", fullUserName);
                    }

                    var updateSql = $"UPDATE Users SET {string.Join(", ", updates)} WHERE UserID = @UserID";
                    await db.ExecuteAsync(updateSql, updateParams);
                }

                return newId;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error copying user ID {FromID} to {NewUserName}", fromUserId, newUserName);
                throw;
            }
        }

        public async Task<List<UserCustomerPermissionModel>> GetCustomersWithUserAssignmentAsync(int userId)
        {
            try
            {
                using var db = CreateConnection();
                const string sql = @"
                    SELECT 
                        fc.CustCode, 
                        ISNULL(fc.Name, '') AS CustomerName, 
                        ISNULL(fc.Country, '') AS Country,
                        CASE WHEN uc.CustCode IS NOT NULL THEN CAST(1 AS BIT) ELSE CAST(0 AS BIT) END AS IsAssigned
                    FROM ForeignCustomers fc
                    LEFT JOIN Users_Customers uc ON fc.CustCode = uc.CustCode AND uc.UserID = @UserId
                    ORDER BY fc.CustCode ASC";

                var list = await db.QueryAsync<UserCustomerPermissionModel>(sql, new { UserId = userId });
                return list.ToList();
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error fetching customers with assignments for User ID {UserId}", userId);
                return new List<UserCustomerPermissionModel>();
            }
        }

        public async Task<List<UserStorePermissionModel>> GetStoresWithUserAssignmentAsync(int userId)
        {
            try
            {
                using var db = CreateConnection();
                const string sql = @"
                    SELECT 
                        s.EntryID AS StoreId, 
                        ISNULL(s.StoreName, '') AS StoreName,
                        CASE WHEN us.Store_RefID IS NOT NULL THEN CAST(1 AS BIT) ELSE CAST(0 AS BIT) END AS IsAssigned
                    FROM Stores s
                    LEFT JOIN Users_Stores us ON s.EntryID = us.Store_RefID AND us.UserID = @UserId
                    ORDER BY s.StoreName ASC";

                var list = await db.QueryAsync<UserStorePermissionModel>(sql, new { UserId = userId });
                return list.ToList();
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error fetching stores with assignments for User ID {UserId}", userId);
                return new List<UserStorePermissionModel>();
            }
        }

        public async Task<bool> SaveUserCustomersAsync(int userId, IEnumerable<string> custCodes)
        {
            try
            {
                using var db = CreateConnection();
                if (db.State != ConnectionState.Open) db.Open();
                using var tran = db.BeginTransaction();
                try
                {
                    await db.ExecuteAsync("DELETE FROM Users_Customers WHERE UserID = @UserId", new { UserId = userId }, tran);

                    if (custCodes != null)
                    {
                        var items = custCodes
                            .Where(c => !string.IsNullOrWhiteSpace(c))
                            .Select(c => new { UserID = userId, CustCode = c })
                            .ToList();

                        if (items.Any())
                        {
                            await db.ExecuteAsync("INSERT INTO Users_Customers (UserID, CustCode) VALUES (@UserID, @CustCode)", items, tran);
                        }
                    }

                    tran.Commit();
                    return true;
                }
                catch
                {
                    tran.Rollback();
                    throw;
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error saving customer assignments for User ID {UserId}", userId);
                return false;
            }
        }

        public async Task<bool> SaveUserStoresAsync(int userId, IEnumerable<int> storeIds)
        {
            try
            {
                using var db = CreateConnection();
                if (db.State != ConnectionState.Open) db.Open();
                using var tran = db.BeginTransaction();
                try
                {
                    await db.ExecuteAsync("DELETE FROM Users_Stores WHERE UserID = @UserId", new { UserId = userId }, tran);

                    if (storeIds != null)
                    {
                        var items = storeIds
                            .Where(id => id > 0)
                            .Select(id => new { UserID = userId, Store_RefID = id })
                            .ToList();

                        if (items.Any())
                        {
                            await db.ExecuteAsync("INSERT INTO Users_Stores (UserID, Store_RefID) VALUES (@UserID, @Store_RefID)", items, tran);
                        }
                    }

                    tran.Commit();
                    return true;
                }
                catch
                {
                    tran.Rollback();
                    throw;
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error saving store assignments for User ID {UserId}", userId);
                return false;
            }
        }

        public async Task<List<UserAllowedComputerModel>> GetAllowedComputersAsync(int userId)
        {
            try
            {
                using var db = CreateConnection();
                const string sql = @"
                    SELECT EntryID, UserID, ISNULL(MachineName, '') AS MachineName
                    FROM dbo.Users_AllowedComputers
                    WHERE UserID = @UserId
                    ORDER BY EntryID";
                var rows = await db.QueryAsync<UserAllowedComputerModel>(sql, new { UserId = userId });
                return rows.ToList();
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error loading allowed computers for User ID {UserId}", userId);
                return new List<UserAllowedComputerModel>();
            }
        }

        public async Task<int> AddAllowedComputerAsync(int userId, string machineName)
        {
            string trimmed = (machineName ?? string.Empty).Trim();
            if (userId <= 0 || string.IsNullOrWhiteSpace(trimmed))
                return 0;

            try
            {
                using var db = CreateConnection();
                const string checkSql = @"
                    SELECT TOP 1 EntryID
                    FROM dbo.Users_AllowedComputers
                    WHERE UserID = @UserId AND LOWER(LTRIM(RTRIM(ISNULL(MachineName, '')))) = LOWER(@MachineName)";
                var existing = await db.QueryFirstOrDefaultAsync<int?>(checkSql, new { UserId = userId, MachineName = trimmed });
                if (existing.HasValue && existing.Value > 0)
                    return existing.Value;

                const string insertSql = @"
                    INSERT INTO dbo.Users_AllowedComputers (UserID, MachineName)
                    VALUES (@UserId, @MachineName);
                    SELECT CAST(SCOPE_IDENTITY() AS INT);";
                return await db.ExecuteScalarAsync<int>(insertSql, new { UserId = userId, MachineName = trimmed });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error adding allowed computer {MachineName} for User ID {UserId}", trimmed, userId);
                throw;
            }
        }

        public async Task<bool> RemoveAllowedComputerAsync(int entryId)
        {
            try
            {
                using var db = CreateConnection();
                int affected = await db.ExecuteAsync(
                    "DELETE FROM dbo.Users_AllowedComputers WHERE EntryID = @EntryId",
                    new { EntryId = entryId });
                return affected > 0;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error removing allowed computer EntryID {EntryId}", entryId);
                return false;
            }
        }
    }
}
