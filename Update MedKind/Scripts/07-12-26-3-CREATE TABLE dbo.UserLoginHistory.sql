-- ====================================================================================================
-- Date: 07-Dec-2026
-- Purpose: Create dbo.UserLoginHistory table to record user logins, failed/blocked attempts,
--          and logout timestamps + reasons (Manual, IdleTimeout, BrowserClosed, RemoteExpired).
-- Database-independent & 100% idempotent.
-- ====================================================================================================

IF OBJECT_ID('dbo.UserLoginHistory', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.UserLoginHistory (
        EntryID       BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_UserLoginHistory PRIMARY KEY,
        SessionToken  VARCHAR(64)          NOT NULL,
        UserID        INT                  NULL,
        UserName      NVARCHAR(100)        NOT NULL,
        Status        VARCHAR(30)          NOT NULL,
        FailureReason NVARCHAR(300)        NULL,
        IpAddress     VARCHAR(64)          NULL,
        Browser       NVARCHAR(120)        NULL,
        UserAgent     NVARCHAR(500)        NULL,
        LoginTime     DATETIME             NOT NULL CONSTRAINT DF_UserLoginHistory_LoginTime DEFAULT (GETDATE()),
        LogoutTime    DATETIME             NULL,
        LogoutReason  VARCHAR(50)          NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_UserLoginHistory_LoginTime' AND object_id = OBJECT_ID('dbo.UserLoginHistory'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_UserLoginHistory_LoginTime ON dbo.UserLoginHistory (LoginTime DESC);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_UserLoginHistory_UserName_LoginTime' AND object_id = OBJECT_ID('dbo.UserLoginHistory'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_UserLoginHistory_UserName_LoginTime ON dbo.UserLoginHistory (UserName, LoginTime DESC);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_UserLoginHistory_SessionToken' AND object_id = OBJECT_ID('dbo.UserLoginHistory'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_UserLoginHistory_SessionToken ON dbo.UserLoginHistory (SessionToken);
END
GO
