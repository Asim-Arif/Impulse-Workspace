-- ============================================================================
-- IntraOffice Task Board: Add LinkedCustCodes / LinkedOrders to dbo.TaskItems
-- and seed User Management permission OfficeCreateTask in dbo.MenuOptions.
-- Database-independent & 100% idempotent.
-- ============================================================================
IF OBJECT_ID('dbo.TaskItems', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('dbo.TaskItems', 'LinkedCustCodes') IS NULL
    BEGIN
        ALTER TABLE dbo.TaskItems ADD LinkedCustCodes NVARCHAR(MAX) NULL;
    END

    IF COL_LENGTH('dbo.TaskItems', 'LinkedOrders') IS NULL
    BEGIN
        ALTER TABLE dbo.TaskItems ADD LinkedOrders NVARCHAR(MAX) NULL;
    END
END
GO

IF OBJECT_ID('dbo.MenuOptions', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.MenuOptions WHERE OptionID = 'OfficeCreateTask')
    BEGIN
        INSERT INTO dbo.MenuOptions (OptionID, OptionName, ModuleName, FormName)
        VALUES ('OfficeCreateTask', 'Create New Task (Task Board)', 'IntraOffice', NULL);
    END
END
GO
