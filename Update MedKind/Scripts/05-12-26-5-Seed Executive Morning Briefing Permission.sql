-- ============================================================================
-- Seed Executive Morning Briefing Permission & Settings Table
-- Database-independent & 100% idempotent.
-- ============================================================================
IF OBJECT_ID('dbo.MenuOptions', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.MenuOptions WHERE OptionID = 'OfficeExecutiveBriefing')
    BEGIN
        INSERT INTO dbo.MenuOptions (OptionID, OptionName, ModuleName, FormName)
        VALUES ('OfficeExecutiveBriefing', 'Executive Morning Briefing (WhatsApp)', 'IntraOffice', NULL);
    END
END
GO

IF OBJECT_ID('dbo.ExecutiveBriefingSettings', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ExecutiveBriefingSettings (
        Id INT NOT NULL PRIMARY KEY,
        ConfigJson NVARCHAR(MAX) NOT NULL,
        LastSentDate DATE NULL,
        UpdatedBy NVARCHAR(100) NULL,
        UpdatedAt DATETIME NOT NULL DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.ExecutiveBriefingSettings WHERE Id = 1)
BEGIN
    INSERT INTO dbo.ExecutiveBriefingSettings (Id, ConfigJson)
    VALUES (1, '{"Enabled":false,"SendTime":"08:30","SkipSunday":true,"SendVisualImage":true,"MonthlyShipmentTargetUsd":0,"IncludeOrders":true,"IncludeShipments":true,"IncludeAttendance":true,"IncludeProduction":true,"IncludeApprovals":true,"IncludeCheques":true,"Recipients":[]}');
END
GO
