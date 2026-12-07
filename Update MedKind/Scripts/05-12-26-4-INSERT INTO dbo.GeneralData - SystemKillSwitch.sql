-- ============================================================================
-- Seed GeneralData Setting: SystemKillSwitch ('False' default; 'True' when locked)
-- Database-independent & 100% idempotent.
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'SystemKillSwitch')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('SystemKillSwitch', 'False');
    END
END
GO

