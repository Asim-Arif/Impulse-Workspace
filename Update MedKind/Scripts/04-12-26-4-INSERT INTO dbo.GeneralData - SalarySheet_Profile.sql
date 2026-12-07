-- ============================================================================
-- Seed GeneralData Setting: SalarySheet_Profile
-- Allowed values: 'Default' (MedKind/new clients), 'Metro', 'Wrangler', 'Tecno'
-- Database-independent & 100% idempotent.
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'SalarySheet_Profile')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('SalarySheet_Profile', 'Default');
    END
END
GO
-- Example per client:
-- UPDATE dbo.GeneralData SET DataValue = 'Metro'    WHERE DataName = 'SalarySheet_Profile';
-- UPDATE dbo.GeneralData SET DataValue = 'Wrangler' WHERE DataName = 'SalarySheet_Profile';
-- UPDATE dbo.GeneralData SET DataValue = 'Tecno'    WHERE DataName = 'SalarySheet_Profile';
 UPDATE dbo.GeneralData SET DataValue = 'Default'  WHERE DataName = 'SalarySheet_Profile'; -- MedKind

