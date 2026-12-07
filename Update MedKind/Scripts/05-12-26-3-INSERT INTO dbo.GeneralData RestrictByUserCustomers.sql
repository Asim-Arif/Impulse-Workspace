-- ============================================================================
-- Seed GeneralData Setting: RestrictByUserCustomers ('False' default; 'True' for Metro)
-- Database-independent & 100% idempotent.
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'RestrictByUserCustomers')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('RestrictByUserCustomers', 'False');
    END
END
GO
-- For Metro only:
-- UPDATE dbo.GeneralData SET DataValue = 'True' WHERE DataName = 'RestrictByUserCustomers';
 