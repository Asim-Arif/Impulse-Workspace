-- ============================================================================
-- WRANGLER-ONLY ACTIVATION SCRIPT: Inventory One-Click Report Dashboard
-- ============================================================================
-- WARNING: Execute this script ONLY on Wrangler's database!
--          Do NOT run this on other clients' databases and do NOT include
--          this script inside MASTER_MIGRATION_ALL_SCRIPTS.sql.
-- ============================================================================

IF EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'Enable_InventoryOneClickReport')
BEGIN
    UPDATE dbo.GeneralData
    SET DataValue = 'True'
    WHERE DataName = 'Enable_InventoryOneClickReport';
END
ELSE
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue)
    VALUES ('Enable_InventoryOneClickReport', 'True');
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.MenuOptions WHERE OptionID = 'DshInventoryOneClick')
BEGIN
    INSERT INTO dbo.MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('DshInventoryOneClick', 'Inventory One-Click Report', 'DashBoard', 'InventoryOneClickDashboard');
END
GO
