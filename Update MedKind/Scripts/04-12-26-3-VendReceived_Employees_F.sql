-- ============================================================================
-- Fix dbo.VendReceived_Employees_F: Remove XML .value() so PTC_Repair_SP / PTC_SP
-- (and any other SP using SET ANSI_WARNINGS OFF) execute without Msg 1934.
-- Database-independent & 100% idempotent (SQL Server 2017+).
-- ============================================================================
CREATE OR ALTER FUNCTION [dbo].[VendReceived_Employees_F] (@EntryID INT)
RETURNS VARCHAR(1000)
AS
BEGIN
    DECLARE @ReturnStr VARCHAR(1000);

    SELECT @ReturnStr = STRING_AGG(CAST(E.Name AS VARCHAR(1000)), ', ')
    FROM dbo.VendReceived_Employees VRE
    INNER JOIN dbo.Employees E ON VRE.EmpID = E.EmpID
    WHERE VRE.VR_RefID = @EntryID;

    RETURN ISNULL(@ReturnStr, '');
END
GO
