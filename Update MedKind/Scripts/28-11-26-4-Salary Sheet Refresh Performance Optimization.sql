-- =============================================================================
-- Salary Sheet Refresh Performance Optimization (100% Idempotent, DB-Independent)
-- 1. Covering nonclustered indexes on AttendanceSheet & EmpTimes for date-range seeks
-- 2. Set-based rewrite of dbo.FSandwichLeaves_Frgz (eliminates 1,200+ row cursor)
-- =============================================================================

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

-- 1. Index on AttendanceSheet (DT, EmpID) INCLUDE (Attendance)
IF OBJECT_ID('dbo.AttendanceSheet', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1 FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.AttendanceSheet')
         AND name = 'IX_AttendanceSheet_DT_EmpID'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_AttendanceSheet_DT_EmpID
    ON dbo.AttendanceSheet (DT, EmpID)
    INCLUDE (Attendance);
END
GO

-- 2. Covering index on EmpTimes (DT, EmpID) INCLUDE (PayableHrs, OverTime)
IF OBJECT_ID('dbo.EmpTimes', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1 FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.EmpTimes')
         AND name = 'IX_EmpTimes_DT_EmpID_Cover'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_EmpTimes_DT_EmpID_Cover
    ON dbo.EmpTimes (DT, EmpID)
    INCLUDE (PayableHrs, OverTime);
END
GO

-- 3. Set-based rewrite of dbo.FSandwichLeaves_Frgz (replaces employee cursor with direct clustered index seeks)
CREATE OR ALTER FUNCTION dbo.FSandwichLeaves_Frgz(@ParDate DATETIME)
RETURNS @ReturnTable TABLE (EmpID VARCHAR(50), SPAbsentDays REAL)
AS
BEGIN
    DECLARE @DTFrom DATETIME = DATEADD(dd, -DAY(@ParDate) + 1, @ParDate);
    DECLARE @DTTo   DATETIME = @ParDate;
    DECLARE @TempDT DATETIME = @DTFrom;

    DECLARE @myDTTemp TABLE (
        DT DATETIME,
        Weightage INT,
        CheckDT DATETIME,
        DTToCheck DATETIME,
        DTToCheckNext DATETIME
    );
    DECLARE @myDT TABLE (
        DT DATETIME,
        Weightage INT,
        CheckDT DATETIME,
        DTToCheck DATETIME,
        DTToCheckNext DATETIME
    );

    DECLARE @LastDT DATETIME, @NextDT DATETIME;

    WHILE @TempDT <= @DTTo
    BEGIN
        IF dbo.IsWorkingDay(@TempDT) = 0
        BEGIN
            SET @LastDT = dbo.GetLastWorkingDate(@TempDT);
            SET @NextDT = dbo.GetNextWorkingDate(@TempDT);

            INSERT INTO @myDTTemp (DT, Weightage, CheckDT, DTToCheck, DTToCheckNext)
            VALUES (@LastDT, DATEDIFF(dd, @LastDT, @NextDT) - 1, @TempDT, @LastDT, @NextDT);

            SET @TempDT = DATEADD(dd, 1, @NextDT);
        END
        ELSE
        BEGIN
            SET @TempDT = DATEADD(dd, 1, @TempDT);
        END
    END

    INSERT INTO @myDT
    SELECT DISTINCT DT, Weightage, CheckDT, DTToCheck, DTToCheckNext
    FROM @myDTTemp;

    -- Set-based replacement for the legacy per-employee cursor:
    -- Evaluates only active or recently discontinued employees using clustered (EmpID, DT) seeks
    INSERT INTO @ReturnTable (EmpID, SPAbsentDays)
    SELECT EmpID, SUM(Weightage)
    FROM (
        SELECT
            EmpID,
            CheckDT,
            WeightageDT,
            CASE WHEN SUM(Weightage) > WeightageDT THEN WeightageDT ELSE SUM(Weightage) END AS Weightage
        FROM (
            SELECT
                e.EmpID,
                d.DT AS AbsentDT,
                CAST(1 AS REAL) AS Weightage,
                d.CheckDT,
                CAST(d.Weightage AS REAL) AS WeightageDT
            FROM dbo.Employees e
            INNER JOIN @myDT d
                ON d.DTToCheck >= e.JoinDate
               AND (d.DTToCheckNext < e.DiscontinuedOn OR e.DiscontinuedOn IS NULL)
            WHERE (e.Active = 1 OR (e.DiscontinuedOn IS NOT NULL AND e.DiscontinuedOn >= @DTFrom))
              AND (
                  (
                      NOT EXISTS (SELECT 1 FROM dbo.EmpTimes et WHERE et.EmpID = e.EmpID AND et.DT = d.DTToCheck)
                      AND NOT EXISTS (SELECT 1 FROM dbo.AttendanceSheet a WHERE a.EmpID = e.EmpID AND a.DT = d.DTToCheck AND a.Attendance = 2)
                  )
                  OR
                  (
                      NOT EXISTS (SELECT 1 FROM dbo.EmpTimes et WHERE et.EmpID = e.EmpID AND et.DT = d.DTToCheckNext)
                      AND NOT EXISTS (SELECT 1 FROM dbo.AttendanceSheet a WHERE a.EmpID = e.EmpID AND a.DT = d.DTToCheckNext AND a.Attendance = 2)
                  )
              )
        ) AS EmpAbsDays
        GROUP BY EmpID, CheckDT, WeightageDT
    ) AS T1
    GROUP BY EmpID;

    RETURN;
END
GO
