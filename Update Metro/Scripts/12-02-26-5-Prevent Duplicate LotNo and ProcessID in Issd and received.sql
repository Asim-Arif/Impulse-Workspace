-- ============================================================================
-- Prevent Duplicate (LotNo, ProcessID) on VendIssdDetail & VendRcvdDetail
-- Safe, idempotent, database-independent (no USE statement).
-- Preserves all historical records; blocks any new duplicate (LotNo, ProcessID)
-- including simultaneous inserts from 2+ computers via transaction-scoped sp_getapplock.
-- Ignores open/non-lot rows where LotNo IS NULL, '', or '0'.
-- ============================================================================

IF OBJECT_ID('dbo.TR_VendIssdDetail_PreventDuplicateLotProcess', 'TR') IS NOT NULL
    DROP TRIGGER dbo.TR_VendIssdDetail_PreventDuplicateLotProcess;
GO

CREATE TRIGGER dbo.TR_VendIssdDetail_PreventDuplicateLotProcess
ON dbo.VendIssdDetail
AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (
        SELECT 1
        FROM inserted
        WHERE LotNo IS NOT NULL
          AND LTRIM(RTRIM(LotNo)) NOT IN ('', '0')
    )
        RETURN;

    DECLARE @LotKey VARCHAR(100), @ProcID INT, @LockResource NVARCHAR(255);
    DECLARE cur_iss_lock CURSOR LOCAL FAST_FORWARD FOR
        SELECT DISTINCT UPPER(LTRIM(RTRIM(i.LotNo))), vi.ProcessID
        FROM inserted i
        INNER JOIN dbo.VendIssued vi ON vi.EntryID = i.RefID
        WHERE i.LotNo IS NOT NULL
          AND LTRIM(RTRIM(i.LotNo)) NOT IN ('', '0')
          AND vi.ProcessID IS NOT NULL
        ORDER BY UPPER(LTRIM(RTRIM(i.LotNo))), vi.ProcessID;

    OPEN cur_iss_lock;
    FETCH NEXT FROM cur_iss_lock INTO @LotKey, @ProcID;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @LockResource = N'IMP_LOT_ISS_' + @LotKey + N'_' + CAST(@ProcID AS NVARCHAR(20));
        EXEC sp_getapplock
            @Resource = @LockResource,
            @LockMode = 'Exclusive',
            @LockOwner = 'Transaction',
            @LockTimeout = 10000;
        FETCH NEXT FROM cur_iss_lock INTO @LotKey, @ProcID;
    END
    CLOSE cur_iss_lock;
    DEALLOCATE cur_iss_lock;

    DECLARE @DupLotNo VARCHAR(100) = NULL;
    DECLARE @DupProcName VARCHAR(200) = NULL;

    SELECT TOP 1
        @DupLotNo = LTRIM(RTRIM(i.LotNo)),
        @DupProcName = ISNULL(p.Description, CAST(vi.ProcessID AS VARCHAR(20)))
    FROM inserted i
    INNER JOIN dbo.VendIssued vi ON vi.EntryID = i.RefID
    LEFT JOIN dbo.Processes p ON p.ProcessID = vi.ProcessID
    WHERE i.LotNo IS NOT NULL
      AND LTRIM(RTRIM(i.LotNo)) NOT IN ('', '0')
      AND vi.ProcessID IS NOT NULL
      AND EXISTS (
          SELECT 1
          FROM dbo.VendIssdDetail existing
          INNER JOIN dbo.VendIssued vi2 ON vi2.EntryID = existing.RefID
          WHERE UPPER(LTRIM(RTRIM(ISNULL(existing.LotNo, '')))) = UPPER(LTRIM(RTRIM(i.LotNo)))
            AND vi2.ProcessID = vi.ProcessID
            AND existing.EntryID <> i.EntryID
      );

    IF @DupLotNo IS NOT NULL
    BEGIN
        ROLLBACK TRANSACTION;
        RAISERROR('Duplicate issuance blocked: Lot ''%s'' has already been issued for process ''%s''.', 16, 1, @DupLotNo, @DupProcName);
        RETURN;
    END
END
GO

IF OBJECT_ID('dbo.TR_VendRcvdDetail_PreventDuplicateLotProcess', 'TR') IS NOT NULL
    DROP TRIGGER dbo.TR_VendRcvdDetail_PreventDuplicateLotProcess;
GO

CREATE TRIGGER dbo.TR_VendRcvdDetail_PreventDuplicateLotProcess
ON dbo.VendRcvdDetail
AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (
        SELECT 1
        FROM inserted
        WHERE LotNo IS NOT NULL
          AND LTRIM(RTRIM(LotNo)) NOT IN ('', '0')
          AND ProcessID IS NOT NULL
    )
        RETURN;

    DECLARE @LotKey VARCHAR(100), @ProcID INT, @LockResource NVARCHAR(255);
    DECLARE cur_rcv_lock CURSOR LOCAL FAST_FORWARD FOR
        SELECT DISTINCT UPPER(LTRIM(RTRIM(i.LotNo))), i.ProcessID
        FROM inserted i
        WHERE i.LotNo IS NOT NULL
          AND LTRIM(RTRIM(i.LotNo)) NOT IN ('', '0')
          AND i.ProcessID IS NOT NULL
        ORDER BY UPPER(LTRIM(RTRIM(i.LotNo))), i.ProcessID;

    OPEN cur_rcv_lock;
    FETCH NEXT FROM cur_rcv_lock INTO @LotKey, @ProcID;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @LockResource = N'IMP_LOT_RCV_' + @LotKey + N'_' + CAST(@ProcID AS NVARCHAR(20));
        EXEC sp_getapplock
            @Resource = @LockResource,
            @LockMode = 'Exclusive',
            @LockOwner = 'Transaction',
            @LockTimeout = 10000;
        FETCH NEXT FROM cur_rcv_lock INTO @LotKey, @ProcID;
    END
    CLOSE cur_rcv_lock;
    DEALLOCATE cur_rcv_lock;

    DECLARE @DupLotNo VARCHAR(100) = NULL;
    DECLARE @DupProcName VARCHAR(200) = NULL;

    SELECT TOP 1
        @DupLotNo = LTRIM(RTRIM(i.LotNo)),
        @DupProcName = ISNULL(p.Description, CAST(i.ProcessID AS VARCHAR(20)))
    FROM inserted i
    LEFT JOIN dbo.Processes p ON p.ProcessID = i.ProcessID
    WHERE i.LotNo IS NOT NULL
      AND LTRIM(RTRIM(i.LotNo)) NOT IN ('', '0')
      AND i.ProcessID IS NOT NULL
      AND EXISTS (
          SELECT 1
          FROM dbo.VendRcvdDetail existing
          WHERE UPPER(LTRIM(RTRIM(ISNULL(existing.LotNo, '')))) = UPPER(LTRIM(RTRIM(i.LotNo)))
            AND existing.ProcessID = i.ProcessID
            AND existing.EntryID <> i.EntryID
      );

    IF @DupLotNo IS NOT NULL
    BEGIN
        ROLLBACK TRANSACTION;
        RAISERROR('Duplicate receiving blocked: Lot ''%s'' has already been received for process ''%s''.', 16, 1, @DupLotNo, @DupProcName);
        RETURN;
    END
END
GO
