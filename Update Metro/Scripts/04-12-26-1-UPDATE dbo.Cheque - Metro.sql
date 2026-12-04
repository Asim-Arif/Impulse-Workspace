BEGIN TRAN;

DECLARE @NewChequeSNo FLOAT;
SELECT @NewChequeSNo = ISNULL(MAX(SNo), 2612040000) + 1
FROM dbo.Cheque
WHERE SNo BETWEEN 2612040001 AND 2612049999;

-- 1. Assign valid SNo and correct Maker AccNo on Cheque 195628565
UPDATE dbo.Cheque
SET SNo = @NewChequeSNo,
    AccNo = '24-004-004-10003'
WHERE chequeno = '195628565'
  AND ChqBookNo = 88
  AND SNo = 0;

-- 2. Link the bank line of BPV-261204-001 to that Cheque SNo
UPDATE dbo.Vouchers
SET CSNo = CAST(@NewChequeSNo AS BIGINT)
WHERE VchrNo = 'BPV-261204-001'
  AND AccNo = '15-002-08001'
  AND CSNo = 0;

-- Verify: should return exactly 1 row for 195628565
SELECT ChqBookNo, ChqNo, SNo, AccNo, AccTitle, Amount
FROM dbo.VChqBookLedger
WHERE ChqNo = '195628565';

COMMIT TRAN;