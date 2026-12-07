-- =============================================================================
-- Unified Maker & Vendor Short-Term Loan Balance Views (100% Idempotent, DB-Independent)
-- 1. Fixes Cartesian SUM(T1.AmountCleared) multiplier bug in VVenderAdvancesShortDeduction
-- 2. Combines BOTH MakerPostedBills_STDeductions (Maker Billing, Loan Clearance, Loan Transfer)
--    AND VenderPostedBills_STDeductions (Vendor Billing) in both views
-- 3. Covers both Makers and Vendors via VVendersAndMakers in VMakerAdvancesShortDeduction
-- =============================================================================

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

CREATE OR ALTER VIEW dbo.VVenderAdvancesShortDeduction
AS
SELECT
    T1.AccNo,
    T1.Amount,
    ISNULL(T2.MakerCleared, 0) + ISNULL(T3.VendorCleared, 0) AS AmountCleared
FROM (
    SELECT AccNo, SUM(ISNULL(Amount, 0)) AS Amount
    FROM dbo.MakerAdvancesShort
    GROUP BY AccNo
) T1
LEFT OUTER JOIN (
    SELECT AccNo, SUM(ISNULL(Amount, 0)) AS MakerCleared
    FROM dbo.MakerPostedBills_STDeductions
    GROUP BY AccNo
) T2 ON T1.AccNo = T2.AccNo
LEFT OUTER JOIN (
    SELECT vpb.AccNo, SUM(ISNULL(vsd.Amount, 0)) AS VendorCleared
    FROM dbo.VenderPostedBills_STDeductions vsd
    INNER JOIN dbo.VenderPostedBills vpb ON vpb.EntryID = vsd.VPB_RefID
    GROUP BY vpb.AccNo
) T3 ON T1.AccNo = T3.AccNo;
GO

CREATE OR ALTER VIEW dbo.VMakerAdvancesShortDeduction
AS
SELECT
    vm.AccNo,
    ISNULL(T1.Amount, 0) AS Amount,
    ISNULL(T2.MakerCleared, 0) + ISNULL(T3.VendorCleared, 0) AS AmountCleared
FROM dbo.VVendersAndMakers vm
LEFT OUTER JOIN (
    SELECT AccNo, SUM(ISNULL(Amount, 0)) AS Amount
    FROM dbo.MakerAdvancesShort
    GROUP BY AccNo
) T1 ON vm.AccNo = T1.AccNo
LEFT OUTER JOIN (
    SELECT AccNo, SUM(ISNULL(Amount, 0)) AS MakerCleared
    FROM dbo.MakerPostedBills_STDeductions
    GROUP BY AccNo
) T2 ON vm.AccNo = T2.AccNo
LEFT OUTER JOIN (
    SELECT vpb.AccNo, SUM(ISNULL(vsd.Amount, 0)) AS VendorCleared
    FROM dbo.VenderPostedBills_STDeductions vsd
    INNER JOIN dbo.VenderPostedBills vpb ON vpb.EntryID = vsd.VPB_RefID
    GROUP BY vpb.AccNo
) T3 ON vm.AccNo = T3.AccNo;
GO
