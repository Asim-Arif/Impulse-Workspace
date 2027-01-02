-- ====================================================================================================
-- Standalone Migration: Strict GatePassNo Dependency for Custom Payment Status
-- Date: 2027-01-02
-- Database-independent & 100% Idempotent (no USE statement)
--
-- Objects updated:
--   1. View:        dbo.VPaymentsRcvd
--      Replaces hardcoded (0 AS FreeSamples, 'MyGPNo' AS GatePassNo) with the parent invoice's
--      real dbo.CustomInvoice.FreeSamples and dbo.CustomInvoice.GatePassNo so payment rows can
--      never appear orphaned without their invoice header.
--   2. Stored Proc: dbo.SP_PaymentStatus
--      Filters strictly on ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> '' across all 6 branches.
-- ====================================================================================================

SET ANSI_NULLS ON;
GO
SET QUOTED_IDENTIFIER ON;
GO

CREATE OR ALTER VIEW dbo.VPaymentsRcvd
AS
SELECT     TOP 100 PERCENT dbo.CustomInvoice.CustomInvoice, dbo.FCustPayments.DT, dbo.FCustPayments.Description, dbo.CustomInvoice.CustCode,
                      dbo.CustomInvoice.Country, '' AS Orders, '' AS Proformas, '' AS FormE, dbo.FCustPayments.FDBCNo, dbo.FCustPayments.DT AS FDBCDT,
                      1 AS EntryType, dbo.FCustPayments.EntryID, dbo.FCustPayments.BankID, dbo.BankList.Bank, dbo.BankList.Branch, '' AS AccNo,
                      dbo.FCustPayments.CustomPayment, dbo.FCustPayments.AdvEntryID, dbo.CustomInvoice.DT AS InvoiceDT,
                      dbo.FCustPayments.AmtRcvd AS TotalCommercialAmt, 0 AS TotalCommercialAmtRcvd, 0 AS CommercialAmtToRcv, 0 AS TotalCustomAmt,
                      0 AS TotalCustomAmtRcvd, 0 AS CustomAmtToRcv, dbo.FCustPayments.PRCVchrNo, dbo.FCustPayments.ExchRate, AWBNoDT,
                      CustomInvoice.PaymentTerms, PaymentDays, Curr,
                      ISNULL(dbo.CustomInvoice.FreeSamples, 0) AS FreeSamples,
                      ISNULL(dbo.CustomInvoice.GatePassNo, '') AS GatePassNo
FROM         dbo.FCustPayments INNER JOIN
                      dbo.CustomInvoice ON dbo.FCustPayments.CustomInvoice = dbo.CustomInvoice.CustomInvoice INNER JOIN
                      dbo.BankList ON dbo.FCustPayments.BankID = dbo.BankList.BankID INNER JOIN
                      dbo.ForeignCustomers ON dbo.CustomInvoice.CustCode = dbo.ForeignCustomers.CustCode
                                          AND dbo.CustomInvoice.Country = dbo.ForeignCustomers.Country;
GO

SET ANSI_NULLS ON;
GO
SET QUOTED_IDENTIFIER ON;
GO

CREATE OR ALTER PROCEDURE [dbo].[SP_PaymentStatus]
    @CustCode VARCHAR(50) = NULL,
    @Status INT = 2,
    @CustomPayments BIT = 0
AS
/*
@Status
0=Unpaid
1=Paid
2=All
*/
IF @CustomPayments = 1
BEGIN
    IF @Status = 0
        SELECT * FROM VPaymentStatus
        WHERE FreeSamples = 0 AND ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> ''
          AND (CustCode = @CustCode OR @CustCode IS NULL)
          AND CustomPayment <> 0
          AND CustomInvoice IN (SELECT CustomInvoice FROM VrptCustomInvoice WHERE TotalCustomAmtToRcv > 0)
        ORDER BY CustomInvoice, EntryType, DT, EntryID;
    ELSE IF @Status = 1
        SELECT * FROM VPaymentStatus
        WHERE FreeSamples = 0 AND ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> ''
          AND (CustCode = @CustCode OR @CustCode IS NULL)
          AND CustomPayment <> 0
          AND CustomInvoice IN (SELECT CustomInvoice FROM VrptCustomInvoice WHERE TotalCustomAmtToRcv <= 0)
        ORDER BY CustomInvoice, EntryType, DT, EntryID;
    ELSE IF @Status = 2
        SELECT * FROM VPaymentStatus
        WHERE FreeSamples = 0 AND ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> ''
          AND (CustCode = @CustCode OR @CustCode IS NULL)
          AND CustomPayment <> 0
        ORDER BY CustomInvoice, EntryType, DT, EntryID;
END
ELSE
BEGIN
    IF @Status = 0
        SELECT * FROM VPaymentStatus
        WHERE FreeSamples = 0 AND ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> ''
          AND (CustCode = @CustCode OR @CustCode IS NULL)
          AND CustomPayment <> 1
          AND CustomInvoice IN (SELECT CustomInvoice FROM VrptCustomInvoice WHERE TotalCommercialAmtToRcv > 0)
        ORDER BY CustomInvoice, EntryType, DT, EntryID;
    ELSE IF @Status = 1
        SELECT * FROM VPaymentStatus
        WHERE FreeSamples = 0 AND ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> ''
          AND (CustCode = @CustCode OR @CustCode IS NULL)
          AND CustomPayment <> 1
          AND CustomInvoice IN (SELECT CustomInvoice FROM VrptCustomInvoice WHERE TotalCommercialAmtToRcv <= 0)
        ORDER BY CustomInvoice, EntryType, DT, EntryID;
    ELSE IF @Status = 2
        SELECT * FROM VPaymentStatus
        WHERE FreeSamples = 0 AND ISNULL(LTRIM(RTRIM(GatePassNo)), '') <> ''
          AND (CustCode = @CustCode OR @CustCode IS NULL)
          AND CustomPayment <> 1
        ORDER BY CustomInvoice, EntryType, DT, EntryID;
END
GO
