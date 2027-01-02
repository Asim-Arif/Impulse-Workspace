-- ====================================================================================================
-- Standalone Migration: Milestone Receiving List View & Inventory One-Click A1-A3 Update (Mapped Source Processes Only)
-- Date: 2027-01-02
-- Database-independent & 100% Idempotent (no USE statement)
-- Leaves dbo.VVendReceivingList 100% untouched.
--
-- Changes vs 2026-12-30 version:
--   * Restricts A1 (Billed_NotClosed), A2 (Open_NonBilled), A3 (Close_NonBilled), and Billed_Closed
--     strictly to source processes mapped in dbo.ProcessMaturityMapping.
--   * Adds direct receipt check of mapped MaturityProcessID (LotProcs / #LotProcs / #DLotProcs).
--   * Removes rn = 1 / ROW_NUMBER() hiding so every qualifying maker receiving row appears.
--   * Keeps IsLastInBucket = CAST(1 AS BIT) so zero Blazor app or Crystal Report changes are needed.
--   * Summary A1-A3 counts unique lots via COUNT(DISTINCT LotNo); TotalQty/TotalValue sum all qualifying rows.
--   * Detail modal A1-A3 appends [Now: <Lot_Current_Process>] when the lot has moved past the source process.
--
-- Objects included:
--   1. Covering Index: IX_ItemProcesses_ItemID_ProcessID_SNO on dbo.ItemProcesses
--   2. Covering Index: IX_LotTransferDetails_VRDFrom_SOO     on dbo.LotTransferDetails
--   3. View:           dbo.VVendReceivingList_Milestone
--   4. Stored Proc:    dbo.SP_InventoryOneClickReport_Summary
--   5. Stored Proc:    dbo.SP_InventoryOneClickReport_Detail
-- ====================================================================================================

SET ANSI_NULLS ON;
GO
SET QUOTED_IDENTIFIER ON;
GO
-- ====================================================================================================
-- Dedicated Milestone Receiving List View (Leaves dbo.VVendReceivingList 100% Untouched)
-- Database-independent & Idempotent
-- Supports: ProcessMaturityMapping + band/next maturity checkpoint (ItemProcesses.SNO)
--           + Finish Store / Semi-Finish Store (SOO_RefID) / Dispatch / Lots_Closed
--           + Last entry per (MilestoneBucket, LotNo)
-- ====================================================================================================
IF OBJECT_ID('dbo.ItemProcesses', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1
       FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.ItemProcesses')
         AND name = 'IX_ItemProcesses_ItemID_ProcessID_SNO'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_ItemProcesses_ItemID_ProcessID_SNO
        ON dbo.ItemProcesses (ItemID, ProcessID) INCLUDE (SNO);
END
GO

IF OBJECT_ID('dbo.LotTransferDetails', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1
       FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.LotTransferDetails')
         AND name = 'IX_LotTransferDetails_VRDFrom_SOO'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_LotTransferDetails_VRDFrom_SOO
        ON dbo.LotTransferDetails (VRD_From_RefID) INCLUDE (SOO_RefID);
END
GO

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVendReceivingList_Milestone]
AS
WITH ClosingCfg AS (
    SELECT ISNULL((
        SELECT TOP 1 TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT)
        FROM dbo.GeneralData gd
        WHERE gd.DataName = 'ReceivingList_ClosingProcessID'
          AND TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT) > 0
    ), 19) AS ClosingProcID
),
MatPoints AS (
    SELECT DISTINCT MaturityProcessID AS ProcessID
    FROM dbo.ProcessMaturityMapping
    WHERE MaturityProcessID IS NOT NULL
    UNION
    SELECT ClosingProcID AS ProcessID
    FROM ClosingCfg
),
ItemProcAgg AS (
    SELECT ItemID, ProcessID, MAX(SNO) AS SNO
    FROM dbo.ItemProcesses
    GROUP BY ItemID, ProcessID
),
ItemProcWin AS (
    SELECT
        ip.ItemID,
        ip.ProcessID,
        MIN(CASE WHEN mp.ProcessID IS NOT NULL THEN ip.SNO END)
            OVER (
                PARTITION BY ip.ItemID
                ORDER BY ip.SNO ASC, CASE WHEN mp.ProcessID IS NOT NULL THEN 0 ELSE 1 END ASC
                ROWS BETWEEN 1 FOLLOWING AND UNBOUNDED FOLLOWING
            ) AS NextMatSNO,
        MAX(CASE WHEN ip.ProcessID = cfg.ClosingProcID THEN ip.SNO END)
            OVER (PARTITION BY ip.ItemID) AS CloseSNO
    FROM ItemProcAgg ip
    CROSS JOIN ClosingCfg cfg
    LEFT JOIN MatPoints mp ON mp.ProcessID = ip.ProcessID
),
ItemProcTarget AS (
    SELECT
        ip.ItemID,
        ip.ProcessID,
        COALESCE(mappedMat.SNO, CASE WHEN pmm.ProcessID IS NULL THEN ip.NextMatSNO END, ip.CloseSNO) AS TargetMatSNO
    FROM ItemProcWin ip
    LEFT JOIN dbo.ProcessMaturityMapping pmm ON pmm.ProcessID = ip.ProcessID
    LEFT JOIN ItemProcAgg mappedMat ON mappedMat.ItemID = ip.ItemID AND mappedMat.ProcessID = pmm.MaturityProcessID
),
LotFlags AS (
    SELECT
        vrd.LotNo,
        MAX(ip.SNO) AS MaxLotSNO,
        CAST(MAX(CASE WHEN vr.ProcessID = cfg.ClosingProcID THEN 1 ELSE 0 END) AS BIT) AS HasClosingProc,
        CAST(MAX(CASE WHEN dld.VRD_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasDispatch,
        CAST(MAX(CASE WHEN trf.VRD_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasFinishStore,
        CAST(MAX(CASE WHEN ltd.VRD_From_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasSFStore,
        CAST(MAX(CASE WHEN lc.LotNo IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS IsLotClosed,
        MAX(vrd.EntryID) AS LastVRD_EntryID
    FROM dbo.vendRcvdDetail vrd
    INNER JOIN dbo.VendReceived vr ON vrd.RefID = vr.EntryID
    CROSS JOIN ClosingCfg cfg
    LEFT JOIN dbo.ItemProcesses ip ON ip.ItemID = vrd.ItemCode AND ip.ProcessID = vr.ProcessID
    LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.DispatchListDetail_VRD WHERE VRD_RefID IS NOT NULL) dld ON dld.VRD_RefID = vrd.EntryID
    LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.TransferredToReadyFinishLotsDetail WHERE VRD_RefID IS NOT NULL) trf ON trf.VRD_RefID = vrd.EntryID
    LEFT JOIN (SELECT DISTINCT VRD_From_RefID FROM dbo.LotTransferDetails WHERE SOO_RefID IS NOT NULL AND SOO_RefID > 0) ltd ON ltd.VRD_From_RefID = vrd.EntryID
    LEFT JOIN (SELECT DISTINCT LotNo FROM dbo.Lots_Closed WHERE LotNo IS NOT NULL) lc ON lc.LotNo = vrd.LotNo
    WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    GROUP BY vrd.LotNo
),
LotProcs AS (
    SELECT DISTINCT vrd2.LotNo, vr2.ProcessID
    FROM dbo.vendRcvdDetail vrd2
    INNER JOIN dbo.VendReceived vr2 ON vrd2.RefID = vr2.EntryID
    INNER JOIN MatPoints mp ON mp.ProcessID = vr2.ProcessID
    WHERE vrd2.LotNo IS NOT NULL AND vrd2.LotNo <> '0'
),
Classified AS (
    SELECT
        vrd.EntryID AS VRD_EntryID,
        vrd.LotNo,
        vr.DT,
        lf.HasDispatch,
        lf.HasFinishStore,
        lf.IsLotClosed,
        lf.LastVRD_EntryID,
        CAST(mat.IsMat AS BIT) AS IsMatured,
        CASE
            WHEN mpb.VRD_RefID IS NOT NULL AND mat.IsMat = 0 THEN 'Billed_NotClosed'
            WHEN mpb.VRD_RefID IS NULL     AND mat.IsMat = 0 THEN 'Open_NonBilled'
            WHEN mpb.VRD_RefID IS NULL     AND mat.IsMat = 1 THEN 'Close_NonBilled'
            ELSE 'Billed_Closed'
        END AS MilestoneBucket
    FROM dbo.vendRcvdDetail vrd
    INNER JOIN dbo.VendReceived vr ON vrd.RefID = vr.EntryID
    INNER JOIN dbo.ProcessMaturityMapping pmm ON pmm.ProcessID = vr.ProcessID
    INNER JOIN dbo.Makers m ON vr.VendID = m.VendID
    INNER JOIN dbo.Processes p ON vr.ProcessID = p.ProcessID
    INNER JOIN dbo.Items i ON vrd.ItemCode = i.ItemID
    INNER JOIN LotFlags lf ON lf.LotNo = vrd.LotNo
    CROSS JOIN ClosingCfg cfg
    LEFT JOIN LotProcs lp ON lp.LotNo = vrd.LotNo AND lp.ProcessID = pmm.MaturityProcessID
    LEFT JOIN ItemProcTarget ipt ON ipt.ItemID = vrd.ItemCode AND ipt.ProcessID = vr.ProcessID
    LEFT JOIN ItemProcAgg closeMat ON closeMat.ItemID = vrd.ItemCode AND closeMat.ProcessID = cfg.ClosingProcID
    LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.MakerPostedBillsDetail_Receivings WHERE VRD_RefID IS NOT NULL) mpb ON mpb.VRD_RefID = vrd.EntryID
    CROSS APPLY (
        SELECT CASE
            WHEN lf.HasDispatch = 1 OR lf.HasFinishStore = 1 OR lf.HasSFStore = 1 OR lf.IsLotClosed = 1 OR lf.HasClosingProc = 1 THEN 1
            WHEN lp.ProcessID IS NOT NULL THEN 1
            WHEN COALESCE(ipt.TargetMatSNO, closeMat.SNO) IS NOT NULL AND lf.MaxLotSNO >= COALESCE(ipt.TargetMatSNO, closeMat.SNO) THEN 1
            ELSE 0
        END AS IsMat
    ) mat
    WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
),
Ranked AS (
    SELECT
        VRD_EntryID,
        HasDispatch,
        HasFinishStore,
        IsLotClosed,
        LastVRD_EntryID,
        IsMatured,
        MilestoneBucket,
        CAST(1 AS BIT) AS IsLastInBucket
    FROM Classified
)
SELECT
    vr.EntryID,
    vr.VendID,
    vr.DT,
    vr.UserID,
    vr.ProcessID,
    vrd.RecieptID,
    vrd.ItemCode,
    vrd.RcvdQty,
    vrd.Wastage,
    vrd.LostQty,
    m.VenderName,
    m.VendID1,
    CAST(CONVERT(varchar(10), vr.DT, 1) AS datetime) AS OnlyDT,
    vrd.ReqAuth,
    vr.Issuance_RefID,
    p.Description,
    ip.Scanning,
    vrd.LotNo,
    vrd.NextProcessID,
    vrd.IssQty,
    vrd.EntryID AS VRD_EntryID,
    vrd.Opening_RefID,
    i.CatID,
    vrd.OrderNo,
    vi.MasterPONo,
    vrd.ReWorkLot,
    FOrderItems.CompItemCode,
    vrd.ReWorkQty,
    fco.CustCode,
    i.ItemName,
    i.ItemSize,
    i.SizeUnit,
    i.Type,
    i.GroupID,
    ig.Description AS ItemGroup,
    vr.EmpID,
    T1.VRD_From_RefID,
    vi.DT AS IssDT,
    vid.IssQty AS Issuance_IssQty,
    vid.RcvdQty AS Issuance_RcvdQty,
    TEmp.Empoloyees,
    TDL.VRD_RefID,
    vid.ReturnDT,
    TMPB.MPB_D_EntryID,
    TMPB.BillNo,
    fco.InternalRefNo,
    FOrderItems.OrderQty,
    vi.Closed,
    vic.ItemID AS ComplaintItemID,
    ll.Batch_No,
    ll.Mill_Certificate_No,
    i.TipSize,
    vr.EntryDT,
    emp.Phone1,
    vhs.Hub_Name,
    vhs.Supervisors,
    ISNULL(TDL.DispatchQty, 0) AS DispatchQty,
    ISNULL(TTRF.StoreTransferQty, 0) AS StoreTransferQty,
    r.IsLotClosed,
    vi.BillingDays,
    vid.Rate,
    TLotDispatch.DispatchListNo,
    TTRFLD.TTRFD_EntryID,
    CASE WHEN r.IsLotClosed = 0 THEN pLast.Description ELSE NULL END AS Lot_Current_Process,
    TTotalRcvd.Total_Rcvd_Qty,
    TTRFLD.Shelf_RefID,
    TTRFLD.StoreName,
    TTRFLD.RackNo,
    TTRFLD.ShelfNo,
    r.IsMatured AS IsClosingProcessReceived,
    r.IsMatured AS IsMaturityProcessReceived,
    r.IsMatured,
    r.MilestoneBucket,
    r.IsLastInBucket
FROM Ranked r
INNER JOIN dbo.vendRcvdDetail vrd ON vrd.EntryID = r.VRD_EntryID
INNER JOIN dbo.VendReceived vr ON vr.EntryID = vrd.RefID
INNER JOIN dbo.Makers m ON m.VendID = vr.VendID
INNER JOIN dbo.Processes p ON p.ProcessID = vr.ProcessID
INNER JOIN dbo.Items i ON i.ItemID = vrd.ItemCode
LEFT OUTER JOIN dbo.Employees emp ON emp.empid = vr.EmpID
LEFT OUTER JOIN dbo.Lots_List ll ON ll.LotNo = vrd.LotNo
LEFT OUTER JOIN dbo.FCustomerOrders fco ON fco.OrderNo = vrd.OrderNo
LEFT OUTER JOIN dbo.VItems_Complaints vic ON vic.ItemID = i.ItemID
LEFT OUTER JOIN dbo.VendIssdDetail vid ON vid.EntryID = vrd.Issue_RefID
LEFT OUTER JOIN dbo.VendIssued vi ON vi.EntryID = vid.RefID
LEFT OUTER JOIN dbo.ItemGroups ig ON ig.ID = i.GroupID
LEFT OUTER JOIN dbo.ItemProcesses ip
    ON ip.ItemID = vrd.ItemCode
   AND ip.ProcessID = vr.ProcessID
LEFT OUTER JOIN dbo.ItemProcessGroups ipg ON ipg.ItemID = vrd.ItemCode
LEFT OUTER JOIN dbo.ProcessGroupsProcesses pgp
    ON pgp.Group_RefID = ipg.PG_RefID
   AND pgp.Process_RefID = vr.ProcessID
LEFT OUTER JOIN dbo.VHubSupervisors vhs
    ON vhs.GroupID = pgp.Group_RefID
   AND vhs.Hub_Name = pgp.Hub_Name
LEFT OUTER JOIN dbo.vendRcvdDetail vrdLast ON vrdLast.EntryID = r.LastVRD_EntryID
LEFT OUTER JOIN dbo.VendReceived vrLast ON vrLast.EntryID = vrdLast.RefID
LEFT OUTER JOIN dbo.Processes pLast ON pLast.ProcessID = vrLast.ProcessID
OUTER APPLY (
    SELECT TOP (1) mpbr.EntryID AS MPB_D_EntryID, mpbh.BillNo
    FROM dbo.MakerPostedBillsDetail_Receivings mpbr
    LEFT OUTER JOIN dbo.MakerPostedBills mpbh ON mpbh.EntryID = mpbr.MPB_RefID
    WHERE mpbr.VRD_RefID = vrd.EntryID
    ORDER BY mpbr.EntryID DESC
) TMPB
OUTER APPLY (
    SELECT CAST(ISNULL(STRING_AGG(CAST(e2.Name AS VARCHAR(1000)), ', '), '') AS VARCHAR(1000)) AS Empoloyees
    FROM dbo.VendReceived_Employees vre
    INNER JOIN dbo.Employees e2 ON vre.EmpID = e2.empid
    WHERE vre.VR_RefID = vr.EntryID
) TEmp
OUTER APPLY (
    SELECT foi.CompItemCode, SUM(foi.Qty) AS OrderQty
    FROM dbo.VFOrderItems foi
    WHERE foi.OrderNo = vrd.OrderNo
      AND foi.CompItemCode = vrd.ItemCode
    GROUP BY foi.CompItemCode
) FOrderItems
OUTER APPLY (
    SELECT TOP (1) ltd.VRD_From_RefID
    FROM dbo.LotTransferDetails ltd
    WHERE ltd.Type = 1
      AND ltd.VRD_From_RefID = vrd.EntryID
) T1
OUTER APPLY (
    SELECT dld.VRD_RefID, SUM(dld.Qty) AS DispatchQty
    FROM dbo.DispatchListDetail_VRD dld
    WHERE dld.VRD_RefID = vrd.EntryID
    GROUP BY dld.VRD_RefID
) TDL
OUTER APPLY (
    SELECT MAX(dl.DispatchListNo) AS DispatchListNo
    FROM dbo.vendRcvdDetail vrd2
    INNER JOIN dbo.DispatchListDetail_VRD dld2 ON vrd2.EntryID = dld2.VRD_RefID
    INNER JOIN dbo.DispatchListDetail_Inners dldi ON dld2.DLDC_RefID = dldi.EntryID
    INNER JOIN dbo.DispatchListDetails_Adv dlda ON dldi.RefID = dlda.EntryID
    INNER JOIN dbo.DispatchList dl ON dlda.RefID = dl.EntryID
    WHERE r.HasDispatch = 1
      AND vrd2.LotNo = vrd.LotNo
) TLotDispatch
OUTER APPLY (
    SELECT
        MAX(trf.EntryID) AS TTRFD_EntryID,
        MAX(pl.Shelf_RefID) AS Shelf_RefID,
        MAX(pl.StoreName) AS StoreName,
        MAX(pl.ShelfNo) AS ShelfNo,
        MAX(pl.RackNo) AS RackNo
    FROM dbo.vendRcvdDetail vrd3
    INNER JOIN dbo.TransferredToReadyFinishLotsDetail trf ON vrd3.EntryID = trf.VRD_RefID
    INNER JOIN dbo.TransferredToReadyFinishLots trfh ON trf.RefID = trfh.EntryID
    LEFT OUTER JOIN dbo.VRcvItemsSimpleDetail_Placement pl ON trfh.EntryID = pl.TTRFLD_RefID
    WHERE r.HasFinishStore = 1
      AND vrd3.LotNo = vrd.LotNo
) TTRFLD
OUTER APPLY (
    SELECT SUM(trf2.Qty) AS StoreTransferQty
    FROM dbo.TransferredToReadyFinishLotsDetail trf2
    WHERE r.HasFinishStore = 1
      AND trf2.VRD_RefID = vrd.EntryID
) TTRF
OUTER APPLY (
    SELECT SUM(vrd4.RcvdQty) AS Total_Rcvd_Qty
    FROM dbo.vendRcvdDetail vrd4
    WHERE vrd.Issue_RefID <> 0
      AND vrd4.Issue_RefID = vrd.Issue_RefID
) TTotalRcvd;
GO

SET ANSI_NULLS ON;
GO
SET QUOTED_IDENTIFIER ON;
GO

CREATE OR ALTER PROCEDURE [dbo].[SP_InventoryOneClickReport_Summary]
    @DTFrom DATETIME = NULL,
    @DTTo   DATETIME = NULL
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @FromBound DATETIME = CASE WHEN @DTFrom IS NULL THEN NULL ELSE CAST(CAST(@DTFrom AS DATE) AS DATETIME) END;
    DECLARE @ToBoundExcl DATETIME = CASE WHEN @DTTo IS NULL THEN NULL ELSE DATEADD(DAY, 1, CAST(CAST(@DTTo AS DATE) AS DATETIME)) END;
    DECLARE @Today DATE = CAST(GETDATE() AS DATE);

    -- Build closed lot set: Dispatched OR Transferred to Ready Finish Stock OR Manually Closed
    IF OBJECT_ID('tempdb..#ClosedLots') IS NOT NULL DROP TABLE #ClosedLots;
    CREATE TABLE #ClosedLots (LotNo VARCHAR(100) NOT NULL PRIMARY KEY);

    INSERT INTO #ClosedLots (LotNo)
    SELECT DISTINCT vrd.LotNo
    FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
    INNER JOIN dbo.DispatchListDetail_VRD dld WITH (NOLOCK) ON vrd.EntryID = dld.VRD_RefID
    WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    UNION
    SELECT DISTINCT vrd.LotNo
    FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
    INNER JOIN dbo.TransferredToReadyFinishLotsDetail trf WITH (NOLOCK) ON vrd.EntryID = trf.VRD_RefID
    WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    UNION
    SELECT DISTINCT lc.LotNo
    FROM dbo.Lots_Closed lc WITH (NOLOCK)
    WHERE lc.LotNo IS NOT NULL AND lc.LotNo <> '0';

    -- Cumulative process rate per lot (completed/received processes)
    IF OBJECT_ID('tempdb..#LotCumRate') IS NOT NULL DROP TABLE #LotCumRate;
    CREATE TABLE #LotCumRate (
        LotNo   VARCHAR(100) NOT NULL PRIMARY KEY,
        CumRate DECIMAL(18, 4) NOT NULL
    );

    INSERT INTO #LotCumRate (LotNo, CumRate)
    SELECT
        vrd.LotNo,
        SUM(CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4))) AS CumRate
    FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
    LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
    WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    GROUP BY vrd.LotNo;

    -- Billed VRD set
    IF OBJECT_ID('tempdb..#BilledVRD') IS NOT NULL DROP TABLE #BilledVRD;
    CREATE TABLE #BilledVRD (VRD_RefID INT NOT NULL PRIMARY KEY);

    INSERT INTO #BilledVRD (VRD_RefID)
    SELECT DISTINCT mp.VRD_RefID
    FROM dbo.MakerPostedBillsDetail_Receivings mp WITH (NOLOCK)
    WHERE mp.VRD_RefID IS NOT NULL;

    -- Unshipped customer orders
    IF OBJECT_ID('tempdb..#UnshippedOrders') IS NOT NULL DROP TABLE #UnshippedOrders;
    CREATE TABLE #UnshippedOrders (OrderNo VARCHAR(100) NOT NULL PRIMARY KEY);

    INSERT INTO #UnshippedOrders (OrderNo)
    SELECT DISTINCT uo.OrderNo
    FROM dbo.VUnshippedOrderList uo WITH (NOLOCK)
    WHERE uo.OrderNo IS NOT NULL;

    -- Running lots (fast base-table union; avoids slow VRunningLots view)
    IF OBJECT_ID('tempdb..#RunLots') IS NOT NULL DROP TABLE #RunLots;
    CREATE TABLE #RunLots (
        LotNo    VARCHAR(100) NOT NULL PRIMARY KEY,
        OrderNo  VARCHAR(100) NULL,
        ItemCode VARCHAR(100) NULL,
        Qty      DECIMAL(18, 2) NOT NULL,
        LastDT   DATETIME NULL
    );

    INSERT INTO #RunLots (LotNo, OrderNo, ItemCode, Qty, LastDT)
    SELECT
        t.LotNo,
        MAX(t.OrderNo) AS OrderNo,
        MAX(t.ItemCode) AS ItemCode,
        SUM(t.Qty) AS Qty,
        MAX(t.DT) AS LastDT
    FROM (
        SELECT
            vid.LotNo,
            vid.OrderNo,
            vid.ItemCode,
            vi.DT,
            CAST(ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0) AS DECIMAL(18, 2)) AS Qty
        FROM dbo.VendIssdDetail vid WITH (NOLOCK)
        INNER JOIN dbo.VendIssued vi WITH (NOLOCK) ON vid.RefID = vi.EntryID
        WHERE vid.LotNo IS NOT NULL
          AND vid.LotNo <> '0'
          AND (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) > 0
          AND NOT EXISTS (SELECT 1 FROM dbo.vendRcvdDetail r WITH (NOLOCK) WHERE r.Issue_RefID = vid.EntryID)

        UNION ALL

        SELECT
            vrd.LotNo,
            vrd.OrderNo,
            vrd.ItemCode,
            vr.DT,
            CAST(ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.IssQty, 0) - ISNULL(vrd.Wastage, 0) - ISNULL(vrd.ReWorkQty, 0) AS DECIMAL(18, 2)) AS Qty
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
        WHERE vrd.LotNo IS NOT NULL
          AND vrd.LotNo <> '0'
          AND (ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.IssQty, 0) - ISNULL(vrd.Wastage, 0) - ISNULL(vrd.ReWorkQty, 0)) > 0
          AND ISNULL(vrd.Opening_RefID, 0) = 0
          AND NOT EXISTS (SELECT 1 FROM dbo.VendIssdDetail vi2 WITH (NOLOCK) WHERE vi2.Rcvd_RefID = vrd.EntryID)
    ) t
    WHERE NOT EXISTS (SELECT 1 FROM #ClosedLots cl WHERE cl.LotNo = t.LotNo)
      AND (@FromBound IS NULL OR t.DT >= @FromBound)
      AND (@ToBoundExcl IS NULL OR t.DT < @ToBoundExcl)
    GROUP BY t.LotNo;

    -- Resolve Store IDs dynamically by StoreName with Wrangler ID fallbacks
    DECLARE @StoreId_LhrSF INT = (
        SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK)
        WHERE StoreName = 'Lahore Store (Semi-Finish)' OR EntryID = 1013
        ORDER BY CASE WHEN StoreName = 'Lahore Store (Semi-Finish)' THEN 0 ELSE 1 END
    );
    DECLARE @StoreId_LhrFinish INT = (
        SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK)
        WHERE StoreName = 'Lahore Store (Finish)' OR EntryID = 1012
        ORDER BY CASE WHEN StoreName = 'Lahore Store (Finish)' THEN 0 ELSE 1 END
    );
    DECLARE @StoreId_LhrRej INT = (
        SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK)
        WHERE StoreName = 'Lahore Store (Rej/Rework)' OR EntryID = 1014
        ORDER BY CASE WHEN StoreName = 'Lahore Store (Rej/Rework)' THEN 0 ELSE 1 END
    );
    DECLARE @StoreId_SFMGoods INT = (
        SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK)
        WHERE StoreName = 'SFM Goods' OR EntryID = 3
        ORDER BY CASE WHEN StoreName = 'SFM Goods' THEN 0 ELSE 1 END
    );

    -- Result Table (16 Fixed Rows)
    CREATE TABLE #Summary (
        SortOrder    INT NOT NULL PRIMARY KEY,
        RowKey       VARCHAR(50) NOT NULL,
        SectionCode  CHAR(1) NOT NULL,
        SectionTitle VARCHAR(100) NOT NULL,
        ReportName   VARCHAR(150) NOT NULL,
        CountLabel   VARCHAR(30) NOT NULL,
        RecordCount  INT NOT NULL DEFAULT 0,
        TotalQty     DECIMAL(18, 2) NOT NULL DEFAULT 0,
        TotalValue   DECIMAL(18, 2) NOT NULL DEFAULT 0,
        StoreId      INT NULL,
        StoreName    VARCHAR(150) NULL
    );

    INSERT INTO #Summary (SortOrder, RowKey, SectionCode, SectionTitle, ReportName, CountLabel, StoreId, StoreName)
    VALUES
        (1,  'A1_BilledNotClosed',       'A', 'Order & Lot Status',             'Billed - Not Closed',          'Lots',  NULL, NULL),
        (2,  'A2_OpenLotsNonBilled',     'A', 'Order & Lot Status',             'Open Lots (Non-Billed)',       'Lots',  NULL, NULL),
        (3,  'A3_CloseLotsNonBilled',    'A', 'Order & Lot Status',             'Close Lots (Non-Billed)',      'Lots',  NULL, NULL),
        (4,  'A4_DispatchNotShipped',    'A', 'Order & Lot Status',             'Dispatch - Not Shipped',       'Lots',  NULL, NULL),
        (5,  'A5_OpenStockLots',         'A', 'Order & Lot Status',             'Open Stock Lots',              'Lots',  NULL, NULL),
        (6,  'A6_RunningAgainstOrders',  'A', 'Order & Lot Status',             'Running against Orders',       'Lots',  NULL, NULL),
        (7,  'A7_ShippedNotClosed',      'A', 'Order & Lot Status',             'Shipped - Not Closed',         'Lots',  NULL, NULL),
        (8,  'B1_OpenMakerPO_Orders',    'B', 'Maker & Purchase Order Status',  'Open Maker PO (Orders)',       'POs',   NULL, NULL),
        (9,  'B2_OpenMakerPO_Stock',     'B', 'Maker & Purchase Order Status',  'Open Maker PO (Stock)',        'POs',   NULL, NULL),
        (10, 'B3_OverdueMakerPO_Orders', 'B', 'Maker & Purchase Order Status',  'Overdue Maker PO (Orders)',    'POs',   NULL, NULL),
        (11, 'B4_OverdueMakerPO_Stock',  'B', 'Maker & Purchase Order Status',  'Overdue Maker PO (Stock)',     'POs',   NULL, NULL),
        (12, 'C1_LahoreStore_SemiFinish','C', 'Store & Inventory Position',     'Lahore Store (Semi-Finished)', 'Items', @StoreId_LhrSF,     'Lahore Store (Semi-Finish)'),
        (13, 'C2_LahoreStore_Finished',  'C', 'Store & Inventory Position',     'Lahore Store (Finished)',      'Items', @StoreId_LhrFinish, 'Lahore Store (Finish)'),
        (14, 'C3_LahoreStore_RejRework', 'C', 'Store & Inventory Position',     'Lahore Store (Rej/Rework)',    'Items', @StoreId_LhrRej,    'Lahore Store (Rej/Rework)'),
        (15, 'C4_SFMGoods',              'C', 'Store & Inventory Position',     'SFM Goods',                    'Items', @StoreId_SFMGoods,  'SFM Goods'),
        (16, 'C5_RawMaterial',           'C', 'Store & Inventory Position',     'Raw Material',                 'Items', NULL,               'Raw Material');

    -- Populate A1, A2, A3 (Mapped source processes in ProcessMaturityMapping only; direct MaturityProcessID + band checkpoint + Store/Dispatch/Closed; all qualifying rows, COUNT(DISTINCT LotNo))
    DECLARE @ClosingProcID INT = ISNULL((
        SELECT TOP 1 TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT)
        FROM dbo.GeneralData gd WITH (NOLOCK)
        WHERE gd.DataName = 'ReceivingList_ClosingProcessID'
          AND TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT) > 0
    ), 19);

    IF OBJECT_ID('tempdb..#MatPoints') IS NOT NULL DROP TABLE #MatPoints;
    CREATE TABLE #MatPoints (ProcessID INT NOT NULL PRIMARY KEY);
    INSERT INTO #MatPoints (ProcessID)
    SELECT DISTINCT MaturityProcessID FROM dbo.ProcessMaturityMapping WITH (NOLOCK) WHERE MaturityProcessID IS NOT NULL
    UNION
    SELECT @ClosingProcID;

    IF OBJECT_ID('tempdb..#ItemProcTarget') IS NOT NULL DROP TABLE #ItemProcTarget;
    CREATE TABLE #ItemProcTarget (
        ItemID       VARCHAR(100) NOT NULL,
        ProcessID    INT NOT NULL,
        TargetMatSNO INT NULL,
        PRIMARY KEY (ItemID, ProcessID)
    );
    ;WITH ItemProcAgg AS (
        SELECT ItemID, ProcessID, MAX(SNO) AS SNO
        FROM dbo.ItemProcesses WITH (NOLOCK)
        GROUP BY ItemID, ProcessID
    ),
    ItemProcWin AS (
        SELECT
            ip.ItemID,
            ip.ProcessID,
            MIN(CASE WHEN mp.ProcessID IS NOT NULL THEN ip.SNO END)
                OVER (
                    PARTITION BY ip.ItemID
                    ORDER BY ip.SNO ASC, CASE WHEN mp.ProcessID IS NOT NULL THEN 0 ELSE 1 END ASC
                    ROWS BETWEEN 1 FOLLOWING AND UNBOUNDED FOLLOWING
                ) AS NextMatSNO,
            MAX(CASE WHEN ip.ProcessID = @ClosingProcID THEN ip.SNO END)
                OVER (PARTITION BY ip.ItemID) AS CloseSNO
        FROM ItemProcAgg ip
        LEFT JOIN #MatPoints mp ON mp.ProcessID = ip.ProcessID
    )
    INSERT INTO #ItemProcTarget (ItemID, ProcessID, TargetMatSNO)
    SELECT
        ip.ItemID,
        ip.ProcessID,
        COALESCE(mappedMat.SNO, CASE WHEN pmm.ProcessID IS NULL THEN ip.NextMatSNO END, ip.CloseSNO) AS TargetMatSNO
    FROM ItemProcWin ip
    LEFT JOIN dbo.ProcessMaturityMapping pmm WITH (NOLOCK) ON pmm.ProcessID = ip.ProcessID
    LEFT JOIN ItemProcAgg mappedMat ON mappedMat.ItemID = ip.ItemID AND mappedMat.ProcessID = pmm.MaturityProcessID;

    IF OBJECT_ID('tempdb..#CloseMat') IS NOT NULL DROP TABLE #CloseMat;
    CREATE TABLE #CloseMat (
        ItemID   VARCHAR(100) NOT NULL PRIMARY KEY,
        CloseSNO INT NOT NULL
    );
    INSERT INTO #CloseMat (ItemID, CloseSNO)
    SELECT ItemID, MAX(SNO) AS CloseSNO
    FROM dbo.ItemProcesses WITH (NOLOCK)
    WHERE ProcessID = @ClosingProcID
    GROUP BY ItemID;

    IF OBJECT_ID('tempdb..#LotFlags') IS NOT NULL DROP TABLE #LotFlags;
    CREATE TABLE #LotFlags (
        LotNo          VARCHAR(100) NOT NULL PRIMARY KEY,
        MaxLotSNO      INT NULL,
        HasClosingProc BIT NOT NULL,
        HasDispatch    BIT NOT NULL,
        HasFinishStore BIT NOT NULL,
        HasSFStore     BIT NOT NULL,
        IsLotClosed    BIT NOT NULL
    );
    INSERT INTO #LotFlags (LotNo, MaxLotSNO, HasClosingProc, HasDispatch, HasFinishStore, HasSFStore, IsLotClosed)
    SELECT
        vrd.LotNo,
        MAX(ip.SNO) AS MaxLotSNO,
        CAST(MAX(CASE WHEN vr.ProcessID = @ClosingProcID THEN 1 ELSE 0 END) AS BIT) AS HasClosingProc,
        CAST(MAX(CASE WHEN dld.VRD_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasDispatch,
        CAST(MAX(CASE WHEN trf.VRD_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasFinishStore,
        CAST(MAX(CASE WHEN ltd.VRD_From_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasSFStore,
        CAST(MAX(CASE WHEN lc.LotNo IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS IsLotClosed
    FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
    INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
    LEFT JOIN dbo.ItemProcesses ip WITH (NOLOCK) ON ip.ItemID = vrd.ItemCode AND ip.ProcessID = vr.ProcessID
    LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.DispatchListDetail_VRD WITH (NOLOCK) WHERE VRD_RefID IS NOT NULL) dld ON dld.VRD_RefID = vrd.EntryID
    LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.TransferredToReadyFinishLotsDetail WITH (NOLOCK) WHERE VRD_RefID IS NOT NULL) trf ON trf.VRD_RefID = vrd.EntryID
    LEFT JOIN (SELECT DISTINCT VRD_From_RefID FROM dbo.LotTransferDetails WITH (NOLOCK) WHERE SOO_RefID IS NOT NULL AND SOO_RefID > 0) ltd ON ltd.VRD_From_RefID = vrd.EntryID
    LEFT JOIN (SELECT DISTINCT LotNo FROM dbo.Lots_Closed WITH (NOLOCK) WHERE LotNo IS NOT NULL) lc ON lc.LotNo = vrd.LotNo
    WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    GROUP BY vrd.LotNo;

    IF OBJECT_ID('tempdb..#LotProcs') IS NOT NULL DROP TABLE #LotProcs;
    CREATE TABLE #LotProcs (
        LotNo     VARCHAR(100) NOT NULL,
        ProcessID INT NOT NULL,
        PRIMARY KEY (LotNo, ProcessID)
    );
    INSERT INTO #LotProcs (LotNo, ProcessID)
    SELECT DISTINCT vrd2.LotNo, vr2.ProcessID
    FROM dbo.vendRcvdDetail vrd2 WITH (NOLOCK)
    INNER JOIN dbo.VendReceived vr2 WITH (NOLOCK) ON vrd2.RefID = vr2.EntryID
    INNER JOIN #MatPoints mp ON mp.ProcessID = vr2.ProcessID
    WHERE vrd2.LotNo IS NOT NULL AND vrd2.LotNo <> '0';

    ;WITH Classified AS (
        SELECT
            vrd.LotNo,
            vrd.EntryID AS VRD_EntryID,
            vr.DT,
            CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2)) AS RcvdQty,
            CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4)) AS Rate,
            CASE
                WHEN b.VRD_RefID IS NOT NULL AND IsMatured.Val = 0 THEN 'A1_BilledNotClosed'
                WHEN b.VRD_RefID IS NULL     AND IsMatured.Val = 0 THEN 'A2_OpenLotsNonBilled'
                WHEN b.VRD_RefID IS NULL     AND IsMatured.Val = 1 THEN 'A3_CloseLotsNonBilled'
                ELSE NULL
            END AS RowKey
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
        INNER JOIN dbo.ProcessMaturityMapping pmm WITH (NOLOCK) ON pmm.ProcessID = vr.ProcessID
        INNER JOIN dbo.Makers m WITH (NOLOCK) ON vr.VendID = m.VendID
        INNER JOIN dbo.Processes p WITH (NOLOCK) ON vr.ProcessID = p.ProcessID
        INNER JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
        INNER JOIN #LotFlags lf ON lf.LotNo = vrd.LotNo
        LEFT JOIN #LotProcs lp ON lp.LotNo = vrd.LotNo AND lp.ProcessID = pmm.MaturityProcessID
        LEFT JOIN #ItemProcTarget ipt ON ipt.ItemID = vrd.ItemCode AND ipt.ProcessID = vr.ProcessID
        LEFT JOIN #CloseMat cm ON cm.ItemID = vrd.ItemCode
        LEFT JOIN #BilledVRD b ON vrd.EntryID = b.VRD_RefID
        LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
        CROSS APPLY (
            SELECT CASE
                WHEN lf.HasDispatch = 1 OR lf.HasFinishStore = 1 OR lf.HasSFStore = 1 OR lf.IsLotClosed = 1 OR lf.HasClosingProc = 1 THEN 1
                WHEN lp.ProcessID IS NOT NULL THEN 1
                WHEN COALESCE(ipt.TargetMatSNO, cm.CloseSNO) IS NOT NULL AND lf.MaxLotSNO >= COALESCE(ipt.TargetMatSNO, cm.CloseSNO) THEN 1
                ELSE 0
            END AS Val
        ) IsMatured
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    ),
    VrdBuckets AS (
        SELECT
            RowKey,
            COUNT(DISTINCT LotNo) AS LotCount,
            SUM(RcvdQty) AS TotalQty,
            SUM(RcvdQty * Rate) AS TotalValue
        FROM Classified
        WHERE RowKey IS NOT NULL
          AND (@FromBound IS NULL OR DT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR DT < @ToBoundExcl)
        GROUP BY RowKey
    )
    UPDATE s
    SET s.RecordCount = ISNULL(vb.LotCount, 0),
        s.TotalQty    = ISNULL(vb.TotalQty, 0),
        s.TotalValue  = ISNULL(vb.TotalValue, 0)
    FROM #Summary s
    INNER JOIN VrdBuckets vb ON s.RowKey = vb.RowKey
    WHERE vb.RowKey IS NOT NULL;

    -- Populate A4: Dispatch - Not Shipped
    UPDATE s
    SET s.RecordCount = ISNULL(d.LotCount, 0),
        s.TotalQty    = ISNULL(d.TotalQty, 0),
        s.TotalValue  = ISNULL(d.TotalValue, 0)
    FROM #Summary s
    CROSS APPLY (
        SELECT
            COUNT(DISTINCT vrd.LotNo) AS LotCount,
            SUM(CAST(ISNULL(dldv.Qty, 0) AS DECIMAL(18, 2))) AS TotalQty,
            SUM(CAST(ISNULL(dldv.Qty, 0) AS DECIMAL(18, 2))
                * CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4))) AS TotalValue
        FROM dbo.DispatchListDetail_VRD dldv WITH (NOLOCK)
        INNER JOIN dbo.vendRcvdDetail vrd WITH (NOLOCK) ON dldv.VRD_RefID = vrd.EntryID
        INNER JOIN dbo.DispatchListDetails_Adv dlda WITH (NOLOCK) ON dldv.DLD_RefID = dlda.EntryID
        INNER JOIN dbo.DispatchList dl WITH (NOLOCK) ON dlda.RefID = dl.EntryID
        INNER JOIN dbo.VUnshippedOrderItemList uoi WITH (NOLOCK)
            ON vrd.OrderNo = uoi.OrderNo
           AND vrd.ItemCode = uoi.CompItemCode
        LEFT JOIN #LotCumRate lcr ON vrd.LotNo = lcr.LotNo
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
        WHERE (@FromBound IS NULL OR dl.DT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR dl.DT < @ToBoundExcl)
    ) d
    WHERE s.RowKey = 'A4_DispatchNotShipped';

    -- Populate A5, A6, A7 (Running Lots using cumulative completed process rates, fallback Items.FillingPrice)
    ;WITH RunBuckets AS (
        SELECT
            CASE
                WHEN ISNULL(rl.OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') THEN 'A5_OpenStockLots'
                WHEN uo.OrderNo IS NOT NULL THEN 'A6_RunningAgainstOrders'
                ELSE 'A7_ShippedNotClosed'
            END AS RowKey,
            COUNT(*) AS LotCount,
            SUM(rl.Qty) AS TotalQty,
            SUM(rl.Qty * CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4))) AS TotalValue
        FROM #RunLots rl
        LEFT JOIN #UnshippedOrders uo ON rl.OrderNo = uo.OrderNo
        LEFT JOIN #LotCumRate lcr ON rl.LotNo = lcr.LotNo
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON rl.ItemCode = i.ItemID
        GROUP BY CASE
                WHEN ISNULL(rl.OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') THEN 'A5_OpenStockLots'
                WHEN uo.OrderNo IS NOT NULL THEN 'A6_RunningAgainstOrders'
                ELSE 'A7_ShippedNotClosed'
            END
    )
    UPDATE s
    SET s.RecordCount = ISNULL(rb.LotCount, 0),
        s.TotalQty    = ISNULL(rb.TotalQty, 0),
        s.TotalValue  = ISNULL(rb.TotalValue, 0)
    FROM #Summary s
    INNER JOIN RunBuckets rb ON s.RowKey = rb.RowKey;

    -- Populate Section B (Live Open & Overdue Maker POs)
    ;WITH PoAgg AS (
        SELECT
            CASE WHEN ISNULL(OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') THEN 'Stock' ELSE 'Orders' END AS POType,
            COUNT(DISTINCT MasterPONo) AS OpenPOs,
            SUM(CAST(ISNULL(Qty, 0) AS DECIMAL(18, 2))) AS OpenQty,
            SUM(CAST(ISNULL(Qty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(Rate, 0) AS DECIMAL(18, 4))) AS OpenValue,
            COUNT(DISTINCT CASE WHEN ReturnDT < @Today THEN MasterPONo END) AS OverduePOs,
            SUM(CASE WHEN ReturnDT < @Today THEN CAST(ISNULL(Qty, 0) AS DECIMAL(18, 2)) ELSE 0 END) AS OverdueQty,
            SUM(CASE WHEN ReturnDT < @Today THEN CAST(ISNULL(Qty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(Rate, 0) AS DECIMAL(18, 4)) ELSE 0 END) AS OverdueValue
        FROM dbo.VItemOpenPOs WITH (NOLOCK)
        WHERE Qty > 0
        GROUP BY CASE WHEN ISNULL(OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') THEN 'Stock' ELSE 'Orders' END
    )
    UPDATE s
    SET s.RecordCount = CASE s.RowKey
            WHEN 'B1_OpenMakerPO_Orders'    THEN ISNULL(pOrders.OpenPOs, 0)
            WHEN 'B2_OpenMakerPO_Stock'     THEN ISNULL(pStock.OpenPOs, 0)
            WHEN 'B3_OverdueMakerPO_Orders' THEN ISNULL(pOrders.OverduePOs, 0)
            WHEN 'B4_OverdueMakerPO_Stock'  THEN ISNULL(pStock.OverduePOs, 0)
        END,
        s.TotalQty = CASE s.RowKey
            WHEN 'B1_OpenMakerPO_Orders'    THEN ISNULL(pOrders.OpenQty, 0)
            WHEN 'B2_OpenMakerPO_Stock'     THEN ISNULL(pStock.OpenQty, 0)
            WHEN 'B3_OverdueMakerPO_Orders' THEN ISNULL(pOrders.OverdueQty, 0)
            WHEN 'B4_OverdueMakerPO_Stock'  THEN ISNULL(pStock.OverdueQty, 0)
        END,
        s.TotalValue = CASE s.RowKey
            WHEN 'B1_OpenMakerPO_Orders'    THEN ISNULL(pOrders.OpenValue, 0)
            WHEN 'B2_OpenMakerPO_Stock'     THEN ISNULL(pStock.OpenValue, 0)
            WHEN 'B3_OverdueMakerPO_Orders' THEN ISNULL(pOrders.OverdueValue, 0)
            WHEN 'B4_OverdueMakerPO_Stock'  THEN ISNULL(pStock.OverdueValue, 0)
        END
    FROM #Summary s
    LEFT JOIN PoAgg pOrders ON pOrders.POType = 'Orders'
    LEFT JOIN PoAgg pStock  ON pStock.POType = 'Stock'
    WHERE s.SectionCode = 'B';

    -- Populate Section C: Semi-Finish Stores (C1, C3, C4)
    ;WITH SfStoreAgg AS (
        SELECT
            vs.Store_RefID AS StoreId,
            COUNT(DISTINCT soo.ItemID) AS ItemCount,
            SUM(CAST(soo.Qty - ISNULL(iss.QtyIssd, 0) AS DECIMAL(18, 2))) AS NetQty,
            SUM(CAST(soo.Qty - ISNULL(iss.QtyIssd, 0) AS DECIMAL(18, 2))
                * CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4))) AS TotalValue
        FROM dbo.StockOrderOpening soo WITH (NOLOCK)
        LEFT JOIN (
            SELECT SOO_RefID, SUM(ISNULL(QtyIssd, 0)) AS QtyIssd
            FROM dbo.StockOrderOpening_Issuance WITH (NOLOCK)
            GROUP BY SOO_RefID
        ) iss ON soo.EntryID = iss.SOO_RefID
        INNER JOIN dbo.VStoreShelfs vs WITH (NOLOCK) ON soo.Shelf_RefID = vs.EntryID
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON soo.ItemID = i.ItemID
        WHERE (soo.Qty - ISNULL(iss.QtyIssd, 0)) > 0
          AND vs.Store_RefID IN (@StoreId_LhrSF, @StoreId_LhrRej, @StoreId_SFMGoods)
        GROUP BY vs.Store_RefID
    )
    UPDATE s
    SET s.RecordCount = ISNULL(sf.ItemCount, 0),
        s.TotalQty    = ISNULL(sf.NetQty, 0),
        s.TotalValue  = ISNULL(sf.TotalValue, 0)
    FROM #Summary s
    INNER JOIN SfStoreAgg sf ON s.StoreId = sf.StoreId
    WHERE s.RowKey IN ('C1_LahoreStore_SemiFinish', 'C3_LahoreStore_RejRework', 'C4_SFMGoods');

    -- Populate C2: Lahore Store (Finished)
    UPDATE s
    SET s.RecordCount = ISNULL(fn.ItemCount, 0),
        s.TotalQty    = ISNULL(fn.NetQty, 0),
        s.TotalValue  = ISNULL(fn.TotalValue, 0)
    FROM #Summary s
    CROSS APPLY (
        SELECT
            COUNT(DISTINCT v.ItemID) AS ItemCount,
            SUM(CAST(ISNULL(v.NetQty, 0) AS DECIMAL(18, 2))) AS NetQty,
            SUM(CAST(ISNULL(v.NetQty, 0) AS DECIMAL(18, 2))
                * CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4))) AS TotalValue
        FROM dbo.VItemsWithShelfWiseStock v WITH (NOLOCK)
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON v.ItemID = i.ItemID
        WHERE v.NetQty > 0
          AND v.Store_RefID = @StoreId_LhrFinish
    ) fn
    WHERE s.RowKey = 'C2_LahoreStore_Finished';

    -- Populate C5: Raw Material
    UPDATE s
    SET s.RecordCount = ISNULL(rm.ItemCount, 0),
        s.TotalQty    = ISNULL(rm.TotalQty, 0),
        s.TotalValue  = ISNULL(rm.TotalValue, 0)
    FROM #Summary s
    CROSS APPLY (
        SELECT
            COUNT(*) AS ItemCount,
            SUM(CAST(ISNULL(QtyInStock, 0) AS DECIMAL(18, 2))) AS TotalQty,
            SUM(CAST(ISNULL(QtyInStock, 0) AS DECIMAL(18, 2))
                * CAST(CASE WHEN ISNULL(AvgRate, 0) > 0 THEN AvgRate ELSE ISNULL(Rate, 0) END AS DECIMAL(18, 4))) AS TotalValue
        FROM dbo.VRM WITH (NOLOCK)
        WHERE QtyInStock > 0
    ) rm
    WHERE s.RowKey = 'C5_RawMaterial';

    -- Result Set 1: The 16 Summary Rows
    SELECT
        SortOrder,
        RowKey,
        SectionCode,
        SectionTitle,
        ReportName,
        CountLabel,
        RecordCount,
        TotalQty,
        TotalValue,
        StoreId,
        StoreName
    FROM #Summary
    ORDER BY SortOrder;

    -- Result Set 2: Last 12 Months Trend Series
    DECLARE @EndMonth DATETIME = DATEFROMPARTS(YEAR(ISNULL(@DTTo, GETDATE())), MONTH(ISNULL(@DTTo, GETDATE())), 1);
    DECLARE @StartMonth DATETIME = DATEADD(MONTH, -11, @EndMonth);
    DECLARE @EndMonthExcl DATETIME = DATEADD(MONTH, 1, @EndMonth);

    ;WITH Months AS (
        SELECT 0 AS n, @StartMonth AS MonthStart
        UNION ALL SELECT 1, DATEADD(MONTH, 1, @StartMonth)
        UNION ALL SELECT 2, DATEADD(MONTH, 2, @StartMonth)
        UNION ALL SELECT 3, DATEADD(MONTH, 3, @StartMonth)
        UNION ALL SELECT 4, DATEADD(MONTH, 4, @StartMonth)
        UNION ALL SELECT 5, DATEADD(MONTH, 5, @StartMonth)
        UNION ALL SELECT 6, DATEADD(MONTH, 6, @StartMonth)
        UNION ALL SELECT 7, DATEADD(MONTH, 7, @StartMonth)
        UNION ALL SELECT 8, DATEADD(MONTH, 8, @StartMonth)
        UNION ALL SELECT 9, DATEADD(MONTH, 9, @StartMonth)
        UNION ALL SELECT 10, DATEADD(MONTH, 10, @StartMonth)
        UNION ALL SELECT 11, DATEADD(MONTH, 11, @StartMonth)
    ),
    RcvTrend AS (
        SELECT
            FORMAT(vr.DT, 'yyyy-MM') AS MonthKey,
            SUM(CASE WHEN b.VRD_RefID IS NOT NULL
                     THEN CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4))
                     ELSE 0 END) AS BilledValue,
            SUM(CASE WHEN b.VRD_RefID IS NULL
                     THEN CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4))
                     ELSE 0 END) AS UnbilledValue
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
        LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
        LEFT JOIN #BilledVRD b ON vrd.EntryID = b.VRD_RefID
        WHERE vr.DT >= @StartMonth AND vr.DT < @EndMonthExcl
          AND vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        GROUP BY FORMAT(vr.DT, 'yyyy-MM')
    ),
    DispTrend AS (
        SELECT
            FORMAT(dl.DT, 'yyyy-MM') AS MonthKey,
            SUM(CAST(ISNULL(dldv.Qty, 0) AS DECIMAL(18, 2))
                * CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4))) AS DispatchedValue
        FROM dbo.DispatchListDetail_VRD dldv WITH (NOLOCK)
        INNER JOIN dbo.vendRcvdDetail vrd WITH (NOLOCK) ON dldv.VRD_RefID = vrd.EntryID
        INNER JOIN dbo.DispatchListDetails_Adv dlda WITH (NOLOCK) ON dldv.DLD_RefID = dlda.EntryID
        INNER JOIN dbo.DispatchList dl WITH (NOLOCK) ON dlda.RefID = dl.EntryID
        LEFT JOIN #LotCumRate lcr ON vrd.LotNo = lcr.LotNo
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
        WHERE dl.DT >= @StartMonth AND dl.DT < @EndMonthExcl
        GROUP BY FORMAT(dl.DT, 'yyyy-MM')
    ),
    PoTrend AS (
        SELECT
            FORMAT(vi.DT, 'yyyy-MM') AS MonthKey,
            SUM(CAST(ISNULL(vid.IssQty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(vid.Rate, 0) AS DECIMAL(18, 4))) AS MakerPOIssuedValue
        FROM dbo.VendIssued vi WITH (NOLOCK)
        INNER JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vi.EntryID = vid.RefID
        WHERE vi.DT >= @StartMonth AND vi.DT < @EndMonthExcl
          AND vid.LotNo = '0'
        GROUP BY FORMAT(vi.DT, 'yyyy-MM')
    )
    SELECT
        FORMAT(m.MonthStart, 'yyyy-MM') AS MonthKey,
        FORMAT(m.MonthStart, 'MMM yy') AS MonthLabel,
        CAST(ISNULL(rt.BilledValue, 0) AS DECIMAL(18, 2)) AS BilledValue,
        CAST(ISNULL(rt.UnbilledValue, 0) AS DECIMAL(18, 2)) AS UnbilledValue,
        CAST(ISNULL(dt.DispatchedValue, 0) AS DECIMAL(18, 2)) AS DispatchedValue,
        CAST(ISNULL(pt.MakerPOIssuedValue, 0) AS DECIMAL(18, 2)) AS MakerPOIssuedValue
    FROM Months m
    LEFT JOIN RcvTrend rt ON FORMAT(m.MonthStart, 'yyyy-MM') = rt.MonthKey
    LEFT JOIN DispTrend dt ON FORMAT(m.MonthStart, 'yyyy-MM') = dt.MonthKey
    LEFT JOIN PoTrend pt ON FORMAT(m.MonthStart, 'yyyy-MM') = pt.MonthKey
    ORDER BY m.n;
END
GO

-- 4. Stored Procedure: Drill-Down Detail Modal (Uniform Schema for all 16 Rows)

SET ANSI_NULLS ON;
GO
SET QUOTED_IDENTIFIER ON;
GO

CREATE OR ALTER PROCEDURE [dbo].[SP_InventoryOneClickReport_Detail]
    @RowKey VARCHAR(50),
    @DTFrom DATETIME = NULL,
    @DTTo   DATETIME = NULL
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @FromBound DATETIME = CASE WHEN @DTFrom IS NULL THEN NULL ELSE CAST(CAST(@DTFrom AS DATE) AS DATETIME) END;
    DECLARE @ToBoundExcl DATETIME = CASE WHEN @DTTo IS NULL THEN NULL ELSE DATEADD(DAY, 1, CAST(CAST(@DTTo AS DATE) AS DATETIME)) END;
    DECLARE @Today DATE = CAST(GETDATE() AS DATE);

    IF @RowKey = 'A4_DispatchNotShipped'
    BEGIN
        SELECT TOP 2000
            CAST(ISNULL(DispatchListNo, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(OrderNo, '') + CASE WHEN ISNULL(LotNo, '') <> '' THEN ' / Lot ' + LotNo ELSE '' END AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(CustCode, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST('Dispatched - Pending Invoice' AS VARCHAR(150)) AS ProcessOrStatus,
            DispatchDT AS ActivityDT,
            DispatchedQty AS Qty,
            UnitRate,
            TotalValue
        FROM dbo.VInventoryOneClick_DispatchNotShipped WITH (NOLOCK)
        WHERE (@FromBound IS NULL OR DispatchDT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR DispatchDT < @ToBoundExcl)
        ORDER BY DispatchDT DESC, TotalValue DESC;
        RETURN;
    END

    IF @RowKey = 'A7_ShippedNotClosed'
    BEGIN
        SELECT TOP 2000
            CAST(ISNULL(LotNo, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(OrderNo, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(CustCode, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(ISNULL(CurrentProcess, '') AS VARCHAR(150)) AS ProcessOrStatus,
            LastActivityDT AS ActivityDT,
            Qty,
            UnitRate,
            TotalValue
        FROM dbo.VInventoryOneClick_ShippedNotClosed WITH (NOLOCK)
        WHERE (@FromBound IS NULL OR LastActivityDT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR LastActivityDT < @ToBoundExcl)
        ORDER BY LastActivityDT DESC, TotalValue DESC;
        RETURN;
    END

    IF @RowKey IN ('A1_BilledNotClosed', 'A2_OpenLotsNonBilled', 'A3_CloseLotsNonBilled')
    BEGIN
        DECLARE @DClosingProcID INT = ISNULL((
            SELECT TOP 1 TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT)
            FROM dbo.GeneralData gd WITH (NOLOCK)
            WHERE gd.DataName = 'ReceivingList_ClosingProcessID'
              AND TRY_CAST(LTRIM(RTRIM(gd.DataValue)) AS INT) > 0
        ), 19);

        IF OBJECT_ID('tempdb..#DMatPoints') IS NOT NULL DROP TABLE #DMatPoints;
        CREATE TABLE #DMatPoints (ProcessID INT NOT NULL PRIMARY KEY);
        INSERT INTO #DMatPoints (ProcessID)
        SELECT DISTINCT MaturityProcessID FROM dbo.ProcessMaturityMapping WITH (NOLOCK) WHERE MaturityProcessID IS NOT NULL
        UNION
        SELECT @DClosingProcID;

        IF OBJECT_ID('tempdb..#DItemProcTarget') IS NOT NULL DROP TABLE #DItemProcTarget;
        CREATE TABLE #DItemProcTarget (
            ItemID       VARCHAR(100) NOT NULL,
            ProcessID    INT NOT NULL,
            TargetMatSNO INT NULL,
            PRIMARY KEY (ItemID, ProcessID)
        );
        ;WITH ItemProcAgg AS (
            SELECT ItemID, ProcessID, MAX(SNO) AS SNO
            FROM dbo.ItemProcesses WITH (NOLOCK)
            GROUP BY ItemID, ProcessID
        ),
        ItemProcWin AS (
            SELECT
                ip.ItemID,
                ip.ProcessID,
                MIN(CASE WHEN mp.ProcessID IS NOT NULL THEN ip.SNO END)
                    OVER (
                        PARTITION BY ip.ItemID
                        ORDER BY ip.SNO ASC, CASE WHEN mp.ProcessID IS NOT NULL THEN 0 ELSE 1 END ASC
                        ROWS BETWEEN 1 FOLLOWING AND UNBOUNDED FOLLOWING
                    ) AS NextMatSNO,
                MAX(CASE WHEN ip.ProcessID = @DClosingProcID THEN ip.SNO END)
                    OVER (PARTITION BY ip.ItemID) AS CloseSNO
            FROM ItemProcAgg ip
            LEFT JOIN #DMatPoints mp ON mp.ProcessID = ip.ProcessID
        )
        INSERT INTO #DItemProcTarget (ItemID, ProcessID, TargetMatSNO)
        SELECT
            ip.ItemID,
            ip.ProcessID,
            COALESCE(mappedMat.SNO, CASE WHEN pmm.ProcessID IS NULL THEN ip.NextMatSNO END, ip.CloseSNO) AS TargetMatSNO
        FROM ItemProcWin ip
        LEFT JOIN dbo.ProcessMaturityMapping pmm WITH (NOLOCK) ON pmm.ProcessID = ip.ProcessID
        LEFT JOIN ItemProcAgg mappedMat ON mappedMat.ItemID = ip.ItemID AND mappedMat.ProcessID = pmm.MaturityProcessID;

        IF OBJECT_ID('tempdb..#DCloseMat') IS NOT NULL DROP TABLE #DCloseMat;
        CREATE TABLE #DCloseMat (ItemID VARCHAR(100) NOT NULL PRIMARY KEY, CloseSNO INT NOT NULL);
        INSERT INTO #DCloseMat (ItemID, CloseSNO)
        SELECT ItemID, MAX(SNO) FROM dbo.ItemProcesses WITH (NOLOCK) WHERE ProcessID = @DClosingProcID GROUP BY ItemID;

        IF OBJECT_ID('tempdb..#DBilledVRD') IS NOT NULL DROP TABLE #DBilledVRD;
        CREATE TABLE #DBilledVRD (VRD_RefID INT NOT NULL PRIMARY KEY);
        INSERT INTO #DBilledVRD (VRD_RefID)
        SELECT DISTINCT VRD_RefID FROM dbo.MakerPostedBillsDetail_Receivings WITH (NOLOCK) WHERE VRD_RefID IS NOT NULL;

        IF OBJECT_ID('tempdb..#DLotFlags') IS NOT NULL DROP TABLE #DLotFlags;
        CREATE TABLE #DLotFlags (
            LotNo           VARCHAR(100) NOT NULL PRIMARY KEY,
            MaxLotSNO       INT NULL,
            HasClosingProc  BIT NOT NULL,
            HasDispatch     BIT NOT NULL,
            HasFinishStore  BIT NOT NULL,
            HasSFStore      BIT NOT NULL,
            IsLotClosed     BIT NOT NULL,
            LastVRD_EntryID INT NULL
        );
        INSERT INTO #DLotFlags (LotNo, MaxLotSNO, HasClosingProc, HasDispatch, HasFinishStore, HasSFStore, IsLotClosed, LastVRD_EntryID)
        SELECT
            vrd.LotNo,
            MAX(ip.SNO) AS MaxLotSNO,
            CAST(MAX(CASE WHEN vr.ProcessID = @DClosingProcID THEN 1 ELSE 0 END) AS BIT) AS HasClosingProc,
            CAST(MAX(CASE WHEN dld.VRD_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasDispatch,
            CAST(MAX(CASE WHEN trf.VRD_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasFinishStore,
            CAST(MAX(CASE WHEN ltd.VRD_From_RefID IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS HasSFStore,
            CAST(MAX(CASE WHEN lc.LotNo IS NOT NULL THEN 1 ELSE 0 END) AS BIT) AS IsLotClosed,
            MAX(vrd.EntryID) AS LastVRD_EntryID
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
        LEFT JOIN dbo.ItemProcesses ip WITH (NOLOCK) ON ip.ItemID = vrd.ItemCode AND ip.ProcessID = vr.ProcessID
        LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.DispatchListDetail_VRD WITH (NOLOCK) WHERE VRD_RefID IS NOT NULL) dld ON dld.VRD_RefID = vrd.EntryID
        LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.TransferredToReadyFinishLotsDetail WITH (NOLOCK) WHERE VRD_RefID IS NOT NULL) trf ON trf.VRD_RefID = vrd.EntryID
        LEFT JOIN (SELECT DISTINCT VRD_From_RefID FROM dbo.LotTransferDetails WITH (NOLOCK) WHERE SOO_RefID IS NOT NULL AND SOO_RefID > 0) ltd ON ltd.VRD_From_RefID = vrd.EntryID
        LEFT JOIN (SELECT DISTINCT LotNo FROM dbo.Lots_Closed WITH (NOLOCK) WHERE LotNo IS NOT NULL) lc ON lc.LotNo = vrd.LotNo
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        GROUP BY vrd.LotNo;

        IF OBJECT_ID('tempdb..#DLotProcs') IS NOT NULL DROP TABLE #DLotProcs;
        CREATE TABLE #DLotProcs (
            LotNo     VARCHAR(100) NOT NULL,
            ProcessID INT NOT NULL,
            PRIMARY KEY (LotNo, ProcessID)
        );
        INSERT INTO #DLotProcs (LotNo, ProcessID)
        SELECT DISTINCT vrd2.LotNo, vr2.ProcessID
        FROM dbo.vendRcvdDetail vrd2 WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr2 WITH (NOLOCK) ON vrd2.RefID = vr2.EntryID
        INNER JOIN #DMatPoints mp ON mp.ProcessID = vr2.ProcessID
        WHERE vrd2.LotNo IS NOT NULL AND vrd2.LotNo <> '0';

        ;WITH Classified AS (
            SELECT
                vrd.LotNo,
                vrd.OrderNo,
                m.VenderName,
                vrd.ItemCode,
                i.ItemName,
                p.Description AS ProcessName,
                vr.DT,
                vrd.EntryID AS VRD_EntryID,
                lf.IsLotClosed,
                lf.LastVRD_EntryID,
                CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2)) AS Qty,
                CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4)) AS UnitRate,
                CASE
                    WHEN b.VRD_RefID IS NOT NULL AND IsMatured.Val = 0 THEN 'A1_BilledNotClosed'
                    WHEN b.VRD_RefID IS NULL     AND IsMatured.Val = 0 THEN 'A2_OpenLotsNonBilled'
                    WHEN b.VRD_RefID IS NULL     AND IsMatured.Val = 1 THEN 'A3_CloseLotsNonBilled'
                    ELSE NULL
                END AS RowKey
            FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
            INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
            INNER JOIN dbo.ProcessMaturityMapping pmm WITH (NOLOCK) ON pmm.ProcessID = vr.ProcessID
            INNER JOIN dbo.Makers m WITH (NOLOCK) ON vr.VendID = m.VendID
            INNER JOIN dbo.Processes p WITH (NOLOCK) ON vr.ProcessID = p.ProcessID
            INNER JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
            INNER JOIN #DLotFlags lf ON lf.LotNo = vrd.LotNo
            LEFT JOIN #DLotProcs lp ON lp.LotNo = vrd.LotNo AND lp.ProcessID = pmm.MaturityProcessID
            LEFT JOIN #DItemProcTarget ipt ON ipt.ItemID = vrd.ItemCode AND ipt.ProcessID = vr.ProcessID
            LEFT JOIN #DCloseMat cm ON cm.ItemID = vrd.ItemCode
            LEFT JOIN #DBilledVRD b ON vrd.EntryID = b.VRD_RefID
            LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
            CROSS APPLY (
                SELECT CASE
                    WHEN lf.HasDispatch = 1 OR lf.HasFinishStore = 1 OR lf.HasSFStore = 1 OR lf.IsLotClosed = 1 OR lf.HasClosingProc = 1 THEN 1
                    WHEN lp.ProcessID IS NOT NULL THEN 1
                    WHEN COALESCE(ipt.TargetMatSNO, cm.CloseSNO) IS NOT NULL AND lf.MaxLotSNO >= COALESCE(ipt.TargetMatSNO, cm.CloseSNO) THEN 1
                    ELSE 0
                END AS Val
            ) IsMatured
            WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        )
        SELECT TOP 2000
            CAST(ISNULL(c.LotNo, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(c.OrderNo, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(c.VenderName, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(c.ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(c.ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(ISNULL(c.ProcessName, '') + CASE WHEN c.IsLotClosed = 0 AND NULLIF(LTRIM(RTRIM(ISNULL(pLast.Description, ''))), '') IS NOT NULL AND ISNULL(pLast.Description, '') <> ISNULL(c.ProcessName, '') THEN ' [Now: ' + pLast.Description + ']' ELSE '' END AS VARCHAR(150)) AS ProcessOrStatus,
            c.DT AS ActivityDT,
            c.Qty,
            c.UnitRate,
            c.Qty * c.UnitRate AS TotalValue
        FROM Classified c
        LEFT JOIN dbo.vendRcvdDetail vrdLast WITH (NOLOCK) ON vrdLast.EntryID = c.LastVRD_EntryID
        LEFT JOIN dbo.VendReceived vrLast WITH (NOLOCK) ON vrLast.EntryID = vrdLast.RefID
        LEFT JOIN dbo.Processes pLast WITH (NOLOCK) ON pLast.ProcessID = vrLast.ProcessID
        WHERE c.RowKey = @RowKey
          AND (@FromBound IS NULL OR c.DT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR c.DT < @ToBoundExcl)
        ORDER BY c.DT DESC, TotalValue DESC;
        RETURN;
    END

    IF @RowKey IN ('A5_OpenStockLots', 'A6_RunningAgainstOrders')
    BEGIN
        IF OBJECT_ID('tempdb..#RClosedLots') IS NOT NULL DROP TABLE #RClosedLots;
        CREATE TABLE #RClosedLots (LotNo VARCHAR(100) NOT NULL PRIMARY KEY);
        INSERT INTO #RClosedLots (LotNo)
        SELECT DISTINCT vrd.LotNo FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.DispatchListDetail_VRD dld WITH (NOLOCK) ON vrd.EntryID = dld.VRD_RefID
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        UNION
        SELECT DISTINCT vrd.LotNo FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.TransferredToReadyFinishLotsDetail trf WITH (NOLOCK) ON vrd.EntryID = trf.VRD_RefID
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        UNION
        SELECT DISTINCT LotNo FROM dbo.Lots_Closed WITH (NOLOCK)
        WHERE LotNo IS NOT NULL AND LotNo <> '0';

        IF OBJECT_ID('tempdb..#RCumRate') IS NOT NULL DROP TABLE #RCumRate;
        CREATE TABLE #RCumRate (LotNo VARCHAR(100) NOT NULL PRIMARY KEY, CumRate DECIMAL(18, 4) NOT NULL);
        INSERT INTO #RCumRate (LotNo, CumRate)
        SELECT vrd.LotNo, SUM(CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4)))
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        GROUP BY vrd.LotNo;

        IF OBJECT_ID('tempdb..#RUnshipped') IS NOT NULL DROP TABLE #RUnshipped;
        CREATE TABLE #RUnshipped (OrderNo VARCHAR(100) NOT NULL PRIMARY KEY);
        INSERT INTO #RUnshipped (OrderNo)
        SELECT DISTINCT OrderNo FROM dbo.VUnshippedOrderList WITH (NOLOCK) WHERE OrderNo IS NOT NULL;

        ;WITH RunRows AS (
            SELECT vid.LotNo, vid.OrderNo, vid.ItemCode, vi.ProcessID, vi.DT,
                   CAST(ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0) AS DECIMAL(18, 2)) AS Qty
            FROM dbo.VendIssdDetail vid WITH (NOLOCK)
            INNER JOIN dbo.VendIssued vi WITH (NOLOCK) ON vid.RefID = vi.EntryID
            WHERE vid.LotNo IS NOT NULL AND vid.LotNo <> '0' AND (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) > 0
              AND NOT EXISTS (SELECT 1 FROM dbo.vendRcvdDetail r WITH (NOLOCK) WHERE r.Issue_RefID = vid.EntryID)
            UNION ALL
            SELECT vrd.LotNo, vrd.OrderNo, vrd.ItemCode, vr.ProcessID, vr.DT,
                   CAST(ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.IssQty, 0) - ISNULL(vrd.Wastage, 0) - ISNULL(vrd.ReWorkQty, 0) AS DECIMAL(18, 2)) AS Qty
            FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
            INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
            WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
              AND (ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.IssQty, 0) - ISNULL(vrd.Wastage, 0) - ISNULL(vrd.ReWorkQty, 0)) > 0
              AND ISNULL(vrd.Opening_RefID, 0) = 0
              AND NOT EXISTS (SELECT 1 FROM dbo.VendIssdDetail vi2 WITH (NOLOCK) WHERE vi2.Rcvd_RefID = vrd.EntryID)
        ),
        Agg AS (
            SELECT rr.LotNo, MAX(rr.OrderNo) AS OrderNo, MAX(rr.ItemCode) AS ItemCode,
                   MAX(rr.ProcessID) AS ProcessID, MAX(rr.DT) AS LastDT, SUM(rr.Qty) AS Qty
            FROM RunRows rr
            WHERE NOT EXISTS (SELECT 1 FROM #RClosedLots cl WHERE cl.LotNo = rr.LotNo)
              AND (@FromBound IS NULL OR rr.DT >= @FromBound)
              AND (@ToBoundExcl IS NULL OR rr.DT < @ToBoundExcl)
            GROUP BY rr.LotNo
        )
        SELECT TOP 2000
            CAST(a.LotNo AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(a.OrderNo, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(co.CustCode, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(a.ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(i.ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(ISNULL(p.Description, '') AS VARCHAR(150)) AS ProcessOrStatus,
            a.LastDT AS ActivityDT,
            a.Qty,
            CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4)) AS UnitRate,
            a.Qty * CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4)) AS TotalValue
        FROM Agg a
        LEFT JOIN #RUnshipped uo ON a.OrderNo = uo.OrderNo
        LEFT JOIN #RCumRate lcr ON a.LotNo = lcr.LotNo
        LEFT JOIN dbo.FCustomerOrders co WITH (NOLOCK) ON a.OrderNo = co.OrderNo
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON a.ItemCode = i.ItemID
        LEFT JOIN dbo.Processes p WITH (NOLOCK) ON a.ProcessID = p.ProcessID
        WHERE (
            (@RowKey = 'A5_OpenStockLots'        AND ISNULL(a.OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', ''))
         OR (@RowKey = 'A6_RunningAgainstOrders' AND ISNULL(a.OrderNo, '') NOT IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') AND uo.OrderNo IS NOT NULL)
        )
        ORDER BY TotalValue DESC;
        RETURN;
    END

    IF @RowKey IN ('B1_OpenMakerPO_Orders', 'B2_OpenMakerPO_Stock', 'B3_OverdueMakerPO_Orders', 'B4_OverdueMakerPO_Stock')
    BEGIN
        SELECT TOP 2000
            CAST(ISNULL(v.MasterPONo, v.RecieptID) AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(v.OrderNo, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(v.VenderName, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(v.ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(i.ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(CASE WHEN v.ReturnDT < @Today THEN 'Overdue' ELSE 'On Schedule' END AS VARCHAR(150)) AS ProcessOrStatus,
            v.ReturnDT AS ActivityDT,
            CAST(ISNULL(v.Qty, 0) AS DECIMAL(18, 2)) AS Qty,
            CAST(ISNULL(v.Rate, 0) AS DECIMAL(18, 4)) AS UnitRate,
            CAST(ISNULL(v.Qty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(v.Rate, 0) AS DECIMAL(18, 4)) AS TotalValue
        FROM dbo.VItemOpenPOs v WITH (NOLOCK)
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON v.ItemCode = i.ItemID
        WHERE v.Qty > 0
          AND (
              (@RowKey = 'B1_OpenMakerPO_Orders'    AND ISNULL(v.OrderNo, '') NOT IN ('Stock-Order', 'Stock-OrderIss', 'Stock', ''))
           OR (@RowKey = 'B2_OpenMakerPO_Stock'     AND ISNULL(v.OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', ''))
           OR (@RowKey = 'B3_OverdueMakerPO_Orders' AND ISNULL(v.OrderNo, '') NOT IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') AND v.ReturnDT < @Today)
           OR (@RowKey = 'B4_OverdueMakerPO_Stock'  AND ISNULL(v.OrderNo, '') IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '') AND v.ReturnDT < @Today)
          )
        ORDER BY v.ReturnDT ASC, TotalValue DESC;
        RETURN;
    END

    IF @RowKey IN ('C1_LahoreStore_SemiFinish', 'C3_LahoreStore_RejRework', 'C4_SFMGoods')
    BEGIN
        DECLARE @TargetStoreId INT = CASE @RowKey
            WHEN 'C1_LahoreStore_SemiFinish' THEN (SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK) WHERE StoreName = 'Lahore Store (Semi-Finish)' OR EntryID = 1013 ORDER BY CASE WHEN StoreName = 'Lahore Store (Semi-Finish)' THEN 0 ELSE 1 END)
            WHEN 'C3_LahoreStore_RejRework'  THEN (SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK) WHERE StoreName = 'Lahore Store (Rej/Rework)' OR EntryID = 1014 ORDER BY CASE WHEN StoreName = 'Lahore Store (Rej/Rework)' THEN 0 ELSE 1 END)
            WHEN 'C4_SFMGoods'               THEN (SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK) WHERE StoreName = 'SFM Goods' OR EntryID = 3 ORDER BY CASE WHEN StoreName = 'SFM Goods' THEN 0 ELSE 1 END)
        END;

        SELECT TOP 2000
            CAST(ISNULL(soo.LotNo_Manual, CAST(soo.EntryID AS VARCHAR(50))) AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(vs.StoreName, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(CONCAT(ISNULL(vs.RackNo, ''), CASE WHEN ISNULL(vs.ShelfNo, '') <> '' THEN ' / ' + vs.ShelfNo ELSE '' END) AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(soo.ItemID, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(i.ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(ISNULL(p.Description, 'Semi-Finish') AS VARCHAR(150)) AS ProcessOrStatus,
            soo.DTEntry AS ActivityDT,
            CAST(soo.Qty - ISNULL(iss.QtyIssd, 0) AS DECIMAL(18, 2)) AS Qty,
            CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)) AS UnitRate,
            CAST(soo.Qty - ISNULL(iss.QtyIssd, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)) AS TotalValue
        FROM dbo.StockOrderOpening soo WITH (NOLOCK)
        LEFT JOIN (SELECT SOO_RefID, SUM(ISNULL(QtyIssd, 0)) AS QtyIssd FROM dbo.StockOrderOpening_Issuance WITH (NOLOCK) GROUP BY SOO_RefID) iss ON soo.EntryID = iss.SOO_RefID
        INNER JOIN dbo.VStoreShelfs vs WITH (NOLOCK) ON soo.Shelf_RefID = vs.EntryID
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON soo.ItemID = i.ItemID
        LEFT JOIN dbo.Processes p WITH (NOLOCK) ON soo.ProcessID = p.ProcessID
        WHERE (soo.Qty - ISNULL(iss.QtyIssd, 0)) > 0
          AND vs.Store_RefID = @TargetStoreId
        ORDER BY TotalValue DESC;
        RETURN;
    END

    IF @RowKey = 'C2_LahoreStore_Finished'
    BEGIN
        DECLARE @FinishStoreId INT = (SELECT TOP 1 EntryID FROM dbo.Stores WITH (NOLOCK) WHERE StoreName = 'Lahore Store (Finish)' OR EntryID = 1012 ORDER BY CASE WHEN StoreName = 'Lahore Store (Finish)' THEN 0 ELSE 1 END);

        SELECT TOP 2000
            CAST(ISNULL(v.RackNo, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(v.StoreName, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(CONCAT(ISNULL(v.RackNo, ''), CASE WHEN ISNULL(v.ShelfNo, '') <> '' THEN ' / ' + v.ShelfNo ELSE '' END) AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(v.ItemID, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(i.ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST('Finished Stock' AS VARCHAR(150)) AS ProcessOrStatus,
            CAST(NULL AS DATETIME) AS ActivityDT,
            CAST(ISNULL(v.NetQty, 0) AS DECIMAL(18, 2)) AS Qty,
            CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4)) AS UnitRate,
            CAST(ISNULL(v.NetQty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4)) AS TotalValue
        FROM dbo.VItemsWithShelfWiseStock v WITH (NOLOCK)
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON v.ItemID = i.ItemID
        WHERE v.NetQty > 0
          AND v.Store_RefID = @FinishStoreId
        ORDER BY TotalValue DESC;
        RETURN;
    END

    IF @RowKey = 'C5_RawMaterial'
    BEGIN
        SELECT TOP 2000
            CAST(ISNULL(RMID1, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(Unit, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(GroupName, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(RMID1, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(RMName, '') AS VARCHAR(250)) AS ItemName,
            CAST('Raw Material' AS VARCHAR(150)) AS ProcessOrStatus,
            CAST(NULL AS DATETIME) AS ActivityDT,
            CAST(ISNULL(QtyInStock, 0) AS DECIMAL(18, 2)) AS Qty,
            CAST(CASE WHEN ISNULL(AvgRate, 0) > 0 THEN AvgRate ELSE ISNULL(Rate, 0) END AS DECIMAL(18, 4)) AS UnitRate,
            CAST(ISNULL(QtyInStock, 0) AS DECIMAL(18, 2))
                * CAST(CASE WHEN ISNULL(AvgRate, 0) > 0 THEN AvgRate ELSE ISNULL(Rate, 0) END AS DECIMAL(18, 4)) AS TotalValue
        FROM dbo.VRM WITH (NOLOCK)
        WHERE QtyInStock > 0
        ORDER BY TotalValue DESC;
        RETURN;
    END
END
GO



