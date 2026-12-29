-- ============================================================================
-- Inventory One-Click Report (Wrangler Executive Dashboard)
-- Schema Objects Only (Database-Independent & 100% Idempotent)
-- NOTE: Does NOT insert Enable_InventoryOneClickReport into GeneralData.
--       That activation flag is applied ONLY on Wrangler's database via
--       Enable_InventoryOneClickReport_WranglerOnly.sql.
-- ============================================================================

-- 1. View: Dispatch - Not Shipped (Actual Dispatch Data pending Export Invoice)
CREATE OR ALTER VIEW [dbo].[VInventoryOneClick_DispatchNotShipped]
AS
SELECT
    dl.EntryID AS DispatchListEntryID,
    dl.DispatchListNo AS DispatchListNo,
    dl.DT AS DispatchDT,
    COALESCE(NULLIF(LTRIM(RTRIM(dl.CustCode)), ''), co.CustCode, uoi.CustCode, '') AS CustCode,
    vrd.OrderNo AS OrderNo,
    ISNULL(co.InternalRefNo, '') AS InternalRefNo,
    vrd.LotNo AS LotNo,
    vrd.ItemCode AS ItemCode,
    ISNULL(i.ItemName, '') AS ItemName,
    CAST(ISNULL(dldv.Qty, 0) AS DECIMAL(18, 2)) AS DispatchedQty,
    CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4)) AS UnitRate,
    CAST(ISNULL(dldv.Qty, 0) AS DECIMAL(18, 2))
        * CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4)) AS TotalValue
FROM dbo.DispatchListDetail_VRD dldv WITH (NOLOCK)
INNER JOIN dbo.vendRcvdDetail vrd WITH (NOLOCK) ON dldv.VRD_RefID = vrd.EntryID
INNER JOIN dbo.DispatchListDetails_Adv dlda WITH (NOLOCK) ON dldv.DLD_RefID = dlda.EntryID
INNER JOIN dbo.DispatchList dl WITH (NOLOCK) ON dlda.RefID = dl.EntryID
INNER JOIN dbo.VUnshippedOrderItemList uoi WITH (NOLOCK)
    ON vrd.OrderNo = uoi.OrderNo
   AND vrd.ItemCode = uoi.CompItemCode
LEFT JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
LEFT JOIN dbo.FCustomerOrders co WITH (NOLOCK) ON vrd.OrderNo = co.OrderNo
OUTER APPLY (
    SELECT SUM(CAST(ISNULL(NULLIF(vid2.Rate, 0), ISNULL(vrd2.Rate, 0)) AS DECIMAL(18, 4))) AS CumRate
    FROM dbo.vendRcvdDetail vrd2 WITH (NOLOCK)
    LEFT JOIN dbo.VendIssdDetail vid2 WITH (NOLOCK) ON vrd2.Issue_RefID = vid2.EntryID
    WHERE vrd2.LotNo = vrd.LotNo
      AND vrd2.LotNo IS NOT NULL
      AND vrd2.LotNo <> '0'
) lcr;
GO

-- 2. View: Shipped - Not Closed (Open/Running Lots whose Customer Order is already Shipped)
CREATE OR ALTER VIEW [dbo].[VInventoryOneClick_ShippedNotClosed]
AS
WITH RunRows AS (
    SELECT
        vid.LotNo,
        vid.OrderNo,
        vid.ItemCode,
        vi.ProcessID,
        vi.DT,
        CAST(ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0) AS DECIMAL(18, 2)) AS Qty
    FROM dbo.VendIssdDetail vid WITH (NOLOCK)
    INNER JOIN dbo.VendIssued vi WITH (NOLOCK) ON vid.RefID = vi.EntryID
    WHERE vid.LotNo IS NOT NULL
      AND vid.LotNo <> '0'
      AND (ISNULL(vid.IssQty, 0) - ISNULL(vid.RcvdQty, 0)) > 0
      AND NOT EXISTS (
          SELECT 1
          FROM dbo.vendRcvdDetail r WITH (NOLOCK)
          WHERE r.Issue_RefID = vid.EntryID
      )

    UNION ALL

    SELECT
        vrd.LotNo,
        vrd.OrderNo,
        vrd.ItemCode,
        vr.ProcessID,
        vr.DT,
        CAST(ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.IssQty, 0) - ISNULL(vrd.Wastage, 0) - ISNULL(vrd.ReWorkQty, 0) AS DECIMAL(18, 2)) AS Qty
    FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
    INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
    WHERE vrd.LotNo IS NOT NULL
      AND vrd.LotNo <> '0'
      AND (ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.IssQty, 0) - ISNULL(vrd.Wastage, 0) - ISNULL(vrd.ReWorkQty, 0)) > 0
      AND ISNULL(vrd.Opening_RefID, 0) = 0
      AND NOT EXISTS (
          SELECT 1
          FROM dbo.VendIssdDetail vi2 WITH (NOLOCK)
          WHERE vi2.Rcvd_RefID = vrd.EntryID
      )
),
Aggregated AS (
    SELECT
        rr.LotNo,
        MAX(rr.OrderNo) AS OrderNo,
        MAX(rr.ItemCode) AS ItemCode,
        MAX(rr.ProcessID) AS CurrentProcessID,
        MAX(rr.DT) AS LastActivityDT,
        SUM(rr.Qty) AS Qty
    FROM RunRows rr
    WHERE ISNULL(rr.OrderNo, '') NOT IN ('Stock-Order', 'Stock-OrderIss', 'Stock', '')
      AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WITH (NOLOCK) WHERE lc.LotNo = rr.LotNo)
      AND NOT EXISTS (
          SELECT 1
          FROM dbo.vendRcvdDetail d_vrd WITH (NOLOCK)
          INNER JOIN dbo.DispatchListDetail_VRD dld WITH (NOLOCK) ON d_vrd.EntryID = dld.VRD_RefID
          WHERE d_vrd.LotNo = rr.LotNo
      )
      AND NOT EXISTS (
          SELECT 1
          FROM dbo.vendRcvdDetail t_vrd WITH (NOLOCK)
          INNER JOIN dbo.TransferredToReadyFinishLotsDetail trf WITH (NOLOCK) ON t_vrd.EntryID = trf.VRD_RefID
          WHERE t_vrd.LotNo = rr.LotNo
      )
      AND NOT EXISTS (
          SELECT 1
          FROM dbo.VUnshippedOrderList uo WITH (NOLOCK)
          WHERE uo.OrderNo = rr.OrderNo
      )
    GROUP BY rr.LotNo
)
SELECT
    a.LotNo,
    a.OrderNo,
    ISNULL(co.InternalRefNo, '') AS InternalRefNo,
    ISNULL(co.CustCode, '') AS CustCode,
    a.ItemCode,
    ISNULL(i.ItemName, '') AS ItemName,
    ISNULL(p.Description, '') AS CurrentProcess,
    a.LastActivityDT,
    a.Qty,
    CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4)) AS UnitRate,
    a.Qty * CAST(COALESCE(NULLIF(lcr.CumRate, 0), CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 4)), 0) AS DECIMAL(18, 4)) AS TotalValue
FROM Aggregated a
LEFT JOIN dbo.FCustomerOrders co WITH (NOLOCK) ON a.OrderNo = co.OrderNo
LEFT JOIN dbo.Items i WITH (NOLOCK) ON a.ItemCode = i.ItemID
LEFT JOIN dbo.Processes p WITH (NOLOCK) ON a.CurrentProcessID = p.ProcessID
OUTER APPLY (
    SELECT SUM(CAST(ISNULL(NULLIF(vid2.Rate, 0), ISNULL(vrd2.Rate, 0)) AS DECIMAL(18, 4))) AS CumRate
    FROM dbo.vendRcvdDetail vrd2 WITH (NOLOCK)
    LEFT JOIN dbo.VendIssdDetail vid2 WITH (NOLOCK) ON vrd2.Issue_RefID = vid2.EntryID
    WHERE vrd2.LotNo = a.LotNo
      AND vrd2.LotNo IS NOT NULL
      AND vrd2.LotNo <> '0'
) lcr;
GO

-- 3. Stored Procedure: Executive Summary (16 Rows + 12-Month Trend Series)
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

    -- Populate A1, A2, A3
    ;WITH VrdBuckets AS (
        SELECT
            CASE
                WHEN b.VRD_RefID IS NOT NULL AND cl.LotNo IS NULL THEN 'A1_BilledNotClosed'
                WHEN b.VRD_RefID IS NULL AND cl.LotNo IS NULL THEN 'A2_OpenLotsNonBilled'
                WHEN b.VRD_RefID IS NULL AND cl.LotNo IS NOT NULL THEN 'A3_CloseLotsNonBilled'
                ELSE NULL
            END AS RowKey,
            COUNT(DISTINCT vrd.LotNo) AS LotCount,
            SUM(CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2))) AS TotalQty,
            SUM(CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2))
                * CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4))) AS TotalValue
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
        LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
        LEFT JOIN #BilledVRD b ON vrd.EntryID = b.VRD_RefID
        LEFT JOIN #ClosedLots cl ON vrd.LotNo = cl.LotNo
        WHERE vrd.LotNo IS NOT NULL
          AND vrd.LotNo <> '0'
          AND (@FromBound IS NULL OR vr.DT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR vr.DT < @ToBoundExcl)
        GROUP BY CASE
                WHEN b.VRD_RefID IS NOT NULL AND cl.LotNo IS NULL THEN 'A1_BilledNotClosed'
                WHEN b.VRD_RefID IS NULL AND cl.LotNo IS NULL THEN 'A2_OpenLotsNonBilled'
                WHEN b.VRD_RefID IS NULL AND cl.LotNo IS NOT NULL THEN 'A3_CloseLotsNonBilled'
                ELSE NULL
            END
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
        IF OBJECT_ID('tempdb..#DClosedLots') IS NOT NULL DROP TABLE #DClosedLots;
        CREATE TABLE #DClosedLots (LotNo VARCHAR(100) NOT NULL PRIMARY KEY);
        INSERT INTO #DClosedLots (LotNo)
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

        IF OBJECT_ID('tempdb..#DBilledVRD') IS NOT NULL DROP TABLE #DBilledVRD;
        CREATE TABLE #DBilledVRD (VRD_RefID INT NOT NULL PRIMARY KEY);
        INSERT INTO #DBilledVRD (VRD_RefID)
        SELECT DISTINCT VRD_RefID FROM dbo.MakerPostedBillsDetail_Receivings WITH (NOLOCK) WHERE VRD_RefID IS NOT NULL;

        SELECT TOP 2000
            CAST(ISNULL(vrd.LotNo, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(vrd.OrderNo, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(m.VenderName, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(vrd.ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(i.ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(ISNULL(p.Description, '') AS VARCHAR(150)) AS ProcessOrStatus,
            vr.DT AS ActivityDT,
            CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2)) AS Qty,
            CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4)) AS UnitRate,
            CAST(ISNULL(vrd.RcvdQty, 0) AS DECIMAL(18, 2)) * CAST(ISNULL(NULLIF(vid.Rate, 0), ISNULL(vrd.Rate, 0)) AS DECIMAL(18, 4)) AS TotalValue
        FROM dbo.vendRcvdDetail vrd WITH (NOLOCK)
        INNER JOIN dbo.VendReceived vr WITH (NOLOCK) ON vrd.RefID = vr.EntryID
        LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
        LEFT JOIN #DBilledVRD b ON vrd.EntryID = b.VRD_RefID
        LEFT JOIN #DClosedLots cl ON vrd.LotNo = cl.LotNo
        LEFT JOIN dbo.Makers m WITH (NOLOCK) ON vr.VendID = m.VendID
        LEFT JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
        LEFT JOIN dbo.Processes p WITH (NOLOCK) ON vr.ProcessID = p.ProcessID
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
          AND (@FromBound IS NULL OR vr.DT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR vr.DT < @ToBoundExcl)
          AND (
              (@RowKey = 'A1_BilledNotClosed'    AND b.VRD_RefID IS NOT NULL AND cl.LotNo IS NULL)
           OR (@RowKey = 'A2_OpenLotsNonBilled'  AND b.VRD_RefID IS NULL     AND cl.LotNo IS NULL)
           OR (@RowKey = 'A3_CloseLotsNonBilled' AND b.VRD_RefID IS NULL     AND cl.LotNo IS NOT NULL)
          )
        ORDER BY vr.DT DESC, TotalValue DESC;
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

-- 5. View: Extended Open Maker POs (powers InventoryOneClick_Maker_Open_POs.rpt)
CREATE OR ALTER VIEW [dbo].[VItemOpenPOs_Ex]
AS
SELECT
    dbo.VendIssued.EntryID,
    dbo.Makers.VendID1,
    dbo.Makers.VenderName,
    dbo.VendIssued.RecieptID,
    dbo.VendIssued.MasterPONo,
    dbo.VendIssdDetail.OrderNo,
    dbo.VendIssdDetail_ReturnDTs.IssQty + ISNULL(VMasterPOReturnToOriginatorWastage.Wastage, 0) - dbo.VendIssdDetail_ReturnDTs.RcvQty AS Qty,
    dbo.VendIssdDetail_ReturnDTs.ReturnDT,
    dbo.VendIssdDetail.ItemCode,
    dbo.VendIssdDetail.EntryID AS VID_EntryID,
    dbo.VendIssdDetail.Rate,
    dbo.VendIssued.DT,
    dbo.Processes.Description,
    dbo.VendIssdDetail.RcvdQty,
    dbo.Items.ItemName,
    dbo.FCustomerOrders.CustCode,
    dbo.FCustomerOrders.InternalRefNo,
    dbo.VendIssued.Closed,
    dbo.Makers.Phone1,
    dbo.Makers.Phone2,
    dbo.Makers.Address,
    dbo.Makers.Mobile,
    dbo.Makers.CompanyName,
    dbo.Makers.Fax1
FROM dbo.VendIssued
LEFT JOIN dbo.VMasterPOReturnToOriginatorWastage
    ON dbo.VendIssued.MasterPONo = dbo.VMasterPOReturnToOriginatorWastage.MasterPONo
   AND dbo.VendIssued.ItemID = dbo.VMasterPOReturnToOriginatorWastage.ItemCode
INNER JOIN dbo.VendIssdDetail
    ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID
INNER JOIN dbo.Processes
    ON dbo.VendIssdDetail.RcvProcessID = dbo.Processes.ProcessID
INNER JOIN dbo.Items
    ON dbo.VendIssdDetail.ItemCode = dbo.Items.ItemID
LEFT JOIN dbo.FCustomerOrders
    ON dbo.VendIssdDetail.OrderNo = dbo.FCustomerOrders.OrderNo
INNER JOIN dbo.VendIssdDetail_ReturnDTs
    ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_ReturnDTs.VIS_RefID
INNER JOIN dbo.Makers
    ON dbo.VendIssued.VendID = dbo.Makers.VendID
WHERE dbo.VendIssued.Closed = 0
  AND dbo.VendIssdDetail.LotNo = '0'
  AND (dbo.VendIssdDetail_ReturnDTs.IssQty + ISNULL(VMasterPOReturnToOriginatorWastage.Wastage, 0) - dbo.VendIssdDetail_ReturnDTs.RcvQty) > 0;
GO
