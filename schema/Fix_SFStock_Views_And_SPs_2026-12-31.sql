-- ============================================================================
-- Fix_SFStock_Views_And_SPs_2026-12-31.sql
-- Date: 2026-12-31
-- Purpose: Fix Semi-Finish Stock quantity mismatches caused by obsolete
--          INNER JOIN VendRcvdDetail ON Opening_RefID = VStockOrderOpening.EntryID.
--          Production lots transferred to SF Stock (LotTransferDetails.Type = 2)
--          do NOT create VendRcvdDetail shadow rows (commented out since 2021),
--          so those rows were silently dropped from SF stock views/reports/SPs.
--          VStockOrderOpening already tracks IssdQty accurately from
--          StockOrderOpening_Issuance.
-- Also fixes:
--   - OrderPlanningReport_SP: updates remaining 5 active TabSF branches
--   - StockReport_ProcessWise_SP: adds Qty>IssdQty guard & fixes Item1 (@Item2 -> @Item1)
-- Safe: Database-independent (no USE statement) and 100% idempotent (CREATE OR ALTER).
-- ============================================================================

-- 1. dbo.VItemSFStock
-- Remove obsolete no-op LEFT OUTER JOIN to VendRcvdDetail.Opening_RefID
CREATE OR ALTER VIEW [dbo].[VItemSFStock]
AS
SELECT dbo.VStockOrderOpening.ItemID,
       SUM(dbo.VStockOrderOpening.Qty - dbo.VStockOrderOpening.IssdQty) AS Qty,
       dbo.VStockOrderOpening.StoreName,
       dbo.VStockOrderOpening.ShelfNo,
       dbo.VStockOrderOpening.RackNo,
       dbo.VStockOrderOpening.Shelf_RefID,
       dbo.VStockOrderOpening.Store_RefID
FROM dbo.VStockOrderOpening
WHERE (dbo.VStockOrderOpening.Qty > dbo.VStockOrderOpening.IssdQty)
GROUP BY dbo.VStockOrderOpening.ItemID,
         dbo.VStockOrderOpening.StoreName,
         dbo.VStockOrderOpening.ShelfNo,
         dbo.VStockOrderOpening.RackNo,
         dbo.VStockOrderOpening.Shelf_RefID,
         dbo.VStockOrderOpening.Store_RefID;
GO

-- 2. dbo.VItemSFStock_Lot_Batch_Wise (BinWiseSemiFinishStockStatus.rpt / Print Location Wise Stock)
-- Remove obsolete INNER JOIN to VendRcvdDetail.Opening_RefID (was dropping Type=2 lot-transferred SF stock)
CREATE OR ALTER VIEW [dbo].[VItemSFStock_Lot_Batch_Wise]
AS
SELECT dbo.VStockOrderOpening.ItemID,
       SUM(dbo.VStockOrderOpening.Qty - dbo.VStockOrderOpening.IssdQty) AS Qty,
       dbo.VStockOrderOpening.StoreName,
       dbo.VStockOrderOpening.ShelfNo,
       dbo.VStockOrderOpening.RackNo,
       dbo.VStockOrderOpening.Shelf_RefID,
       dbo.VStockOrderOpening.Store_RefID,
       dbo.VStockOrderOpening.LotNo_Manual,
       dbo.VStockOrderOpening.BatchNo_Manual
FROM dbo.VStockOrderOpening
WHERE (dbo.VStockOrderOpening.Qty > dbo.VStockOrderOpening.IssdQty)
GROUP BY dbo.VStockOrderOpening.ItemID,
         dbo.VStockOrderOpening.StoreName,
         dbo.VStockOrderOpening.ShelfNo,
         dbo.VStockOrderOpening.RackNo,
         dbo.VStockOrderOpening.Shelf_RefID,
         dbo.VStockOrderOpening.Store_RefID,
         dbo.VStockOrderOpening.LotNo_Manual,
         dbo.VStockOrderOpening.BatchNo_Manual;
GO

-- 3. dbo.VItemSFStock_WIthProcessName (Items_SFStock_Detail.rpt / Print Semi Finish Stock)
-- Remove obsolete INNER JOIN to VendRcvdDetail.Opening_RefID (was dropping Type=2 lot-transferred SF stock)
CREATE OR ALTER VIEW [dbo].[VItemSFStock_WIthProcessName]
AS
SELECT dbo.VStockOrderOpening.ItemID,
       SUM(dbo.VStockOrderOpening.Qty - dbo.VStockOrderOpening.IssdQty) AS Qty,
       dbo.VStockOrderOpening.StoreName,
       dbo.VStockOrderOpening.ShelfNo,
       dbo.VStockOrderOpening.RackNo,
       dbo.VStockOrderOpening.Shelf_RefID,
       dbo.VStockOrderOpening.Store_RefID,
       dbo.VStockOrderOpening.Description
FROM dbo.VStockOrderOpening
WHERE (dbo.VStockOrderOpening.Qty > dbo.VStockOrderOpening.IssdQty)
GROUP BY dbo.VStockOrderOpening.ItemID,
         dbo.VStockOrderOpening.StoreName,
         dbo.VStockOrderOpening.ShelfNo,
         dbo.VStockOrderOpening.RackNo,
         dbo.VStockOrderOpening.Shelf_RefID,
         dbo.VStockOrderOpening.Store_RefID,
         dbo.VStockOrderOpening.Description;
GO

-- 4. dbo.VProductionOrderReport
-- Remove obsolete INNER JOIN to VendRcvdDetail.Opening_RefID in TSF derived table
CREATE OR ALTER VIEW [dbo].[VProductionOrderReport]
AS
SELECT        dbo.VrptOrders.OrderNo, dbo.VrptOrders.DT, dbo.VrptOrders.TradeTerms, dbo.VrptOrders.CustCode, dbo.VrptOrders.Country, dbo.VrptOrders.PartialShipment, 
                         dbo.VrptOrders.PaymentTerms, dbo.VrptOrders.TransShipment, dbo.VrptOrders.Packaging, dbo.VrptOrders.DeliveryDT, dbo.VrptOrders.BatchNo, 
                         dbo.VrptOrders.CompanyRefID, dbo.VrptOrders.StampDT, dbo.VrptOrders.Quality, dbo.VrptOrders.InternalRefNo, dbo.VrptOrders.OrderRcvdVia, dbo.VrptOrders.ID, 
                         dbo.VrptOrders.ItemCode, dbo.VrptOrders.Price, dbo.VrptOrders.Qty, dbo.VrptOrders.InvQty, dbo.VrptOrders.ItemName, dbo.VrptOrders.Description, 
                         dbo.VrptOrders.ItemID, dbo.VrptOrders.CompItemID, dbo.VrptOrders.Curr, dbo.VrptOrders.Unit, dbo.VrptOrders.Name, dbo.VrptOrders.Address, 
                         dbo.VrptOrders.CustomPrice, dbo.VrptOrders.CustomDescription, dbo.VrptOrders.ItemSize, dbo.VrptOrders.SizeUnit, dbo.VrptOrders.SteelType, dbo.VrptOrders.Gage, 
                         dbo.VrptOrders.ItemColor, dbo.VrptOrders.BarcodeNo, dbo.VrptOrders.PackingMode, dbo.VrptOrders.MasterCartonL, dbo.VrptOrders.MasterCartonW, 
                         dbo.VrptOrders.MasterCartonH, dbo.VrptOrders.SmallCartonL, dbo.VrptOrders.SmallCartonW, dbo.VrptOrders.SmallCartonH, dbo.VrptOrders.PolyBag, 
                         dbo.VrptOrders.SpecialInstructions, dbo.VrptOrders.StampInstructions, dbo.VrptOrders.PackingInstructions, dbo.VrptOrders.UnitItems, dbo.VrptOrders.CustomerColor, 
                         dbo.VrptOrders.ShippedQty, dbo.VrptOrders.ItemNameUrdu, dbo.VrptOrders.InHand, dbo.VrptOrders.SortNo, dbo.VrptOrders.MaxLotSize, dbo.VrptOrders.FinQuality, 
                         dbo.VrptOrders.Type, TabAdj.AdjQty, dbo.PTCNoForProductionOrder_F(dbo.VrptOrders.OrderNo, dbo.VrptOrders.CompItemID) AS PTC, 
                         dbo.ProcessesForProductionOrder_F(dbo.VrptOrders.OrderNo, dbo.VrptOrders.CompItemID) AS Processes, dbo.POQtyForProductionOrder_F(dbo.VrptOrders.OrderNo, 
                         dbo.VrptOrders.CompItemID) AS POQty, dbo.PONoForProductionOrder_F(dbo.VrptOrders.OrderNo, dbo.VrptOrders.CompItemID) AS PONos, 
                         dbo.VrptOrders.DeliveryDTItem, dbo.VrptOrders.StampsItem, dbo.VrptOrders.QualityItem, dbo.VrptOrders.OCR, dbo.VrptOrders.Remarks, TSF.SFQty, 
                         dbo.VrptOrders.GroupDescription, dbo.VrptOrders.DeliveryStatus
FROM            dbo.VrptOrders LEFT OUTER JOIN
                             (SELECT        OrderNo, ItemID, SUM(Qty) AS AdjQty
                                FROM            dbo.StockOrderAdjustments
                                GROUP BY OrderNo, ItemID) AS TabAdj ON dbo.VrptOrders.OrderNo = TabAdj.OrderNo AND dbo.VrptOrders.CompItemID = TabAdj.ItemID LEFT OUTER JOIN
                             (SELECT        dbo.VStockOrderOpening.ItemID, SUM(dbo.VStockOrderOpening.Qty - dbo.VStockOrderOpening.IssdQty) AS SFQty
                                FROM dbo.VStockOrderOpening
                                WHERE (dbo.VStockOrderOpening.Qty > dbo.VStockOrderOpening.IssdQty)
                                GROUP BY dbo.VStockOrderOpening.ItemID) AS TSF ON dbo.VrptOrders.CompItemID = TSF.ItemID
GO

-- 5. dbo.OrderPlanningReport_SP
-- Update remaining 5 active TabSF branches to query VStockOrderOpening directly (matching line 85)
CREATE OR ALTER PROCEDURE [dbo].[OrderPlanningReport_SP] (@OrderNo AS VARCHAR(255)=NULL,@FromItems AS BIT=0,@DTFrom AS DATETIME=NULL,@DTTo AS DATETIME=NULL,@CustCode AS VARCHAR(50)=NULL,@Country AS VARCHAR(50)=NULL,@NoDelivery AS BIT=0,@Both AS BIT=0,@ItemCode AS VARCHAR(4000)='0',@Urgent AS BIT=0,@GroupID AS INT=0,@templist_refid AS int=0,@OrdersList AS VARCHAR(4000)='') AS

BEGIN
SET ANSI_WARNINGS OFF

DECLARE @myTBL TABLE(ItemID VARCHAR(255),ItemName VARCHAR(1000),Qty INT,OrderNo VARCHAR(255),CompItemCode VARCHAR(1000),InHand INT,SFQty INT,ForgingStock INT,QtyToRcv INT,TotalOrdersQty INT,MinLevel INT,InProcessLotsQty INT,InProcessLotsQtyB4 INT,OpenPOQty INT,RMID INT,Description VARCHAR(255),RMID1 VARCHAR(255),ItemFrequency INT,ItemCode VARCHAR(255),OrderDT DATETIME,OrderDeliveryDT DATETIME,OrderFinishing VARCHAR(255),SpecialInstructions VARCHAR(1000),TotalCurrentOrderQty INT,InternalRefNo VARCHAR(255),ItemQuality VARCHAR(255),CustItemCode VARCHAR(255),CustCode VARCHAR(255),DeliveryDTItem DATETIME,DeliveryStatus INT,ItemSize VARCHAR(255),SizeUnit VARCHAR(255),ItemGroup VARCHAR(255),Remarks VARCHAR(255),CustomerHits INT,CustomerQty INT,AllHits INT,AllQty INT,InProcessLotsQtyStock INT,InProcessLotsQtyB4Stock INT,OpenPOQtyStock INT,Plan_Qty INT,Plan_PONO VARCHAR(50),Plan_Vendor VARCHAR(255),Plan_Process VARCHAR(255),Plan_TargetDT DATETIME,Plan_Rate REAL,AdjQty INT,DispatchedQty INT,TotalPlannedQty INT,QtyToPurchase INT)

IF @ItemCode<>'0'
		
	BEGIN
	CREATE TABLE #myTBL (ItemCode VARCHAR(50))
	DECLARE @myQuery AS VARCHAR(1000)
	SET @myQuery='INSERT INTO #myTBL(ItemCode) SELECT ItemID FROM Items WHERE ItemID IN(' + @ItemCode  +')'
	EXEC(@myQuery)
	INSERT INTO @myTBL 

	SELECT VItems.ItemID,VItems.ItemName,Qty,VFOrderItems.OrderNo,VFOrderItems.CompItemCode,VItems.InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,'' AS ItemCode,NULL AS OrderDT,NULL AS OrderDeliveryDT,'' AS FinQuality,'' AS Packaging,0,'' AS InternalRefNo,'' AS OrderFinishing,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty,ISNULL(Qty,0)-ISNULL(InProcessLotsQty,0)-ISNULL(InProcessLotsQtyB4,0) AS QtyToPurchase FROM VItems
		LEFT OUTER JOIN (SELECT VFOrderItems.CustCode,VFOrderItems.ItemCode,VFOrderItems.OrderNo,Qty,CompItemCode,ShippedQty,DeliveryDT,DeliveryStatus,Remarks FROM VFOrderItems INNER JOIN VUnshippedOrderList ON VFOrderItems.OrderNo=VUnshippedOrderList.OrderNo WHERE (Qty>ShippedQty)) VFOrderItems ON VItems.ItemID=VFOrderItems.CompItemCode
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		LEFT OUTER JOIN (SELECT ItemID,RMID,RMID1,Description,QtyInStock AS ForgingStock FROM VItemsRMComp WHERE EntryID IN(
			SELECT MAX(EntryID) FROM VItemsRMComp INNER JOIN (SELECT ItemID,MIN(QtyInStock) AS QtyInStock FROM VItemsRMComp INNER JOIN RMGroupIDsForForging ON GroupID=Group_ID GROUP BY ItemID) T1 
			ON VItemsRMComp.ItemID=T1.ItemID AND VItemsRMComp.QtyInStock=T1.QtyInStock  GROUP BY VItemsRMComp.ItemID) ) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID

		LEFT OUTER JOIN (SELECT ItemID,RM.RMID,SUM(QtyToRcv) AS QtyToRcv FROM VVendOrdersToRcv INNER JOIN RM ON RM.RMID1=VVendOrdersToRcv.RMID1 INNER JOIN ItemsRMComp ON RM.RMID=ItemsRMComp.RMID GROUP BY RM.RMID,ItemID) TabPO
			ON VFOrderItems.CompItemCode=TabPO.ItemID AND TabForgingStock.RMID=TabPO.RMID
		LEFT OUTER JOIN
			(SELECT ItemCode,SUM(QtyB4) AS InProcessLotsQtyB4,SUM(Qty) AS InProcessLotsQty FROM 
			(SELECT VVendIssdDetail.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode					UNION ALL
			SELECT VVendRcvdDetail_Simple.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode) Tab1 GROUP BY ItemCode) TabLots ON VFOrderItems.CompItemCode=TabLots.ItemCode
		LEFT OUTER JOIN (SELECT ItemCode,SUM(CASE WHEN IssQty-RcvdQty>0 THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQty FROM VendIssdDetail WHERE ISNULL(LotNo,'')='' OR LotNo='0' GROUP BY ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode
		LEFT OUTER  JOIN (SELECT CompItemCode,SUM(Qty-ShippedQty) AS TotalOrdersQty FROM VFOrderItems WHERE OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode HAVING SUM(Qty-ShippedQty)>0) TabAllOrders ON VFOrderItems.CompItemCode=TabAllOrders.CompItemCode
		

	INNER JOIN #myTBL myTBL ON VFOrderItems.CompItemCode=myTBL.ItemCode
	
	ORDER BY VItems.ItemID

	END
ELSE IF @FromItems=0

	BEGIN
	DECLARE @ExcludeReWorkLots BIT = 0;
	IF EXISTS (
		SELECT 1 FROM dbo.GeneralData
		WHERE DataName = 'OrderPlanningReport_ExcludeReWorkLots'
		  AND LOWER(LTRIM(RTRIM(ISNULL(DataValue, '')))) IN ('true', '1', 'yes')
	)
		SET @ExcludeReWorkLots = 1;

	CREATE TABLE #Orders(OrderNo VARCHAR(50))
	IF (ISNULL(@OrdersList,'')<>'')
		BEGIN
			DECLARE @SQLQry VARCHAR(4000)
			SET @SQLQry='INSERT INTO #Orders(OrderNo) SELECT OrderNo FROM FCustomerOrders WHERE OrderNo IN(' + @OrdersList +')'
			EXEC(@SQLQry)
		END
	ELSE
		INSERT INTO #Orders(OrderNo) VALUES(@OrderNo)

	DECLARE @OrderDT AS DATETIME,@MyCustCode AS VARCHAR(50)
	SELECT @OrderDT=DT FROM FCustomerOrders WHERE OrderNo=@OrderNo
	
	/*IF MONTH(@OrderDT)<7 
		BEGIN
			SET @DTFrom='7/1/' + CAST(YEAR(@OrderDT)-1 AS VARCHAR)
			SET @DTTo='6/30/' + CAST(YEAR(@OrderDT) AS VARCHAR)
		END
	ELSE
		BEGIN
			SET @DTFrom='7/1/' + CAST(YEAR(@OrderDT) AS VARCHAR)
			SET @DTTo='6/30/' + CAST(YEAR(@OrderDT)+1 AS VARCHAR)
		END*/
	/*SET @DTFrom='1/1/' + CAST(YEAR(@OrderDT) AS VARCHAR)
	SET @DTTo='12/31/' + CAST(YEAR(@OrderDT) AS VARCHAR)*/
	SET @DTFrom=DATEADD(m,-12,@OrderDT)
	SET @DTTo=@OrderDT
	DECLARE @HistoryDTFrom AS DATETIME,@HistoryDTTo AS DATETIME
	SET @HistoryDTFrom=CAST('1/1/'+CAST(YEAR(@OrderDT)-1 AS VARCHAR(4)) AS DATETIME)
	SET @HistoryDTTo=CAST('12/31/'+CAST(YEAR(@OrderDT)-1 AS VARCHAR(4)) AS DATETIME)
	
	INSERT INTO @myTBL 
	SELECT VFOrderItems.ItemID,VFOrderItems.ItemName,VFOrderItems.Qty,VFOrderItems.OrderNo,VFOrderItems.CompItemCode, VFOrderItems.InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,ItemFrequency,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,VFOrderItems.DeliveryDT,DeliveryStatus,VFOrderItems.ItemSize,VFOrderItems.SizeUnit,ItemGroup,Remarks,CustomerHits,CustomerQty,AllHits,AllQty,InProcessLotsQtyStock,InProcessLotsQtyB4Stock,OpenPOQtyStock,TPlan.Qty,TPlan.PONo,TPlan.VenderName,TPlan.Description,TPlan.DeliveryDT,TPlan.Rate,TAdj.AdjQty,DispatchedQty,TotalPlannedQty,ISNULL(VFOrderItems.Qty,0)-ISNULL(TabLots.InProcessLotsQty,0)-ISNULL(TabLots.InProcessLotsQtyB4,0)-ISNULL(TDis.DispatchedQty,0)-ISNULL(TabLots.ReWorkInProcessQty,0) AS QtyToPurchase FROM VrptOrders_ForProduction AS VFOrderItems
		LEFT OUTER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		--LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		--LEFT OUTER JOIN (SELECT ItemID,MIN(QtyInStock) AS ForgingStock FROM VRM INNER JOIN ItemsRMComp ON ItemsRMComp.RMID=VRM.RMID GROUP BY ItemID) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RMID,RMID1,Description,QtyInStock AS ForgingStock FROM VItemsRMComp WHERE EntryID IN(
		SELECT MAX(EntryID) FROM VItemsRMComp INNER JOIN (SELECT ItemID,MIN(QtyInStock) AS QtyInStock FROM VItemsRMComp WHERE GroupID IN(SELECT Group_ID FROM RMGroupIDsForForging) GROUP BY ItemID) T1 
		ON VItemsRMComp.ItemID=T1.ItemID AND VItemsRMComp.QtyInStock=T1.QtyInStock  GROUP BY VItemsRMComp.ItemID) ) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RM.RMID,SUM(QtyToRcv) AS QtyToRcv FROM VVendOrdersToRcv INNER JOIN RM ON RM.RMID1=VVendOrdersToRcv.RMID1 INNER JOIN ItemsRMComp ON RM.RMID=ItemsRMComp.RMID GROUP BY RM.RMID,ItemID) TabPO
		ON VFOrderItems.CompItemCode=TabPO.ItemID AND TabForgingStock.RMID=TabPO.RMID
		LEFT OUTER JOIN
		(SELECT OrderNo,ItemCode
				
				--,SUM(CASE WHEN OrderNo=@OrderNo THEN QtyB4 ELSE 0 END) AS InProcessLotsQtyB4
				,SUM(QtyB4) AS InProcessLotsQtyB4
				,SUM(CASE WHEN CustCode NOT IN('Stock','PHF') THEN 0 ELSE QtyB4 END) AS InProcessLotsQtyB4Stock
				
				--,SUM(CASE WHEN OrderNo=@OrderNo THEN Qty ELSE 0 END) AS InProcessLotsQty
				,SUM(Qty) AS InProcessLotsQty
				,SUM(CASE WHEN CustCode NOT IN('Stock','PHF') THEN 0 ELSE Qty END) AS InProcessLotsQtyStock

				,SUM(ReWorkQtyInProc) AS ReWorkInProcessQty

				
FROM 
		(SELECT CustCode,VVendIssdDetail.ItemCode,VVendIssdDetail.OrderNo,SUM(CASE WHEN (@ExcludeReWorkLots = 0 OR ISNULL(VVendIssdDetail.ReWorkLot, 0) = 0) AND SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN (@ExcludeReWorkLots = 0 OR ISNULL(VVendIssdDetail.ReWorkLot, 0) = 0) AND SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty,SUM(CASE WHEN @ExcludeReWorkLots = 1 AND ISNULL(VVendIssdDetail.ReWorkLot, 0) <> 0 THEN IssQty-RcvdQty ELSE 0 END) AS ReWorkQtyInProc FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode,CustCode,VVendIssdDetail.OrderNo
					UNION ALL
		SELECT CustCode,VVendRcvdDetail_Simple.ItemCode,VVendRcvdDetail_Simple.OrderNo,SUM(CASE WHEN (@ExcludeReWorkLots = 0 OR ISNULL(VVendRcvdDetail_Simple.ReWorkLot, 0) = 0) AND SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN (@ExcludeReWorkLots = 0 OR ISNULL(VVendRcvdDetail_Simple.ReWorkLot, 0) = 0) AND SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty,SUM(CASE WHEN @ExcludeReWorkLots = 1 AND ISNULL(VVendRcvdDetail_Simple.ReWorkLot, 0) <> 0 THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS ReWorkQtyInProc FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode,CustCode,VVendRcvdDetail_Simple.OrderNo) Tab1 GROUP BY OrderNo,ItemCode) TabLots ON VFOrderItems.OrderNo=TabLots.OrderNo AND VFOrderItems.CompItemCode=TabLots.ItemCode

		--LEFT OUTER JOIN (SELECT ItemCode,SUM(CASE WHEN IssQty-RcvdQty>0 AND CustCode NOT IN('Stock','PHF') THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQty,SUM(CASE WHEN IssQty-RcvdQty>0 AND CustCode IN('Stock','PHF') THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQtyStock FROM VendIssdDetail INNER JOIN FCustomerOrders ON FCustomerOrders.OrderNo=VendIssdDetail.OrderNo WHERE ISNULL(LotNo,'')='' OR LotNo='0' GROUP BY ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode
		LEFT OUTER JOIN (SELECT OrderNo,ItemCode,SUM(CASE WHEN OrderNo NOT IN('Stock-Order','Stock-OrderIss') THEN Qty ELSE 0 END) AS OpenPOQty
										,SUM(CASE WHEN OrderNo IN('Stock-Order','Stock-OrderIss') THEN Qty ELSE 0 END) AS OpenPOQtyStock
						FROM VItemOpenPOs GROUP BY OrderNo,ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode AND VFOrderITems.OrderNo=TabOpenPO.OrderNo

		LEFT OUTER JOIN (SELECT CompItemCode,SUM(Qty-ShippedQty) AS TotalOrdersQty FROM VFOrderItems WHERE OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode HAVING SUM(Qty-ShippedQty)>0) TabAllOrders ON VFOrderItems.CompItemCode=TabAllOrders.CompItemCode
		LEFT OUTER JOIN (SELECT CompItemCode,COUNT(CompItemCode) ItemFrequency FROM FOrderItems INNER JOIN FCustomerOrders ON FCustomerOrders.OrderNo=FOrderItems.OrderNo WHERE FCustomerOrders.OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND DT BETWEEN @DTFrom AND @DTTo GROUP BY FOrderItems.CompItemCode) TFrequency ON VFOrderItems.CompItemCode=TFrequency.CompItemCode
		LEFT OUTER JOIN(SELECT CompItemCode,COUNT(CompitemCode) CustomerHits,SUM(Qty) AS CustomerQty FROM FOrderItems INNER JOIN FCustomerOrders ON FCustomerORders.OrderNo=FOrderItems.OrderNo WHERE CustCode=@MyCustCode GROUP BY CompItemCode) TCustomerHits ON VFOrderItems.CompItemCode=TCustomerHits.CompItemCode
		LEFT OUTER JOIN(SELECT CompItemCode,COUNT(CompitemCode) AllHits,SUM(Qty) AS AllQty FROM FOrderItems INNER JOIN FCustomerOrders ON FCustomerORders.OrderNo=FOrderItems.OrderNo 
			--WHERE DT BETWEEN @HistoryDTFrom AND @HistoryDTTo AND
			WHERE
			CustCode NOT IN('Stock','PHF','SAL') GROUP BY CompItemCode) TAllHits ON VFOrderItems.CompItemCode=TAllHits.CompItemCode
		LEFT OUTER JOIN (SELECT OrderNo AS TOrderNo,SUM(Qty) AS TotalCurrentOrderQty FROM FOrderItems GROUP BY OrderNo) TCurrentOrder ON VFOrderItems.OrderNo=TCurrentOrder.TOrderNo
		--LEFT OUTER JOIN(SELECT ItemID,SUM(NetQty) AS NetQty FROM VItemsWithShelfWiseStock GROUP BY ItemID) TFinishedStock ON Items.ItemID=TFinishedStock.ItemID
		LEFT JOIN (SELECT OrderNo,ItemID,VendID1,Qty,Description,Rate,DeliveryDT,'' AS PONo,VenderName  FROM VOrderPlanningDetails) TPlan ON VFOrderItems.OrderNo=TPlan.OrderNo AND VFOrderItems.CompItemCode=TPlan.ItemID
		LEFT JOIN (SELECT OrderNo,ItemID,SUM(Qty) AS AdjQty FROM StockOrderAdjustments GROUP BY OrderNo,ItemID) TAdj ON VFOrderItems.OrderNo=TAdj.OrderNo AND VFOrderItems.CompItemCode=TAdj.ItemID
		LEFT JOIN (SELECT OrderNo,ItemCode,SUM(DispatchListDetail_VRD.Qty) AS DispatchedQty FROM DispatchListDetail_VRD INNER JOIN VendRcvdDetail ON DispatchListDetail_VRD.VRD_RefID=VendRcvdDetail.EntryID GROUP BY OrderNo,ItemCode) TDis ON VFOrderItems.OrderNo=TDis.OrderNo AND VFOrderItems.CompItemCode=TDis.ItemCode
		LEFT JOIN (SELECT OrderNo,ItemID,SUM(Qty) AS TotalPlannedQty FROM OrderPlanningDetails GROUP BY OrderNo,ItemID) TPlanSummary ON VFOrderItems.OrderNo=TPlanSummary.OrderNo AND VFOrderItems.CompItemCode=TPlanSummary.ItemID
		INNER JOIN #Orders ON VFOrderItems.OrderNo=#Orders.OrderNo  COLLATE SQL_Latin1_General_CP1_CI_AS
	--WHERE VFOrderItems.OrderNo=@OrderNo
	AND (VFOrderItems.Qty>ISNULL(ShippedQty,0))
	END

ELSE IF @Urgent=1

	INSERT INTO @myTBL 
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty,ISNULL(Qty,0)-ISNULL(InProcessLotsQty,0)-ISNULL(InProcessLotsQtyB4,0) AS QtyToPurchase     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		--LEFT OUTER JOIN (SELECT ItemID,MIN(QtyInStock) AS ForgingStock FROM VRM INNER JOIN ItemsRMComp ON ItemsRMComp.RMID=VRM.RMID GROUP BY ItemID) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RMID,RMID1,Description,QtyInStock AS ForgingStock FROM VItemsRMComp WHERE EntryID IN(
		SELECT MAX(EntryID) FROM VItemsRMComp INNER JOIN (SELECT ItemID,MIN(QtyInStock) AS QtyInStock FROM VItemsRMComp WHERE GroupID IN(SELECT Group_ID FROM RMGroupIDsForForging) GROUP BY ItemID) T1 
		ON VItemsRMComp.ItemID=T1.ItemID AND VItemsRMComp.QtyInStock=T1.QtyInStock  GROUP BY VItemsRMComp.ItemID) ) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RM.RMID,SUM(QtyToRcv) AS QtyToRcv FROM VVendOrdersToRcv INNER JOIN RM ON RM.RMID1=VVendOrdersToRcv.RMID1 INNER JOIN ItemsRMComp ON RM.RMID=ItemsRMComp.RMID GROUP BY RM.RMID,ItemID) TabPO
		ON VFOrderItems.CompItemCode=TabPO.ItemID AND TabForgingStock.RMID=TabPO.RMID
		LEFT OUTER JOIN
		(SELECT ItemCode,SUM(QtyB4) AS InProcessLotsQtyB4,SUM(Qty) AS InProcessLotsQty FROM 
		(SELECT VVendIssdDetail.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode
					UNION ALL
		SELECT VVendRcvdDetail_Simple.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode) Tab1 GROUP BY ItemCode) TabLots ON VFOrderItems.CompItemCode=TabLots.ItemCode
		LEFT OUTER JOIN (SELECT ItemCode,SUM(CASE WHEN IssQty-RcvdQty>0 THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQty FROM VendIssdDetail WHERE ISNULL(LotNo,'')='' OR LotNo='0' GROUP BY ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode
		INNER JOIN (SELECT CompItemCode,SUM(Qty-ShippedQty) AS TotalOrdersQty FROM VFOrderItems WHERE OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode HAVING SUM(Qty-ShippedQty)>0) TabAllOrders ON VFOrderItems.CompItemCode=TabAllOrders.CompItemCode
		LEFT OUTER JOIN (SELECT OrderNo AS TOrderNo,SUM(Qty) AS TotalCurrentOrderQty FROM FOrderItems GROUP BY OrderNo) TCurrentOrder ON VFOrderItems.OrderNo=TCurrentOrder.TOrderNo
		--LEFT OUTER JOIN(SELECT ItemID,SUM(NetQty) AS NetQty FROM VItemsWithShelfWiseStock GROUP BY ItemID) TFinishedStock ON Items.ItemID=TFinishedStock.ItemID
	WHERE (DeliveryStatus=2 OR Remarks<>'')
	AND (CustCode=@CustCode OR @CustCode IS NULL) AND (Country=@Country OR @Country IS NULL) 
	AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList)  AND (Qty>ShippedQty)
	AND (Items.GroupID=@GroupID OR @GroupID=0)
	ORDER BY Items.ItemID

ELSE IF @Both=1 
	INSERT INTO @myTBL 	
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty,ISNULL(Qty,0)-ISNULL(InProcessLotsQty,0)-ISNULL(InProcessLotsQtyB4,0) AS QtyToPurchase    FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		--LEFT OUTER JOIN (SELECT ItemID,MIN(QtyInStock) AS ForgingStock FROM VRM INNER JOIN ItemsRMComp ON ItemsRMComp.RMID=VRM.RMID GROUP BY ItemID) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RMID,RMID1,Description,QtyInStock AS ForgingStock FROM VItemsRMComp WHERE EntryID IN(
		SELECT MAX(EntryID) FROM VItemsRMComp INNER JOIN (SELECT ItemID,MIN(QtyInStock) AS QtyInStock FROM VItemsRMComp WHERE GroupID IN(SELECT Group_ID FROM RMGroupIDsForForging) GROUP BY ItemID) T1 
		ON VItemsRMComp.ItemID=T1.ItemID AND VItemsRMComp.QtyInStock=T1.QtyInStock  GROUP BY VItemsRMComp.ItemID) ) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RM.RMID,SUM(QtyToRcv) AS QtyToRcv FROM VVendOrdersToRcv INNER JOIN RM ON RM.RMID1=VVendOrdersToRcv.RMID1 INNER JOIN ItemsRMComp ON RM.RMID=ItemsRMComp.RMID GROUP BY RM.RMID,ItemID) TabPO
		ON VFOrderItems.CompItemCode=TabPO.ItemID AND TabForgingStock.RMID=TabPO.RMID
		LEFT OUTER JOIN
		(SELECT ItemCode,SUM(QtyB4) AS InProcessLotsQtyB4,SUM(Qty) AS InProcessLotsQty FROM 
		(SELECT VVendIssdDetail.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode
					UNION ALL
		SELECT VVendRcvdDetail_Simple.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode) Tab1 GROUP BY ItemCode) TabLots ON VFOrderItems.CompItemCode=TabLots.ItemCode
		LEFT OUTER JOIN (SELECT ItemCode,SUM(CASE WHEN IssQty-RcvdQty>0 THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQty FROM VendIssdDetail WHERE ISNULL(LotNo,'')='' OR LotNo='0' GROUP BY ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode
		INNER JOIN (SELECT CompItemCode,SUM(Qty-ShippedQty) AS TotalOrdersQty FROM VFOrderItems WHERE OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode HAVING SUM(Qty-ShippedQty)>0) TabAllOrders ON VFOrderItems.CompItemCode=TabAllOrders.CompItemCode
		LEFT OUTER JOIN (SELECT OrderNo AS TOrderNo,SUM(Qty) AS TotalCurrentOrderQty FROM FOrderItems GROUP BY OrderNo) TCurrentOrder ON VFOrderItems.OrderNo=TCurrentOrder.TOrderNo
		--LEFT OUTER JOIN(SELECT ItemID,SUM(NetQty) AS NetQty FROM VItemsWithShelfWiseStock GROUP BY ItemID) TFinishedStock ON Items.ItemID=TFinishedStock.ItemID

	WHERE (VFOrderItems.DeliveryDT BETWEEN @DTFrom AND @DTTo OR DeliveryStatus=0)
	AND (CustCode=@CustCode OR @CustCode IS NULL) AND (Country=@Country OR @Country IS NULL)
	AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList)   AND (Qty>ShippedQty)
	AND (Items.GroupID=@GroupID OR @GroupID=0)
	ORDER BY Items.ItemID

ELSE IF @NoDelivery=1
	INSERT INTO @myTBL 
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode, InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty,ISNULL(Qty,0)-ISNULL(InProcessLotsQty,0)-ISNULL(InProcessLotsQtyB4,0) AS QtyToPurchase     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		--LEFT OUTER JOIN (SELECT ItemID,MIN(QtyInStock) AS ForgingStock FROM VRM INNER JOIN ItemsRMComp ON ItemsRMComp.RMID=VRM.RMID GROUP BY ItemID) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RMID,RMID1,Description,QtyInStock AS ForgingStock FROM VItemsRMComp WHERE EntryID IN(
		SELECT MAX(EntryID) FROM VItemsRMComp INNER JOIN (SELECT ItemID,MIN(QtyInStock) AS QtyInStock FROM VItemsRMComp WHERE GroupID IN(SELECT Group_ID FROM RMGroupIDsForForging) GROUP BY ItemID) T1 
		ON VItemsRMComp.ItemID=T1.ItemID AND VItemsRMComp.QtyInStock=T1.QtyInStock  GROUP BY VItemsRMComp.ItemID) ) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RM.RMID,SUM(QtyToRcv) AS QtyToRcv FROM VVendOrdersToRcv INNER JOIN RM ON RM.RMID1=VVendOrdersToRcv.RMID1 INNER JOIN ItemsRMComp ON RM.RMID=ItemsRMComp.RMID GROUP BY RM.RMID,ItemID) TabPO
		ON VFOrderItems.CompItemCode=TabPO.ItemID AND TabForgingStock.RMID=TabPO.RMID
		LEFT OUTER JOIN
		(SELECT ItemCode,SUM(QtyB4) AS InProcessLotsQtyB4,SUM(Qty) AS InProcessLotsQty FROM 
		(SELECT VVendIssdDetail.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode
					UNION ALL
		SELECT VVendRcvdDetail_Simple.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode) Tab1 GROUP BY ItemCode) TabLots ON VFOrderItems.CompItemCode=TabLots.ItemCode
		LEFT OUTER JOIN (SELECT ItemCode,SUM(CASE WHEN IssQty-RcvdQty>0 THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQty FROM VendIssdDetail WHERE ISNULL(LotNo,'')='' OR LotNo='0' GROUP BY ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode
		INNER JOIN (SELECT CompItemCode,SUM(Qty-ShippedQty) AS TotalOrdersQty FROM VFOrderItems WHERE OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode HAVING SUM(Qty-ShippedQty)>0) TabAllOrders ON VFOrderItems.CompItemCode=TabAllOrders.CompItemCode
		LEFT OUTER JOIN (SELECT OrderNo AS TOrderNo,SUM(Qty) AS TotalCurrentOrderQty FROM FOrderItems GROUP BY OrderNo) TCurrentOrder ON VFOrderItems.OrderNo=TCurrentOrder.TOrderNo
		--LEFT OUTER JOIN(SELECT ItemID,SUM(NetQty) AS NetQty FROM VItemsWithShelfWiseStock GROUP BY ItemID) TFinishedStock ON Items.ItemID=TFinishedStock.ItemID
	WHERE DeliveryStatus=0
	AND (CustCode=@CustCode OR @CustCode IS NULL) AND (Country=@Country OR @Country IS NULL) 
	AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList)  AND (Qty>ShippedQty)
	AND (Items.GroupID=@GroupID OR @GroupID=0)
	ORDER BY Items.ItemID
ELSE
	INSERT INTO @myTBL 
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty,ISNULL(Qty,0)-ISNULL(InProcessLotsQty,0)-ISNULL(InProcessLotsQtyB4,0) AS QtyToPurchase     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
		--LEFT OUTER JOIN (SELECT ItemID,MIN(QtyInStock) AS ForgingStock FROM VRM INNER JOIN ItemsRMComp ON ItemsRMComp.RMID=VRM.RMID GROUP BY ItemID) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RMID,RMID1,Description,QtyInStock AS ForgingStock FROM VItemsRMComp WHERE EntryID IN(
		SELECT MAX(EntryID) FROM VItemsRMComp INNER JOIN (SELECT ItemID,MIN(QtyInStock) AS QtyInStock FROM VItemsRMComp WHERE GroupID IN(SELECT Group_ID FROM RMGroupIDsForForging) GROUP BY ItemID) T1 
		ON VItemsRMComp.ItemID=T1.ItemID AND VItemsRMComp.QtyInStock=T1.QtyInStock  GROUP BY VItemsRMComp.ItemID) ) TabForgingStock ON VFOrderItems.CompItemCode=TabForgingStock.ItemID
		LEFT OUTER JOIN (SELECT ItemID,RM.RMID,SUM(QtyToRcv) AS QtyToRcv FROM VVendOrdersToRcv INNER JOIN RM ON RM.RMID1=VVendOrdersToRcv.RMID1 INNER JOIN ItemsRMComp ON RM.RMID=ItemsRMComp.RMID GROUP BY RM.RMID,ItemID) TabPO
		ON VFOrderItems.CompItemCode=TabPO.ItemID AND TabForgingStock.RMID=TabPO.RMID
		LEFT OUTER JOIN
(SELECT ItemCode,SUM(QtyB4) AS InProcessLotsQtyB4,SUM(Qty) AS InProcessLotsQty FROM 
		(SELECT VVendIssdDetail.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode
					UNION ALL
		SELECT VVendRcvdDetail_Simple.ItemCode,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode) Tab1 GROUP BY ItemCode) TabLots ON VFOrderItems.CompItemCode=TabLots.ItemCode
		LEFT OUTER JOIN (SELECT ItemCode,SUM(CASE WHEN IssQty-RcvdQty>0 THEN IssQty-RcvdQty ELSE 0 END) AS OpenPOQty FROM VendIssdDetail WHERE ISNULL(LotNo,'')='' OR LotNo='0' GROUP BY ItemCode) TabOpenPO ON VFOrderItems.CompItemCode=TabOpenPO.ItemCode
		INNER JOIN (SELECT CompItemCode,SUM(Qty-ShippedQty) AS TotalOrdersQty FROM VFOrderItems WHERE OrderNo NOT IN('Stock-Order','Stock-OrderIss') AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode HAVING SUM(Qty-ShippedQty)>0) TabAllOrders ON VFOrderItems.CompItemCode=TabAllOrders.CompItemCode
		LEFT OUTER JOIN (SELECT OrderNo AS TOrderNo,SUM(Qty) AS TotalCurrentOrderQty FROM FOrderItems GROUP BY OrderNo) TCurrentOrder ON VFOrderItems.OrderNo=TCurrentOrder.TOrderNo
		--LEFT OUTER JOIN(SELECT ItemID,SUM(NetQty) AS NetQty FROM VItemsWithShelfWiseStock GROUP BY ItemID) TFinishedStock ON Items.ItemID=TFinishedStock.ItemID
	WHERE (VFOrderItems.DeliveryDT BETWEEN @DTFrom AND @DTTo)
	AND (CustCode=@CustCode OR @CustCode IS NULL) AND (Country=@Country OR @Country IS NULL)
	AND OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) AND (Qty>ShippedQty)
	AND (Items.GroupID=@GroupID OR @GroupID=0)
	ORDER BY Items.ItemID

--SELECT myTBL.*,T1.RMID,T1.Description,RMID1 FROM @myTBL myTBL LEFT OUTER JOIN (SELECT * FROM VItemsRMComp WHERE GroupID IN(SELECT Group_ID FROM RMGroupIDsForForging)) T1 ON myTBL.CompItemCode=T1.ItemID
SELECT myTBL.* FROM @myTBL myTBL

SET ANSI_WARNINGS ON
END
GO

-- 6. dbo.PlanningReport_SP
-- Remove obsolete INNER JOIN to VendRcvdDetail.Opening_RefID
CREATE OR ALTER PROCEDURE [dbo].[PlanningReport_SP](@DTFrom DATETIME,@DTTo DATETIME,@CustCode VARCHAR(4000)='',@ItemGroups VARCHAR(4000)='')
AS
BEGIN

SET @DTFrom=CAST(CONVERT(VARCHAR(50),@DTFrom,6) AS DATETIME)
SET @DTTo=CAST(CONVERT(VARCHAR(50),@DTTo,6) AS DATETIME)

CREATE TABLE #Customers(CustCode VARCHAR(50))
CREATE TABLE #ItemGroups(GroupID INT,GroupName VARCHAR(255))
DECLARE @myQuery AS VARCHAR(1000)
IF @CustCode=''
	SET @myQuery='INSERT INTO #Customers(CustCode) SELECT CustCode FROM ForeignCustomers'
ELSE
	SET @myQuery='INSERT INTO #Customers(CustCode) SELECT CustCode FROM ForeignCustomers WHERE CustCode IN(' + @CustCode +')'	
	
EXEC(@myQuery)

IF @ItemGroups=''
	SET @myQuery='INSERT INTO #ItemGroups(GroupID,GroupName) SELECT ID,Description FROM ItemGroups'
ELSE
	SET @myQuery='INSERT INTO #ItemGroups(GroupID,GroupName) SELECT ID,Description FROM ItemGroups WHERE ID IN(' + @ItemGroups + ')'

EXEC(@myQuery)

CREATE TABLE #myTBL(ItemCode VARCHAR(255),Hits INT,OrderQty INT,BalanceQty INT,RunningQty INT,POQty INT,ForgingQty INT,StockQty INT,SFStockQty INT,MinQty INT,ROLvlQty INT,MaxQty INT,Remarks VARCHAR(50),ToOrderQty INT,AvgQty INT)



INSERT INTO #myTBL(ItemCode,Hits,OrderQty)
	SELECT Items.ItemID,Hits,Qty FROM Items
	INNER JOIN #ItemGroups ON Items.GroupID=#ItemGroups.GroupID
	
	LEFT OUTER JOIN(SELECT CompItemCode,COUNT(CompItemCode) AS Hits,SUM(Qty) AS Qty FROM FOrderItems
						INNER JOIN FCustomerOrders ON FCustomerOrders.OrderNo=FOrderItems.OrderNo 
						WHERE FCustomerOrders.DT BETWEEN @DTFrom AND @DTTo AND FCustomerOrders.CustCode<>'Stock' AND FCustomerOrders.OrderNo IN(SELECT OrderNo FROM VUnshippedOrderList) GROUP BY CompItemCode) T1 ON Items.ItemID=T1.CompItemCode
		
		
		


UPDATE #myTBL SET BalanceQty=TBal.BalanceQty FROM #myTBL INNER JOIN
	(SELECT CompItemCode,SUM(Qty-ShippedQty) AS BalanceQty FROM VFOrderItemswithShippedQty WHERE Qty-ShippedQty>0 AND CustCode<>'Stock'
			GROUP BY CompItemCode) TBal ON #myTBL.ItemCode=TBal.CompItemCode

UPDATE #myTBL SET RunningQty=TRunning.Qty FROM #myTBL INNER JOIN
	(SELECT ItemCode,SUM(Qty) AS Qty FROM VRunningLots_Simple GROUP BY ItemCode) TRunning ON #myTBL.ItemCode=TRunning.ItemCode

UPDATE #myTBL SET POQty=TOpen.Qty FROM #myTBL INNER JOIN
	(SELECT ItemCode,SUM(Qty) AS Qty FROM VItemOpenPOs GROUP BY ItemCode) TOpen ON #myTBL.ItemCode=TOpen.ItemCode

UPDATE #myTBL SET SFStockQty=TStock.Qty FROM #myTBL INNER JOIN
	(SELECT VStockOrderOpening.ItemID,SUM(Qty-IssdQty) AS Qty FROM VStockOrderOpening
		WHERE Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TStock ON #myTBL.ItemCode=TStock.ItemID

UPDATE #myTBL SET StockQty=TStock.Qty FROM #myTBL INNER JOIN
	(SELECT ItemID,SUM(NetQty) AS Qty FROM VItemsWithShelfWiseStock WHERE NetQty>0 GROUP BY ItemID) TStock ON #myTBL.ItemCode=TStock.ItemID

UPDATE #myTBL SET AvgQty=OrderQty/Hits

UPDATE #myTBL SET MinQty=CASE WHEN Hits>3 THEN AvgQty*2 ELSE AvgQty END
UPDATE #myTBL SET ROLvlQty=MinQty*1.2
UPDATE #myTBL SET MaxQty=CASE WHEN Hits=1 THEN MinQty*1.2 ELSE MinQty*2 END

--UPDATE #myTBL SET ToOrderQty=ISNULL(BalanceQty,0)-ISNULL(RunningQty,0)-ISNULL(POQty,0)-ISNULL(ForgingQty,0)-ISNULL(StockQty,0)+ISNULL(MinQty,0)
UPDATE #myTBL SET ToOrderQty=ISNULL(MinQty,0)+ISNULL(BalanceQty,0)-ISNULL(RunningQty,0)-ISNULL(POQty,0)-ISNULL(ForgingQty,0)-ISNULL(StockQty,0)

SELECT #myTBL.*,Items.ItemName,Items.GroupID,#ItemGroups.GroupName FROM #myTBL 
	INNER JOIN Items ON #myTBL.ItemCode=Items.ItemID
	INNER JOIN #ItemGroups ON Items.GroupID=#ItemGroups.GroupID
	WHERE Hits>0

END
GO

-- 7. dbo.PreparePlanningReport_SP
-- Remove obsolete INNER JOIN to VendRcvdDetail.Opening_RefID
CREATE OR ALTER PROCEDURE [dbo].[PreparePlanningReport_SP] (@OrderNo VARCHAR(255)='0',@R1 AS BIT=1,@ItemCodes AS VARCHAR(8000)='0') AS

SET ANSI_WARNINGS OFF

DECLARE @FactoryMakerID AS INT
SET @FactoryMakerID=CAST(dbo.GetGeneralDataValue_F('FactoryMaker') AS INT)

DECLARE @myItems TABLE(ItemID VARCHAR(50))
IF @ItemCodes<>'0'
		
	BEGIN
		CREATE TABLE #myTBL (ItemCode VARCHAR(50))
		DECLARE @myQuery AS VARCHAR(1000)
		SET @myQuery='INSERT INTO #myTBL(ItemCode) SELECT DISTINCT CompItemCode FROM VFOrderItems ' + @ItemCodes --SELECT ItemID FROM Items WHERE ItemID IN(' + @ItemCodes  +')'
		EXEC(@myQuery)
		INSERT INTO @myItems(ItemID) SELECT DISTINCT ItemCode FROM #myTBL
	END
	
ELSE
	INSERT INTO @myItems(ItemID) SELECT DISTINCT CompItemCode FROM FOrderItems WHERE OrderNo=@OrderNo

-----Customer Orders
DELETE FROM CustomerOrders_ForR1 WHERE ForOrderNo=@OrderNo
INSERT INTO CustomerOrders_ForR1(OrderNo,ItemID,Qty,Remarks,DeliveryStatus,ForOrderNo,DT) 
	SELECT VUnshippedOrderList.OrderNo,CompItemCode,Qty-ShippedQty,Remarks,DeliveryStatus,@OrderNo,DT FROM VFOrderItemsWithShippedQty INNER JOIN VUnshippedOrderList ON VFOrderItemsWithShippedQty.OrderNo=VUnshippedOrderList.OrderNo
	WHERE Qty>ShippedQty AND CompItemCode IN(SELECT ItemID FROM @myItems)

IF @R1=1
	BEGIN
	-----Running Lots
	DELETE FROM RunningLots_ForR1 WHERE ForOrderNo=@OrderNo

	INSERT INTO RunningLots_ForR1(ItemID,LotNo,Description,OrderNo,Qty,ProcessID,ForOrderNo,Bold,Italic)
		SELECT DISTINCT ItemCode,LotNo,Description,OrderNo,Qty,ProcessID,@OrderNo,CASE WHEN VendID=@FactoryMakerID THEN 1 ELSE 0 END,ReWorkLot FROM VRunningLots_Simple INNER JOIN @myItems myItems ON VRunningLots_Simple.ItemCode=myItems.ItemID WHERE SNo<=PolishingItemSNo 


	-----Forging Status
	DELETE FROM ForgingStatus_ForR1 WHERE ForOrderNo=@OrderNo

	INSERT INTO ForgingStatus_ForR1(RMID1,RMName,QtyInStock,QtyToRcv,RMID,ItemID,ForOrderNo)
		SELECT RMID1,RMName,QtyInStock,QtyToRcv,RMID,VItemForgingStatus.ItemID,@OrderNo FROM VItemForgingStatus INNER JOIN @myItems myItems ON VItemForgingStatus.ItemID=myItems.ItemID

	-----Open POs
	DELETE FROM OpenPOs_ForR1 WHERE ForOrderNo=@OrderNo

	INSERT INTO OpenPOs_ForR1(VendID1,OrderNo,Qty,ItemID,ForOrderNo)
		SELECT VendID1,OrderNo,Qty,ItemCode,@OrderNo FROM VItemOpenPOs INNER JOIN @myItems myItems ON VItemOpenPOs.ItemCode=myItems.ItemID

	END


IF @R1=0
	BEGIN
		-----Packed Stock
		DELETE FROM Packed_ForR2 WHERE ForOrderNo=@OrderNo

		INSERT INTO Packed_ForR2(Qty,ItemID,Remarks,ForOrderNo,StoreName)
		SELECT NetQty,VItemsWithShelfWiseStock.ItemID,Remarks,@OrderNo,StoreName FROM VItemsWithShelfWiseStock INNER JOIN @myItems myItems ON VItemsWithShelfWiseStock.ItemID=myItems.ItemID
			WHERE NetQty>0

		-----Running Lots
		DELETE FROM RunningLots_ForR1 WHERE ForOrderNo=@OrderNo

		INSERT INTO RunningLots_ForR1(ItemID,LotNo,Description,OrderNo,Qty,ProcessID,ForOrderNo,Bold,Italic)
			SELECT DISTINCT ItemCode,LotNo,Description,OrderNo,Qty,ProcessID,@OrderNo,CASE WHEN VendID=@FactoryMakerID THEN 1 ELSE 0 END,ReWorkLot FROM VRunningLots_Simple INNER JOIN @myItems myItems ON VRunningLots_Simple.ItemCode=myItems.ItemID WHERE SNo>PolishingItemSNo 
	END

----SF Stock
		DELETE FROM SFStock_ForR2 WHERE ForOrderNo=@OrderNo

		INSERT INTO SFStock_ForR2(Qty,ItemID,Remarks,ForOrderNo,StoreName)
		SELECT Qty-IssdQty,VStockOrderOpening.ItemID,Remarks,@OrderNo,StoreName FROM VStockOrderOpening INNER JOIN @myItems myItems ON VStockOrderOpening.ItemID=myItems.ItemID WHERE Qty>IssdQty
GO

-- 8. dbo.StockReport_ProcessWise_SP
-- Remove obsolete INNER JOIN to VendRcvdDetail.Opening_RefID, add AND Qty>IssdQty, and fix Item1 typo (@Item2 -> @Item1)
CREATE OR ALTER PROCEDURE [dbo].[StockReport_ProcessWise_SP] (@R1 AS TINYINT=1,@Item1 AS VARCHAR(50),@Item2 AS VARCHAR(50),@Item3 AS VARCHAR(50),@Item4 AS VARCHAR(50),@Item5 AS VARCHAR(50)
							,@Item6 AS VARCHAR(50),@Item7 AS VARCHAR(50),@Item8 AS VARCHAR(50),@Item9 AS VARCHAR(50),@Item10 AS VARCHAR(50)
							,@Item11 AS VARCHAR(50),@Item12 AS VARCHAR(50),@Item13 AS VARCHAR(50),@Item14 AS VARCHAR(50),@Item15 AS VARCHAR(50)
							,@Item16 AS VARCHAR(50),@Item17 AS VARCHAR(50),@Item18 AS VARCHAR(50),@Item19 AS VARCHAR(50),@Item20 AS VARCHAR(50)) AS

BEGIN

DECLARE @myTBL TABLE (ItemCode VARCHAR(50),PolishingProcessSNo INT)
INSERT INTO @myTBL(ItemCode) VALUES(@Item1)

DECLARE @ReturnTBL TABLE(ProcessID INT,ProcessName VARCHAR(255),Item1 INT,Item2 INT,Item3 INT,Item4 INT,Item5 INT,Item6 INT,Item7 INT,Item8 INT,Item9 INT,Item10 INT,Item11 INT,Item12 INT,Item13 INT,Item14 INT,Item15 INT,Item16 INT,Item17 INT,Item18 INT,Item19 INT,Item20 INT,Process VARCHAR(50),SortOrder INT,ProcessCode VARCHAR(50),ProcessSortNo INT,Repair_Item1 INT,Repair_Item2 INT,Repair_Item3 INT,Repair_Item4 INT,Repair_Item5 INT,Repair_Item6 INT,Repair_Item7 INT,Repair_Item8 INT,Repair_Item9 INT,Repair_Item10 INT,Repair_Item11 INT,Repair_Item12 INT,Repair_Item13 INT,Repair_Item14 INT,Repair_Item15 INT,Repair_Item16 INT,Repair_Item17 INT,Repair_Item18 INT,Repair_Item19 INT,Repair_Item20 INT)
UPDATE @myTBL SET PolishingProcessSNo=PolishingItemSNo FROM @myTBL myTBL INNER JOIN VItemPolishingProcessSNo ON myTBL.ItemCode=VItemPolishingProcessSNo.ItemCode

DECLARE @ProcessTBL TABLE(ProcessID INT,Process VARCHAR(255)) 
CREATE TABLE #myRunning(ItemCode VARCHAR(50),ProcessID INT,Qty INT,SNo INT,PolishingItemSNo INT)

INSERT INTO #myRunning(ItemCode,ProcessID,SNo,PolishingItemSNo,Qty)
	SELECT ItemCode,ProcessID,SNo,PolishingItemSNo,SUM(Qty) FROM VRunningLots_Simple
	WHERE ItemCode IN(@Item1,@Item2,@Item3,@Item4,@Item5,@Item6,@Item7,@Item8,@Item9,@Item10,@Item11,@Item12,@Item13,@Item14,@Item15,@Item16,@Item17,@Item18,@Item19,@Item20)
	GROUP BY ItemCode,ProcessID,SNo,PolishingItemSNo

--R1=0;R1
--R1=1;R2
--R1=2;Combined...
IF (@R1=0 OR @R1=2)
	BEGIN
	--INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM ItemProcesses INNER JOIN VItemPolishingProcessSNo ON ItemProcesses.ItemID=VItemPolishingProcessSNo.ItemCode WHERE ItemID=@Item1 AND ItemProcesses.SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item1 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item2 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item3 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item4 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item5 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item6 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item7 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item8 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item9 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item10 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item11 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item12 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item13 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item14 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item15 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item16 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item17 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item18 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item19 AND SNo<=PolishingItemSNo
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R1' FROM #myRunning WHERE ItemCode=@Item20 AND SNo<=PolishingItemSNo
	END


IF (@R1=1 OR @R1=2)
	BEGIN
	
	--INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM ItemProcesses INNER JOIN VItemPolishingProcessSNo ON ItemProcesses.ItemID=VItemPolishingProcessSNo.ItemCode WHERE ItemID=@Item1 AND (ItemProcesses.SNo>PolishingItemSNo OR ItemProcesses.SNo IS NULL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item1 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item2 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item3 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item4 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item5 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item6 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item7 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item8 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item9 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item10 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item11 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item12 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item13 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item14 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item15 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item16 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item17 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item18 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item19 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	INSERT INTO @ProcessTBL(ProcessID,Process) SELECT ProcessID,'R2' FROM #myRunning WHERE ItemCode=@Item20 AND (SNo>PolishingItemSNo OR SNO IS NULL) AND ProcessID NOT IN(SELECT ProcessID FROM @ProcessTBL)
	END

INSERT INTO @ReturnTBL(ProcessID,Process) SELECT DISTINCT ProcessID,Process FROM @ProcessTBL
UPDATE @ReturnTBL SET ProcessCode=Processes.Code FROM @ReturnTBL myTBL INNER JOIN Processes ON myTBL.ProcessID=Processes.ProcessID

--UPDATE @ReturnTBL SET Item1=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(CASE WHEN IssQty-RcvdQty<0 THEN 0 ELSE IssQty-RcvdQty END) AS IssQty FROM VendIssdDetail INNER JOIN VendIssued ON VendIssued.EntryID=VendIssdDetail.RefID WHERE ItemID=@Item1 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item1=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item1 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item2=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item2 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item3=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item3 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item4=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item4 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item5=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item5 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID

UPDATE @ReturnTBL SET Item6=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item6 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item7=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item7 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item8=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item8 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item9=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item9 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item10=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item10 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID

UPDATE @ReturnTBL SET Item11=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item11 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item12=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item12 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item13=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item13 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item14=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item14 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item15=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item15 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID

UPDATE @ReturnTBL SET Item16=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item16 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item17=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item17 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item18=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item18 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item19=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item19 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID
UPDATE @ReturnTBL SET Item20=T1.IssQty FROM @ReturnTBL myRtn INNER JOIN (SELECT ItemCode,ProcessID,SUM(Qty) AS IssQty FROM #myRunning WHERE ItemCode=@Item20 GROUP BY ItemCode,ProcessID) T1 ON myRtn.ProcessID=T1.ProcessID

UPDATE @ReturnTBL SET ProcessName=Processes.Description FROM @ReturnTBL myRtn INNER JOIN Processes ON myRtn.ProcessID=Processes.ProcessID

IF @R1=2
	BEGIN
		INSERT INTO @ReturnTBL(ProcessID,ProcessName,Process) SELECT 0,'','Open Pos'
		UPDATE @ReturnTBL SET Item1=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item1 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item1 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item2=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item2 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item2 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item3=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item3 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item3 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item4=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item4 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item4 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item5=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item5 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item5 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item6=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item6 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item6 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item7=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item7 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item7 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item8=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item8 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item8 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item9=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item9 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item9 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item10=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item10 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item10 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item11=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item11 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item11 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item12=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item12 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item12 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item13=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item13 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item13 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item14=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item14 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item14 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item15=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item15 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item15 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item16=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item16 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item16 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item17=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item17 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item17 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item18=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item18 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item18 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item19=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item19 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item19 WHERE Process='Open Pos'
		UPDATE @ReturnTBL SET Item20=OpenPOsQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemCode,SUM(Qty) AS OpenPOsQty FROM VItemOpenPOs WHERE ItemCode=@Item20 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item20 WHERE Process='Open Pos'
		-----------SF Stock-----------
		INSERT INTO @ReturnTBL(ProcessID,ProcessName,Process) SELECT 0,'','Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item1=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item1 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item1 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item2=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item2 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item2 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item3=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item3 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item3 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item4=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item4 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item4 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item5=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item5 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item5 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item6=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item6 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item6 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item7=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item7 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item7 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item8=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item8 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item8 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item9=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item9 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item9 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item10=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item10 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item10 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item11=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item11 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item11 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item12=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item12 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item12 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item13=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item13 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item13 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item14=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item14 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item14 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item15=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item15 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item15 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item16=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item16 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item16 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item17=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item17 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item17 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item18=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item18 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item18 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item19=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item19 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item19 WHERE Process='Semi-Finish Stock'
		UPDATE @ReturnTBL SET Item20=SFQty FROM @ReturnTBL myTBL INNER JOIN(SELECT ItemID,SUM(Qty-IssdQty) AS SFQty FROM VStockOrderOpening WHERE ItemID=@Item20 AND Qty>IssdQty GROUP BY ItemID) TSF ON TSF.ItemID=@Item20 WHERE Process='Semi-Finish Stock'
		
		-----------Foring Stock-----------
		
		INSERT INTO @ReturnTBL(ProcessID,ProcessName,Process) SELECT 0,'','Forging Status'
		UPDATE @ReturnTBL SET Item1=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item1 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item2=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item2 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item3=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item3 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item4=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item4 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item5=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item5 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item6=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item6 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item7=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item7 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item8=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item8 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item9=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item9 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item10=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item10 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item11=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item11 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item12=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item12 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item13=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item13 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item14=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item14 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item15=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item15 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item16=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item16 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item17=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item17 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item18=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item18 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item19=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item19 WHERE Process='Forging Status'
		UPDATE @ReturnTBL SET Item20=QtyInStock FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item20 WHERE Process='Forging Status'
		
		-----------Foring Open POs-----------
		
		INSERT INTO @ReturnTBL(ProcessID,ProcessName,Process) SELECT 0,'','Forging Open Pos'
		UPDATE @ReturnTBL SET Item1=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item1 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item2=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item2 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item3=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item3 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item4=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item4 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item5=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item5 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item6=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item6 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item7=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item7 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item8=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item8 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item9=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item9 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item10=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item10 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item11=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item11 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item12=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item12 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item13=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item13 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item14=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item14 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item15=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item15 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item16=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item16 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item17=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item17 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item18=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item18 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item19=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item19 WHERE Process='Forging Open Pos'
		UPDATE @ReturnTBL SET Item20=QtyToRcv FROM @ReturnTBL myTBL INNER JOIN VItemForgingStatus ON VItemForgingStatus.ItemID=@Item20 WHERE Process='Forging Open Pos'
		
		-----------Pack Store-----------
		
		INSERT INTO @ReturnTBL(ProcessID,ProcessName,Process) SELECT 0,'','Pack Store'
		UPDATE @ReturnTBL SET Item1=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item1 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item1 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item2=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item2 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item2 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item3=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item3 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item3 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item4=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item4 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item4 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item5=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item5 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item5 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item6=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item6 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item6 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item7=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item7 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item7 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item8=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item8 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item8 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item9=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item9 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item9 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item10=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item10 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item10 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item11=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item11 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item11 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item12=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item12 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item12 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item13=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item13 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item13 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item14=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item14 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item14 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item15=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item15 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item15 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item16=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item16 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item16 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item17=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item17 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item17 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item18=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item18 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item18 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item19=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item19 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item19 WHERE Process='Pack Store'
		UPDATE @ReturnTBL SET Item20=PackQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemID,SUM(NetQty) AS PackQty FROM VItemsWithShelfWiseStock WHERE ItemID=@Item20 AND ItemID<>'' GROUP BY ItemID) T1 ON T1.ItemID=@Item20 WHERE Process='Pack Store'
		
		-----------Dispatch-----------
		
		INSERT INTO @ReturnTBL(ProcessID,ProcessName,Process) SELECT 0,'','Dispatch'
		UPDATE @ReturnTBL SET Item1=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item1 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item1 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item2=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item2 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item2 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item3=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item3 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item3 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item4=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item4 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item4 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item5=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item5 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item5 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item6=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item6 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item6 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item7=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item7 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item7 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item8=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item8 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item8 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item9=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item9 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item9 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item10=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item10 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item10 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item11=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item11 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item11 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item12=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item12 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item12 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item13=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item13 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item13 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item14=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item14 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item14 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item15=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item15 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item15 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item16=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item16 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item16 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item17=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item17 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item17 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item18=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item18 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item18 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item19=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item19 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item19 WHERE Process='Dispatch'
		UPDATE @ReturnTBL SET Item20=Qty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(DispatchListDetail_Inners.Qty) AS Qty FROM DispatchListDetail_Inners INNER JOIN DispatchListDetails_Adv ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID WHERE Finalyzed=0 AND ItemCode=@Item20 GROUP BY ItemCode) T1 ON T1.ItemCode=@Item20 WHERE Process='Dispatch'
	END

UPDATE @ReturnTBL SET SortOrder=1 WHERE Process='Forging Open Pos'
UPDATE @ReturnTBL SET SortOrder=2 WHERE Process='Forging Status'
UPDATE @ReturnTBL SET SortOrder=3 WHERE Process='Open Pos'
UPDATE @ReturnTBL SET SortOrder=4 WHERE Process='Pack Store'
UPDATE @ReturnTBL SET SortOrder=5 WHERE Process='Semi-Finish Stock'
UPDATE @ReturnTBL SET SortOrder=6 WHERE Process='Dispatch'
UPDATE @ReturnTBL SET SortOrder=7 WHERE Process='R1'
UPDATE @ReturnTBL SET SortOrder=8 WHERE Process='R2'

UPDATE @ReturnTBL SET ProcessSortNo=CASE ProcessID 
												WHEN 3 THEN 1		--Annealing
												WHEN 4 THEN 2		--Machinning
												WHEN 5 THEN 3		--Machining Inspection
												WHEN 6 THEN 4		--Filing
												WHEN 12 THEN 5		--Plant
												WHEN 8 THEN 6		--Filing Inspection
												WHEN 10 THEN 7		--Heat Treatment
												WHEN 11 THEN 8		--Temper Inspection
												WHEN 27 THEN 9		--Polishing
												WHEN 66 THEN 10		--Q.A Inspection 5%
												WHEN 34 THEN 11		--Ultra
												WHEN 68 THEN 12		--Tuck (QC Insp.)
												WHEN 21 THEN 13		--Setting
												WHEN 22 THEN 14		--Setting-2
												WHEN 99 THEN 15		--Att Lagwai
												WHEN 71 THEN 16		--Thread Checking
												WHEN 185 THEN 17	--Chand Banwai
												WHEN 63 THEN 18		--Functional Checking
												WHEN 83 THEN 19		--Walay Jharai
												WHEN 25 THEN 20		--Sand Blasting
												WHEN 32 THEN 21		--Final Polishing
												WHEN 118 THEN 22	--Mathi Mahool
												WHEN 120 THEN 23	--Matha Lagwai
												WHEN 124 THEN 24	--Gulli Lagwai
												WHEN 186 THEN 25	--Blade Dull Brush
												WHEN 81 THEN 26		--Pathay
												WHEN 35 THEN 27		--Ultra 2
												WHEN 69 THEN 28		--Tuck Final  ( QC Insp.)
												WHEN 122 THEN 29	--Dull Brush 
												WHEN 123 THEN 30	--Namda Buff
												WHEN 121 THEN 31	--Ring Brush 	
												WHEN 36 THEN 32		--Ultra 3
												WHEN 110 THEN 33	--Tuck 2  ( QC Insp.)
												WHEN 73 THEN 34		--Final Checking (Technician)
												WHEN 87 THEN 35		--Cleaning Checking
												WHEN 74 THEN 36		--Final Inspection
												WHEN 165 THEN 37	--Q.C Inspection 100%
												WHEN 85 THEN 38		--Etching
												WHEN 86 THEN 39		--Cleaning ( Of Etching)
												WHEN 88 THEN 40		--Packing/Packed
												WHEN 67 THEN 41		--Q.A Inspection 10%
												ELSE 99
												END

---Issuable Repairs
UPDATE @ReturnTBL SET Repair_Item1=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item1 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item1
UPDATE @ReturnTBL SET Repair_Item2=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item2 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item2
UPDATE @ReturnTBL SET Repair_Item3=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item3 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item3
UPDATE @ReturnTBL SET Repair_Item4=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item4 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item4
UPDATE @ReturnTBL SET Repair_Item5=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item5 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item5
UPDATE @ReturnTBL SET Repair_Item6=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item6 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item6
UPDATE @ReturnTBL SET Repair_Item7=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item7 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item7
UPDATE @ReturnTBL SET Repair_Item8=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item8 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item8
UPDATE @ReturnTBL SET Repair_Item9=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item9 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item9
UPDATE @ReturnTBL SET Repair_Item10=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item10 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item10
UPDATE @ReturnTBL SET Repair_Item11=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item11 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item11
UPDATE @ReturnTBL SET Repair_Item12=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item12 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item12
UPDATE @ReturnTBL SET Repair_Item13=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item13 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item13
UPDATE @ReturnTBL SET Repair_Item14=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item14 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item14
UPDATE @ReturnTBL SET Repair_Item15=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item15 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item15
UPDATE @ReturnTBL SET Repair_Item16=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item16 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item16
UPDATE @ReturnTBL SET Repair_Item17=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item17 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item17
UPDATE @ReturnTBL SET Repair_Item18=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item18 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item18
UPDATE @ReturnTBL SET Repair_Item19=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item19 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item19
UPDATE @ReturnTBL SET Repair_Item20=T1.TotalRepairQty FROM @ReturnTBL myTBL INNER JOIN (SELECT ItemCode,SUM(Qty-IssQty) AS TotalRepairQty FROM VVendRcvdDetailReWorkDetail WHERE ItemCode=@Item20 AND Qty>IssQty GROUP BY ItemCode) T1 ON T1.ItemCode=@Item20
	
SELECT * FROM @ReturnTBL ORDER BY ProcessSortNo

END
GO
