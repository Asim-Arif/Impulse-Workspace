-- ====================================================================================================
-- MASTER MIGRATION SCRIPT FOR IMPULSE ERP DATABASE
-- Generated: 2026-09-29 14:17:02
-- Total Scripts Combined: 54
-- Instructions:
--   1. Connect to your SQL Server (e.g. Asim-PC\SQL2017STD, WIN-KEJVO9CLD80, or production server).
--   2. Ensure the target database is selected (e.g. USE [Impulse_AWM] or USE [SMBI_AWM]).
--   3. Execute this entire script (F5 in SSMS). It is 100% idempotent and safe to re-run.
-- ====================================================================================================

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- ====================================================================================================
-- [01/49] SCRIPT: 00-Prerequisite_Schema_Updates.sql
-- ====================================================================================================
-- ====================================================================================================
-- Script Name: 00-Prerequisite_Schema_Updates.sql
-- Description: Idempotent prerequisite schema updates required before deploying features and running
--              the sequential update scripts. Adds missing columns and synchronizes prerequisite views.
-- Target DB:   Works on SMBI_AWM, Impulse_AWM, or any production instance (database-agnostic).
-- ====================================================================================================

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

PRINT '>>> Starting Prerequisite Schema Updates on ' + DB_NAME() + '...';
GO

-- ----------------------------------------------------------------------------------------------------
-- 1. FCustomerCatalog: Missing columns for extended customer catalog & regulatory info
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerCatalog' AND COLUMN_NAME = 'MDMA')
BEGIN
    ALTER TABLE [dbo].[FCustomerCatalog] ADD [MDMA] VARCHAR(255) NULL;
    PRINT '  + Added FCustomerCatalog.MDMA';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerCatalog' AND COLUMN_NAME = 'SFDA_Listing_No')
BEGIN
    ALTER TABLE [dbo].[FCustomerCatalog] ADD [SFDA_Listing_No] VARCHAR(255) NULL;
    PRINT '  + Added FCustomerCatalog.SFDA_Listing_No';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerCatalog' AND COLUMN_NAME = 'MD_Group')
BEGIN
    ALTER TABLE [dbo].[FCustomerCatalog] ADD [MD_Group] VARCHAR(50) NULL;
    PRINT '  + Added FCustomerCatalog.MD_Group';
END
GO

-- ----------------------------------------------------------------------------------------------------
-- 2. VoucherInfo: Missing handover tracking column for vouchers
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'VoucherInfo' AND COLUMN_NAME = 'Handed_Over_To')
BEGIN
    ALTER TABLE [dbo].[VoucherInfo] ADD [Handed_Over_To] VARCHAR(255) NULL;
    PRINT '  + Added VoucherInfo.Handed_Over_To';
END
GO

-- ----------------------------------------------------------------------------------------------------
-- 3. Makers: Extended company, secondary contact, and CNIC document columns
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'Makers' AND COLUMN_NAME = 'CompanyName')
BEGIN
    ALTER TABLE [dbo].[Makers] ADD [CompanyName] VARCHAR(255) NULL;
    PRINT '  + Added Makers.CompanyName';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'Makers' AND COLUMN_NAME = 'Maker_Second_Name')
BEGIN
    ALTER TABLE [dbo].[Makers] ADD [Maker_Second_Name] VARCHAR(255) NULL;
    PRINT '  + Added Makers.Maker_Second_Name';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'Makers' AND COLUMN_NAME = 'CNIC_PDF')
BEGIN
    ALTER TABLE [dbo].[Makers] ADD [CNIC_PDF] IMAGE NULL;
    PRINT '  + Added Makers.CNIC_PDF';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'Makers' AND COLUMN_NAME = 'CNIC_PDF_FileName')
BEGIN
    ALTER TABLE [dbo].[Makers] ADD [CNIC_PDF_FileName] VARCHAR(1000) NULL;
    PRINT '  + Added Makers.CNIC_PDF_FileName';
END
GO

-- ----------------------------------------------------------------------------------------------------
-- 4. FCustomerOrders: Order authorization & packaging metadata
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerOrders' AND COLUMN_NAME = 'Packaging_Weight')
BEGIN
    ALTER TABLE [dbo].[FCustomerOrders] ADD [Packaging_Weight] VARCHAR(4000) NULL;
    PRINT '  + Added FCustomerOrders.Packaging_Weight';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerOrders' AND COLUMN_NAME = 'Authorized')
BEGIN
    ALTER TABLE [dbo].[FCustomerOrders] ADD [Authorized] BIT NOT NULL CONSTRAINT [DF_FCustomerOrders_Authorized] DEFAULT 0;
    PRINT '  + Added FCustomerOrders.Authorized';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerOrders' AND COLUMN_NAME = 'AuthorizedBy')
BEGIN
    ALTER TABLE [dbo].[FCustomerOrders] ADD [AuthorizedBy] VARCHAR(50) NULL;
    PRINT '  + Added FCustomerOrders.AuthorizedBy';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'FCustomerOrders' AND COLUMN_NAME = 'AuthorizedDT')
BEGIN
    ALTER TABLE [dbo].[FCustomerOrders] ADD [AuthorizedDT] DATETIME NULL;
    PRINT '  + Added FCustomerOrders.AuthorizedDT';
END
GO

-- ----------------------------------------------------------------------------------------------------
-- 5. VendReceived & VendIssued: Entry timestamp audit columns
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'VendReceived' AND COLUMN_NAME = 'EntryDT')
BEGIN
    ALTER TABLE [dbo].[VendReceived] ADD [EntryDT] DATETIME NULL;
    PRINT '  + Added VendReceived.EntryDT';
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'VendIssued' AND COLUMN_NAME = 'DTEntry')
BEGIN
    ALTER TABLE [dbo].[VendIssued] ADD [DTEntry] DATETIME NULL;
    PRINT '  + Added VendIssued.DTEntry';
END
GO

-- ----------------------------------------------------------------------------------------------------
-- 6. View: VVendRcvdDetail_Simple (must expose NextProcessID for VRunningLots_Simple_Main)
-- ----------------------------------------------------------------------------------------------------
PRINT '  * Synchronizing view [VVendRcvdDetail_Simple]...';
GO

CREATE OR ALTER VIEW [dbo].[VVendRcvdDetail_Simple]
AS
SELECT dbo.vendRcvdDetail.ItemCode, dbo.vendRcvdDetail.LotNo, dbo.vendRcvdDetail.OrderNo, dbo.Processes.Description, dbo.vendRcvdDetail.RcvdQty, dbo.vendRcvdDetail.IssQty, dbo.vendRcvdDetail.ProcessID, dbo.Processes.Code, dbo.ItemProcesses.SNO, dbo.vendRcvdDetail.Issue_RefID, dbo.vendRcvdDetail.EntryID, dbo.vendRcvdDetail.Wastage, dbo.vendRcvdDetail.ReWorkQty, 
         dbo.vendRcvdDetail.Opening_RefID, dbo.Items.GroupID, CAST(CONVERT(Varchar(10), dbo.VendReceived.DT, 1) AS DATETIME) AS DT, dbo.VendReceived.VendID, dbo.vendRcvdDetail.ReWorkLot, dbo.FCustomerOrders.InternalRefNo, dbo.FCustomerOrders.CustCode, dbo.VendReceived.OverTime, dbo.vendRcvdDetail.RefID, dbo.VendReceived.Issuance_RefID,
         dbo.vendRcvdDetail.NextProcessID
FROM  dbo.vendRcvdDetail INNER JOIN
         dbo.Processes ON dbo.vendRcvdDetail.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
         dbo.ItemProcesses ON dbo.vendRcvdDetail.ProcessID = dbo.ItemProcesses.ProcessID AND dbo.vendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID INNER JOIN
         dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID INNER JOIN
         dbo.VendReceived ON dbo.vendRcvdDetail.RefID = dbo.VendReceived.EntryID INNER JOIN
         dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo
GO

-- ----------------------------------------------------------------------------------------------------
-- 7. View: VVendIssdDetailWithValueWORcving (must expose Batch_No for VVendIssued)
-- ----------------------------------------------------------------------------------------------------
PRINT '  * Synchronizing view [VVendIssdDetailWithValueWORcving]...';
GO

CREATE OR ALTER VIEW [dbo].[VVendIssdDetailWithValueWORcving]
AS
SELECT        dbo.VendIssued.EntryID AS MainEntryID, dbo.VendIssued.RecieptID AS MainRecieptID, dbo.VendIssued.DT, dbo.VendIssdDetail.EntryID, dbo.VendIssued.VendID, 
                         dbo.VendIssdDetail.RefID, dbo.VendIssdDetail.RecieptID, dbo.VendIssdDetail.ItemCode, dbo.VendIssdDetail.Rate, dbo.VendIssdDetail.IssQty, 
                         dbo.VendIssdDetail.RcvdQty, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail.ReqAuth, dbo.VendIssdDetail.OrderNo, dbo.VendIssdDetail.RcvProcessID, 
                         dbo.VendIssdDetail.ReturnDT, dbo.VendIssdDetail.Priority, dbo.VendIssdDetail.SpecialInstructions, dbo.VendIssued.VchrNo, dbo.Items.ForgingWeight, 
                         CASE WHEN VendAssItems.Unit = 'Kgs' THEN ((ForgingWeight * VendIssdDetail.IssQty) / 1000) 
                         * VendIssdDetail.Rate ELSE VendIssdDetail.IssQty * VendIssdDetail.Rate END AS IssValue, 
                         CASE WHEN VendAssItems.Unit = 'Kgs' THEN ((ForgingWeight * (VendIssdDetail.IssQty - VendIssdDetail.RcvdQty)) / 1000) 
                         * VendIssdDetail.Rate ELSE (VendIssdDetail.IssQty - VendIssdDetail.RcvdQty) * VendIssdDetail.Rate END AS BalanceValue, dbo.VendIssdDetail.ReWorkLot, 
                         dbo.VendIssdDetail.Repair_RefID, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.InternalRefNo, dbo.VID_Bookmarks.EntryID AS BookMarkEntryID, 
                         T1.ItemCode AS CustItemCode, 
			T1.Quality, dbo.VIssuanceEntryWithWastage.WastageQty,T1.OrderQty,VendIssdDetail.Batch_No
FROM            dbo.VendIssdDetail INNER JOIN
                         dbo.VendIssued ON dbo.VendIssdDetail.RefID = dbo.VendIssued.EntryID LEFT OUTER JOIN
                         dbo.VendAssItems ON dbo.VendIssued.VendID = dbo.VendAssItems.VendID AND dbo.VendIssdDetail.ItemCode = dbo.VendAssItems.ItemID AND 
                         dbo.VendIssued.ProcessID = dbo.VendAssItems.ProcessID INNER JOIN
                         dbo.Items ON dbo.VendIssued.ItemID = dbo.Items.ItemID INNER JOIN
                         dbo.FCustomerOrders ON dbo.VendIssdDetail.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                         dbo.VID_Bookmarks ON dbo.VendIssdDetail.EntryID = dbo.VID_Bookmarks.VID_RefID LEFT OUTER JOIN
                             (SELECT        OrderNo, ItemCode,CompItemCode, MAX(Quality) AS Quality,SUM(Qty) AS OrderQty
                                FROM            dbo.FOrderItems
                                GROUP BY OrderNo, ItemCode,CompItemCode) AS T1 ON dbo.VendIssdDetail.OrderNo = T1.OrderNo AND 
                         dbo.VendIssdDetail.ItemCode = T1.CompItemCode LEFT OUTER JOIN
                         dbo.VIssuanceEntryWithWastage ON dbo.VendIssdDetail.EntryID = dbo.VIssuanceEntryWithWastage.EntryID
GO

PRINT '>>> Prerequisite Schema Updates Completed Successfully!';
GO

GO

-- ====================================================================================================
-- [02/49] SCRIPT: 04-07-26-1-VFCustomerCatalog_Ex.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VFCustomerCatalog_Ex]    Script Date: 7/4/2026 1:27:07 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO






CREATE OR ALTER VIEW [dbo].[VFCustomerCatalog_Ex]
AS
SELECT     dbo.FCustomerCatalog.EntryID, dbo.FCustomerCatalog.CustCode, dbo.FCustomerCatalog.Country, dbo.FCustomerCatalog.ItemID, dbo.FCustomerCatalog.Unit, 
                      dbo.FCustomerCatalog.CompItemID, dbo.FCustomerCatalog.Description, dbo.FCustomerCatalog.FOB, dbo.FCustomerCatalog.CnFAir, dbo.FCustomerCatalog.CnFSea, 
                      dbo.FCustomerCatalog.CIFAir, dbo.FCustomerCatalog.CIFSea, dbo.FCustomerCatalog.PackingMode, dbo.VItems.ItemName AS CompDesc, dbo.VItems.CatID, 
                      dbo.ItemCatagories.Description AS CatDesc, dbo.VItems.FOB AS CustomFOB, dbo.VItems.CIFSea AS CustomCIFSea, dbo.VItems.CIFAir AS CustomCIFAir, 
                      dbo.VItems.CnFSea AS CustomCnFSea, dbo.VItems.CnFAir AS CustomCnFAir, dbo.FCustomerCatalog.ExWorks, dbo.FCustomerCatalog.CnIAir, 
                      dbo.FCustomerCatalog.CnISea, dbo.FCustomerCatalog.ExWorks AS CustomExWorks, dbo.FCustomerCatalog.CnIAir AS CustomCnIAir, 
                      dbo.FCustomerCatalog.CnISea AS CustomCnISea, dbo.FCustomerCatalog.FOBTop, dbo.FCustomerCatalog.ExWorksTop, dbo.FCustomerCatalog.CnFAirTop, 
                      dbo.FCustomerCatalog.CnFSeaTop, dbo.FCustomerCatalog.CIFAirTop, dbo.FCustomerCatalog.CIFSeaTop, dbo.FCustomerCatalog.CnIAirTop, 
                      dbo.FCustomerCatalog.CnISeaTop, dbo.FCustomerCatalog.ILO, dbo.FCustomerCatalog.OCR, dbo.FCustomerCatalog.OCR2, dbo.FCustomerCatalog.FinQuality, 
                      dbo.FCustomerCatalog.StampInstructions, dbo.FCustomerCatalog.SpecialInstructions, dbo.VItems.InActive
					  ,dbo.VItems.ItemSize,dbo.VItems.SizeUnit,dbo.VItems.TipSize
					  ,TRL.Running_Lots_No,TRL.Running_Lots_Qty,TForging.QtyInStock AS Forging_Stock
					  ,dbo.VItems.ItemGroup,dbo.VItems.GroupID
                      ,dbo.FCustomerCatalog.BarcodeNo,dbo.FCustomerCatalog.Temper_Rate,dbo.FCustomerCatalog.PackingInstructions,dbo.FCustomerCatalog.ItemColor
                      ,dbo.FCustomerCatalog.BarcodeFile,dbo.FCustomerCatalog.First_Inspection_Rate,dbo.FCustomerCatalog.MDMA,dbo.FCustomerCatalog.SFDA_Listing_No
                      ,dbo.FCustomerCatalog.MD_Group
FROM         dbo.FCustomerCatalog INNER JOIN
                      dbo.VItems ON dbo.FCustomerCatalog.CompItemID = dbo.VItems.ItemID INNER JOIN
                      dbo.ItemCatagories ON dbo.VItems.CatID = dbo.ItemCatagories.CatID
					  LEFT JOIN (SELECT ItemCode,COUNT(LotNo) AS Running_Lots_No,SUM(Qty) AS Running_Lots_Qty FROM VRunningLots_Simple GROUP BY ItemCode) TRL ON dbo.VItems.ItemID=TRL.ItemCode
					  LEFT JOIN (SELECT ItemID,SUM(VRM.QtyInStock) AS QtyInStock FROM VRM
									INNER JOIN ItemsRMComp ON VRM.RMID=ItemsRMComp.RMID
									INNER JOIN RMGroupIDsForForging ON VRM.GroupID=RMGroupIDsForForging.Group_ID GROUP BY ItemID) TForging ON dbo.VItems.ItemID=TForging.ItemID
GO

GO

-- ====================================================================================================
-- [03/49] SCRIPT: 04-07-26-2-Cities.sql
-- ====================================================================================================
-- Replaced by 04-07-26-3-Cities.sql which adds IDENTITY(1,1)
PRINT '  * 04-07-26-2-Cities.sql supersceded by 04-07-26-3-Cities.sql';
GO

GO

-- ====================================================================================================
-- [04/49] SCRIPT: 04-07-26-3-Cities.sql
-- ====================================================================================================
IF COLUMNPROPERTY(OBJECT_ID('dbo.Cities'), 'CityID', 'IsIdentity') = 1
BEGIN
    PRINT '  * Cities.CityID is already an identity column. Skipping table rebuild.';
END
ELSE
BEGIN
    EXEC sp_executesql N'/*
   Saturday, July 4, 20262:45:29 PM
   User: sa
   Server: Asim-PC\SQL2014STD
   Database: SMBI_AWM
   Application: 
*/

/* To prevent any potential data loss issues, you should review this script in detail before running it outside the context of the database designer.*/
BEGIN TRANSACTION
SET QUOTED_IDENTIFIER ON
SET ARITHABORT ON
SET NUMERIC_ROUNDABORT OFF
SET CONCAT_NULL_YIELDS_NULL ON
SET ANSI_NULLS ON
SET ANSI_PADDING ON
SET ANSI_WARNINGS ON
COMMIT
BEGIN TRANSACTION
GO
ALTER TABLE dbo.Cities
	DROP CONSTRAINT FK_Cities_Countries
GO
ALTER TABLE dbo.Countries SET (LOCK_ESCALATION = TABLE)
GO
COMMIT
BEGIN TRANSACTION
GO
CREATE TABLE dbo.Tmp_Cities
	(
	CityID int NOT NULL IDENTITY (1, 1),
	CountryName nvarchar(50) NOT NULL,
	City nvarchar(50) NULL
	)  ON [PRIMARY]
GO
ALTER TABLE dbo.Tmp_Cities SET (LOCK_ESCALATION = TABLE)
GO
SET IDENTITY_INSERT dbo.Tmp_Cities ON
GO
IF EXISTS(SELECT * FROM dbo.Cities)
	 EXEC(''INSERT INTO dbo.Tmp_Cities (CityID, CountryName, City)
		SELECT CityID, CountryName, City FROM dbo.Cities WITH (HOLDLOCK TABLOCKX)'')
GO
SET IDENTITY_INSERT dbo.Tmp_Cities OFF
GO
ALTER TABLE dbo.Ports
	DROP CONSTRAINT FK_Ports_Cities
GO
DROP TABLE dbo.Cities
GO
EXECUTE sp_rename N''dbo.Tmp_Cities'', N''Cities'', ''OBJECT'' 
GO
ALTER TABLE dbo.Cities ADD CONSTRAINT
	PK_Cities PRIMARY KEY CLUSTERED 
	(
	CityID
	) WITH( STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]

GO
ALTER TABLE dbo.Cities ADD CONSTRAINT
	FK_Cities_Countries FOREIGN KEY
	(
	CountryName
	) REFERENCES dbo.Countries
	(
	CountryName
	) ON UPDATE  CASCADE 
	 ON DELETE  CASCADE 
	
GO
COMMIT
BEGIN TRANSACTION
GO
ALTER TABLE dbo.Ports ADD CONSTRAINT
	FK_Ports_Cities FOREIGN KEY
	(
	CityID
	) REFERENCES dbo.Cities
	(
	CityID
	) ON UPDATE  CASCADE 
	 ON DELETE  CASCADE 
	
GO
ALTER TABLE dbo.Ports SET (LOCK_ESCALATION = TABLE)
GO
COMMIT
';
END
GO

GO

-- ====================================================================================================
-- [05/49] SCRIPT: 19-07-26-1-InsertVoucherHead_SP.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO
/****** Object:  StoredProcedure [dbo].[InsertVoucherHead_SP]    Script Date: 2/5/2026 7:57:15 PM ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[InsertVoucherHead_SP] 
				(

					@VchrNo [varchar](50) ,
					@UserName [varchar](50) NULL,
					@MachineName [varchar](50) NULL,
					@DT [datetime] NULL,
					@Notes [varchar](8000) NULL,
					@Payee [varchar](255) NULL,
					@ChequeNo [varchar] (50) NULL,
					@BankAccNo [varchar] (50) NULL,
					@ChqBookNo int NULL,
					@DueDate [datetime] NULL,
					@Handed_Over_To [varchar] (255) NULL
				)
AS
BEGIN
	 
	SET NOCOUNT ON;

	DECLARE @VchrType VARCHAR(5)
	SET @VchrType=SUBSTRING(@VchrNo,1,CHARINDEX('-',@VchrNo,1)-1)
	---
	DECLARE @NewVchrSequence INT; -- Holds the sequential part (e.g., 1, 2, 3)
    DECLARE @VchrNoPrefix VARCHAR(255); -- Holds the fixed prefix (e.g., 'PAY-251126-')
    DECLARE @FinalVchrNo VARCHAR(255); -- Holds the final, complete VchrNo string

    -- 1. CALCULATE THE PREFIX
    SET @VchrNoPrefix = @VchrType + '-' + FORMAT(@DT, 'yyMMdd') + '-';

    -- START THE DATABASE TRANSACTION AND APPLY LOCKING
    BEGIN TRANSACTION;
    
    SELECT 
        @NewVchrSequence = ISNULL(MAX(CAST(RIGHT(VchrNo,CHARINDEX('-',REVERSE(VchrNo))-1) AS INT)), 0) + 1
    FROM 
        dbo.Vouchers WITH (UPDLOCK, HOLDLOCK) -- LOCKING IS APPLIED HERE
    WHERE 
        VDate = @DT 
        AND LEFT(VchrNo, 8 + LEN(@VchrType)) = @VchrNoPrefix;

    -- 3. ASSEMBLE THE FINAL UNIQUE VOUCHER NUMBER
    SET @FinalVchrNo = @VchrNoPrefix + FORMAT(@NewVchrSequence, '000');


	IF @ChequeNo IS NOT NULL AND @BankAccNo IS NOT NULL
	BEGIN
		DECLARE @IsAvailable BIT
		SELECT @IsAvailable=Issued FROM dbo.VChqList WITH (UPDLOCK, HOLDLOCK)		
			WHERE AccNo=@BankAccNo
			AND ChqNo=@ChequeNo
		IF @IsAvailable IS NULL OR @IsAvailable=1
		BEGIN
			ROLLBACK TRANSACTION;
			THROW 50001, N'The Cheque Number is already used.',1;
		END
	END

	INSERT INTO [dbo].[VoucherInfo]
           (
			   [VchrNo]
			   ,[UserName]
			   ,[MachineName]
			   ,[DT]           
			   ,[Notes]           
			   ,[Payee]			   
			   ,[DueDate]
			   ,[Handed_Over_To]
		   )
		OUTPUT INSERTED.VchrNo  --Return the Final VchrNo
     VALUES
		(
			@FinalVchrNo
			,@UserName
			,@MachineName
			,@DT           
			,@Notes           
			,@Payee			
			,@DueDate
			,@Handed_Over_To
		)

	IF @ChequeNo IS NOT NULL AND @BankAccNo IS NOT NULL
		BEGIN
			UPDATE ChqList SET ChqList.Issued=1
				WHERE ChqList.ChqBookNo=@ChqBookNo AND ChqList.ChqNo=@ChequeNo
		END

	COMMIT TRANSACTION;

END

GO

-- ====================================================================================================
-- [06/49] SCRIPT: 19-07-26-2-EnumValues.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  Table [dbo].[EnumValues]    Script Date: 11/23/2025 1:48:29 AM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'EnumValues')
CREATE TABLE [dbo].[EnumValues](
	[EntryID] [int] IDENTITY(1,1) NOT NULL,
	[EnumName] [varchar](50) NOT NULL,
	[EnumValue] [int] NOT NULL,
	[EnumDescription] [varchar](50) NOT NULL,
 CONSTRAINT [PK_EnumValues] PRIMARY KEY CLUSTERED 
(
	[EnumName] ASC,
	[EnumValue] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY]
GO

GO

-- ====================================================================================================
-- [07/49] SCRIPT: 19-07-26-3-INSERT INTO EnumValues.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM EnumValues WHERE EnumName = 'BPV_Cheque_Type')
INSERT INTO EnumValues(EnumName,EnumValue,EnumDescription)
VALUES('BPV_Cheque_Type',0,'Open')
,('BPV_Cheque_Type',1,'Payees A/C Only')

GO

-- ====================================================================================================
-- [08/49] SCRIPT: 19-07-26-4-CREATE TYPE dbo.Vouchers_TT.sql
-- ====================================================================================================
IF TYPE_ID(N'dbo.Vouchers_TT') IS NULL
BEGIN
    EXEC('CREATE TYPE dbo.Vouchers_TT AS TABLE
    (
        [SNo] [float] NULL,
        [VDate] [datetime] NULL,
        [VchrNo] [varchar](50) NOT NULL,
        [Accno] [nvarchar](255) NOT NULL,
        [Description] [varchar](8000) NULL,
        [Debit] [float] NULL,
        [Credit] [float] NULL,
        [balance] [float] NULL,
        [DpstSlip] [varchar](50) NULL,
        [CSNo] [bigint] NULL
    )');
END
GO

GO

-- ====================================================================================================
-- [09/49] SCRIPT: 19-07-26-5-GetNextVchrNo.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO
/****** Object:  UserDefinedFunction [dbo].[GetNextAccno]    Script Date: 11/26/2025 7:27:00 PM ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER FUNCTION [dbo].[GetNextVchrNo](@DT DATETIME,@VchrType VARCHAR(50))

RETURNS VARCHAR(255) AS  
	BEGIN
		DECLARE @NewVchrNo INT
		SELECT @NewVchrNo=MAX(CAST(RIGHT(VchrNo,CHARINDEX('-',REVERSE(VchrNo))-1) AS INT)) FROM Vouchers 
			WHERE VDate=@DT
			AND LEFT(VchrNo,8+LEN(@VchrType))=@VchrType+'-'+FORMAT(@DT,'yyMMdd')+'-'

		SET @NewVchrNo=ISNULL(@NewVchrNo,0)+1

	
	RETURN @VchrType+'-'+FORMAT(@DT,'yyMMdd')+'-'+FORMAT(@NewVchrNo,'000')
END

GO

-- ====================================================================================================
-- [10/49] SCRIPT: 19-07-26-6-InsertVoucherLineItems_SP.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO
/****** Object:  StoredProcedure [dbo].[InsertVoucherLineItems_SP]    Script Date: 11/28/2025 9:34:11 AM ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER PROCEDURE [dbo].[InsertVoucherLineItems_SP]
    @Vouchers_TT dbo.Vouchers_TT READONLY
AS
BEGIN
    
    SET NOCOUNT ON;

    INSERT INTO [dbo].[Vouchers] 
    (
        SNo,
		VDate,
		VchrNo,
        AccNo,
        Description,
		Debit,
		Credit,
		Balance,
		DpstSlip,
		CSNo
    )
    SELECT
		VL.SNo,
		VL.VDate,
        VL.VchrNo,
        VL.AccNo,
        VL.Description,
		VL.Debit,
        VL.Credit,
		--VL.Balance,		
		0,
		VL.DpstSlip,		
        VL.CSNo
        
    FROM @Vouchers_TT AS VL; 
	-- 1. Calculate and store the running balance ONE TIME
	SELECT
		V.SNo,
		V.AccNo,
		NewBalance = Accounts.OpenBal+SUM(V.Debit - V.Credit) OVER (PARTITION BY V.AccNo ORDER BY V.SNo)
	INTO #RecalcResults -- Stores the results in a temporary table
	FROM Vouchers V
	INNER JOIN Accounts ON V.AccNo=Accounts.AccNo
	WHERE V.AccNo IN (SELECT DISTINCT AccNo FROM @Vouchers_TT);
	--Update Running Balance in Vouchers
    UPDATE V
		SET V.Balance = R.NewBalance
		FROM Vouchers V
		JOIN #RecalcResults R ON V.SNo = R.SNo AND V.AccNo = R.AccNo;
	--Update Final Balance in Accounts Table
	UPDATE A
		SET A.Balance = X.FinalBalance
		FROM Accounts A
		INNER JOIN (
			SELECT r.AccNo, r.NewBalance AS FinalBalance
			FROM #RecalcResults r
			INNER JOIN (
				SELECT AccNo, MAX(SNo) AS LastSNo
				FROM #RecalcResults
				GROUP BY AccNo
			) L ON r.AccNo = L.AccNo AND r.SNo = L.LastSNo
		) X ON A.AccNo = X.AccNo;

	DROP TABLE #RecalcResults

END

GO

-- ====================================================================================================
-- [11/49] SCRIPT: 19-07-26-7-InsertChequeDetails_SP.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO
/****** Object:  StoredProcedure [dbo].[InsertChequeDetails_SP]    Script Date: 12/5/2025 9:54:06 AM ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE [dbo].[InsertChequeDetails_SP]
    @SNo [bigint] ,
	@CDate [smalldatetime] NULL,
	@AccNo [nvarchar](255) NULL,
	@Description [nvarchar](4000) NULL,
	@Amount [money] NULL,
	@BankID [int] NULL,
	@chequeno [nvarchar](50) NULL,
	@ChqBookNo [int] NULL,
	@chequeType [nvarchar](50) NULL,
	@chequeDate [smalldatetime] NULL,
	@Posted [bit] ,
	@Payment [bit] ,
	@Bounced [bit] ,
	@ChqIsDue [bit] NULL,
	@Payee [varchar](4000) NULL,
	@BankAccNo [varchar](50) NULL,
	@ClearanceDT [datetime] NULL,
	@ChqPrintingDone [bit] NULL
AS
BEGIN
    SET NOCOUNT ON;

    INSERT INTO [dbo].[Cheque]
           ([SNo]
           ,[CDate]
           ,[AccNo]
           ,[Description]
           ,[Amount]
           ,[BankID]
           ,[chequeno]
           ,[ChqBookNo]
           ,[chequeType]
           ,[chequeDate]
           ,[Posted]
           ,[Payment]
           ,[Bounced]
           ,[ChqIsDue]
           ,[Payee]
           ,[BankAccNo]
           ,[ClearanceDT]
           ,[ChqPrintingDone]
           )                
    OUTPUT INSERTED.SNo  -- ***CRITICAL: Returns the new ID***
    VALUES 
    (
        @SNo,
		@CDate,
		@AccNo,
		@Description,
		@Amount,
		@BankID,
		@chequeno,
		@ChqBookNo,
		@chequeType,
		@chequeDate,
		@Posted,
		@Payment,
		@Bounced,
		@ChqIsDue,
		@Payee,
		@BankAccNo,
		@ClearanceDT,
		@ChqPrintingDone
    );

	--Commented the following line as it's being handled in InsertVoucherHead_SP SP.
	--UPDATE ChqList SET Issued=1 WHERE ChqBookNo=@ChqBookNo AND ChqNo=@chequeno

END

GO

-- ====================================================================================================
-- [12/49] SCRIPT: 19-07-26-8-CREATE NONCLUSTERED INDEX IX_Vouchers_AccNo_SNo.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Vouchers_AccNo_SNo' AND object_id = OBJECT_ID('dbo.Vouchers'))
BEGIN
    CREATE NONCLUSTERED INDEX IX_Vouchers_AccNo_SNo 
    ON dbo.Vouchers (AccNo, SNo) 
    INCLUDE (Debit, Credit) 
    WITH (FILLFACTOR = 90);
END
GO

GO

-- ====================================================================================================
-- [13/49] SCRIPT: 19-07-26-9-INSERT INTO EnumValues.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM EnumValues WHERE EnumName = 'BPV_Payment_Types')
INSERT INTO EnumValues(EnumName,EnumValue,EnumDescription)
VALUES('BPV_Payment_Types',0,'Cheque')

GO

-- ====================================================================================================
-- [14/49] SCRIPT: 19-07-26-10-VLedger_Original.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VLedger]    Script Date: 7/20/2026 11:26:14 AM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER VIEW [dbo].[VLedger_Original]
AS
SELECT     dbo.Vouchers.SNo, dbo.Vouchers.VDate, dbo.Vouchers.VchrNo, dbo.Vouchers.Accno, dbo.Accounts.AccTitle, dbo.Vouchers.Description, dbo.Vouchers.Debit, dbo.Vouchers.Credit, dbo.Vouchers.balance, dbo.Vouchers.CSNo, dbo.Vouchers.DpstSlip, 
                  dbo.VoucherInfo.UserName, dbo.VoucherInfo.MachineName, dbo.VoucherInfo.DT, dbo.Cheque.chequeno, dbo.Cheque.chequeDate, dbo.Accounts.SubAccOf, dbo.Cheque.chequeType, dbo.VoucherInfo.Handed_Over_To, dbo.Cheque.Payee
FROM        dbo.Accounts INNER JOIN
                  dbo.Vouchers ON dbo.Accounts.AccNo = dbo.Vouchers.Accno LEFT OUTER JOIN
                  dbo.Cheque ON dbo.Vouchers.CSNo = dbo.Cheque.SNo LEFT OUTER JOIN
                  dbo.VoucherInfo ON dbo.Vouchers.VchrNo = dbo.VoucherInfo.VchrNo
WHERE     (dbo.Vouchers.SNo NOT IN
                      (SELECT     Sno
                       FROM        dbo.ADVSno
                       WHERE     (AccNo = dbo.Vouchers.Accno)))
GO

GO

-- ====================================================================================================
-- [15/49] SCRIPT: 19-07-26-11-VLedger.sql
-- ====================================================================================================
CREATE OR ALTER VIEW [dbo].[VLedger] AS
WITH ChequeMapping AS (
    -- This isolates the VchrNo and finds the single populated CSNo, ignoring the NULLs
    SELECT 
        VchrNo, 
        MAX(CSNo) AS ValidCSNo
    FROM dbo.Vouchers
    WHERE CSNo IS NOT NULL
    GROUP BY VchrNo
)
SELECT 
    v.SNo, 
    v.VDate, 
    v.VchrNo, 
    v.Accno, 
    a.AccTitle, 
    v.Description, 
    v.Debit, 
    v.Credit, 
    v.balance, 
    v.CSNo, 
    v.DpstSlip, 
    vi.UserName, 
    vi.MachineName, 
    vi.DT, 
    c.chequeno, 
    c.chequeDate, 
    a.SubAccOf, 
    c.chequeType, 
    vi.Handed_Over_To, 
    c.Payee
FROM dbo.Vouchers v
INNER JOIN dbo.Accounts a 
    ON v.Accno = a.AccNo
-- Join to our new map to get the correct CSNo for every row of the voucher
LEFT OUTER JOIN ChequeMapping cm 
    ON v.VchrNo = cm.VchrNo
-- Join to the Cheque table using the mapped CSNo, not the row-level CSNo
LEFT OUTER JOIN dbo.Cheque c 
    ON cm.ValidCSNo = c.SNo
LEFT OUTER JOIN dbo.VoucherInfo vi 
    ON v.VchrNo = vi.VchrNo
WHERE v.SNo NOT IN (
    SELECT Sno 
    FROM dbo.ADVSno 
    WHERE AccNo = v.Accno
);

GO

-- ====================================================================================================
-- [16/49] SCRIPT: 19-07-26-12-VChqLedger.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VChqLedger]    Script Date: 7/20/2026 12:22:27 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO



CREATE OR ALTER VIEW [dbo].[VChqLedger]
AS

SELECT        dbo.Cheque.SNo, dbo.Cheque.CDate, dbo.Cheque.AccNo, dbo.Cheque.Description, dbo.Cheque.Amount, dbo.Cheque.BankID, 
dbo.Cheque.chequeno, dbo.Cheque.ChqBookNo, dbo.Cheque.chequeType, dbo.Cheque.chequeDate, 
dbo.Cheque.Posted, dbo.Cheque.Payment, dbo.Cheque.Bounced, dbo.Cheque.ChqIsDue, dbo.Cheque.Payee AS ChqPayee, dbo.Cheque.BankAccNo, dbo.Cheque.ClearanceDT, dbo.Cheque.ChqPrintingDone, dbo.BankList.Bank, 
dbo.BankList.Branch, dbo.BankAccounts.AccNo AS BankAccNo_old, Accounts_1.AccTitle AS BankAccountTitle, dbo.BankAccounts.Chqformat, Accounts_2.AccTitle, dbo.Makers.NICNo
,dbo.VoucherInfo.Handed_Over_To,dbo.VoucherInfo.VchrNo,Makers.CompanyName AS MakerPayeeName,
ISNULL(dbo.Cheque.Payee,Makers.CompanyName) AS Payee
,dbo.Vouchers.VDate,dbo.Vouchers.SNo AS Vouchers_SNo

FROM dbo.Cheque
LEFT JOIN dbo.ChqBooks ON dbo.Cheque.ChqBookNo = dbo.ChqBooks.ChqBookNo
LEFT JOIN dbo.Accounts AS Accounts_2 ON dbo.Cheque.AccNo=Accounts_2.AccNo
LEFT JOIN dbo.Makers ON dbo.Cheque.AccNo=dbo.Makers.AccNo
LEFT JOIN dbo.BankAccounts ON dbo.Cheque.BankAccNo = dbo.BankAccounts.AccNo
LEFT JOIN dbo.BankList ON dbo.BankList.BankID = dbo.BankAccounts.BankID
LEFT JOIN dbo.Accounts AS Accounts_1 ON dbo.BankAccounts.AccNo = Accounts_1.AccNo
LEFT JOIN dbo.Vouchers ON dbo.Cheque.BankAccNo=Vouchers.AccNo AND dbo.Cheque.SNo=dbo.Vouchers.CSNo
LEFT JOIN dbo.VoucherInfo ON Vouchers.VchrNO=VoucherInfo.VchrNo
                         
GO

GO

-- ====================================================================================================
-- [17/49] SCRIPT: 19-07-26-13-BalanceTags.sql
-- ====================================================================================================
/*
   Monday, July 20, 202612:58:25 PM
   User: sa
   Server: Asim-PC\SQL2014STD
   Database: SMBI_AWM
   Application: 
*/

/* To prevent any potential data loss issues, you should review this script in detail before running it outside the context of the database designer.*/
BEGIN TRANSACTION
SET QUOTED_IDENTIFIER ON
SET ARITHABORT ON
SET NUMERIC_ROUNDABORT OFF
SET CONCAT_NULL_YIELDS_NULL ON
SET ANSI_NULLS ON
SET ANSI_PADDING ON
SET ANSI_WARNINGS ON
COMMIT
BEGIN TRANSACTION
GO
ALTER TABLE dbo.BalanceTags
	DROP CONSTRAINT DF_BalanceTags_DTEntry
GO
CREATE TABLE dbo.Tmp_BalanceTags
	(
	Sno float(53) NOT NULL,
	UserName varchar(50) NULL,
	DTEntry datetime NULL
	)  ON [PRIMARY]
GO
ALTER TABLE dbo.Tmp_BalanceTags SET (LOCK_ESCALATION = TABLE)
GO
ALTER TABLE dbo.Tmp_BalanceTags ADD CONSTRAINT
	DF_BalanceTags_DTEntry DEFAULT (getdate()) FOR DTEntry
GO
IF EXISTS(SELECT * FROM dbo.BalanceTags)
	 EXEC('INSERT INTO dbo.Tmp_BalanceTags (Sno, UserName, DTEntry)
		SELECT CONVERT(float(53), Sno), UserName, DTEntry FROM dbo.BalanceTags WITH (HOLDLOCK TABLOCKX)')
GO
DROP TABLE dbo.BalanceTags
GO
EXECUTE sp_rename N'dbo.Tmp_BalanceTags', N'BalanceTags', 'OBJECT' 
GO
ALTER TABLE dbo.BalanceTags ADD CONSTRAINT
	PK_BalanceTags PRIMARY KEY CLUSTERED 
	(
	Sno
	) WITH( STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]

GO
COMMIT

GO

-- ====================================================================================================
-- [18/49] SCRIPT: 24-07-26-1-Trial_Balance_SP.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO
/****** Object:  StoredProcedure [dbo].[Trial_Balance_SP]    Script Date: 2/21/2026 4:32:34 PM ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- =============================================
-- Author:		Asim Arif
-- Create date: Feb-2017
-- Description:	Trial Balance (Fastest, Simplest)
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[Trial_Balance_SP] (@DTFrom DATETIME,@DTTo DATETIME,@Code VARCHAR(50)='0')
	
AS
BEGIN
	
	SET NOCOUNT ON;
	
	DECLARE @CodeLength AS INT
	IF ISNULL(@Code,'0')='0'
		SET @CodeLength=0
	ELSE
		SET @CodeLength=LEN(@Code)

	CREATE TABLE #Accs(AccNo VARCHAR(50),Opening_Balance BIGINT,Opening_Debit BIGINT,Opening_Credit BIGINT,Debit BIGINT,Credit BIGINT,Closing_Balance BIGINT,Balance_Debit BIGINT,Balance_Credit BIGINT,EntryType TINYINT,AccType VARCHAR(50))
	CREATE TABLE #Accs_Parent(AccNo VARCHAR(50),Opening_Balance BIGINT,Opening_Debit BIGINT,Opening_Credit BIGINT,Debit BIGINT,Credit BIGINT,Closing_Balance BIGINT,Balance_Debit BIGINT,Balance_Credit BIGINT,EntryType TINYINT,AccType VARCHAR(50))
	CREATE TABLE #Accs_Heads(AccNo VARCHAR(50),Opening_Balance BIGINT,Opening_Debit BIGINT,Opening_Credit BIGINT,Debit BIGINT,Credit BIGINT,Closing_Balance BIGINT,Balance_Debit BIGINT,Balance_Credit BIGINT,EntryType TINYINT,AccType VARCHAR(50))

	INSERT INTO #Accs(AccNo,Opening_Balance,Closing_Balance,Debit,Credit,EntryType,AccType)
		SELECT Accounts.AccNo,ISNULL(TOpening.Balance,Accounts.openbal),ISNULL(TClosing.Balance,Accounts.openbal),TTotal.TotalDebit,TTotal.TotalCredit,0,Accounts.Type FROM Accounts
			LEFT JOIN (SELECT AccNo,Balance FROM Vouchers INNER JOIN (SELECT MAX(SNo) AS MaxSNo FROM Vouchers WHERE VDate<@DTFrom GROUP BY AccNo) T1 ON Vouchers.SNo=T1.MaxSNo) TOpening ON Accounts.AccNo=TOpening.Accno
			LEFT JOIN (SELECT AccNo,Balance FROM Vouchers INNER JOIN (SELECT MAX(SNo) AS MaxSNo FROM Vouchers WHERE VDate<=@DTTo GROUP BY AccNo) T1 ON Vouchers.SNo=T1.MaxSNo) TClosing ON Accounts.AccNo=TClosing.Accno
			LEFT JOIN (SELECT AccNo,SUM(Debit) AS TotalDebit,SUM(Credit) AS TotalCredit FROM Vouchers WHERE VDate BETWEEN @DTFrom AND @DTTo GROUP BY Accno) TTotal ON Accounts.AccNo=TTotal.AccNo
			WHERE Parent=0
			AND (LEFT(Accounts.AccNo,@CodeLength)=@Code OR ISNULL(@Code,'0')='0')
			--AND (Accounts.Account_Type=@Account_Type OR @Account_Type=-1)

	--INSERT INTO #Accs(AccNo,Opening_Debit,Opening_Credit,Debit,Credit,Balance_Debit,Balance_Credit)
	UPDATE #Accs SET	Opening_Debit=CASE WHEN Opening_Balance>=0 THEN Opening_Balance ELSE 0 END,
						Opening_Credit=CASE WHEN Opening_Balance<0 THEN ABS(Opening_Balance) ELSE 0 END,
						Balance_Debit=CASE WHEN Closing_Balance>=0 THEN Closing_Balance ELSE 0 END,
						Balance_Credit=CASE WHEN Closing_Balance<0 THEN ABS(Closing_Balance) ELSE 0 END

	INSERT INTO #Accs_Parent(AccNo,EntryType,AccType)
		SELECT AccNo,1,Accounts.Type FROM Accounts
			WHERE Parent=1
			AND (LEFT(Accounts.AccNo,@CodeLength)=@Code OR ISNULL(@Code,'0')='0')

	UPDATE T1 SET	T1.Opening_Debit=(SELECT SUM(Opening_Debit) FROM #Accs T2 WHERE LEFT(T2.AccNo,LEN(T1.AccNo))=T1.AccNo),
					T1.Opening_Credit=(SELECT SUM(Opening_Credit) FROM #Accs T2 WHERE LEFT(T2.AccNo,LEN(T1.AccNo))=T1.AccNo),
					T1.Balance_Debit=(SELECT SUM(Balance_Debit) FROM #Accs T2 WHERE LEFT(T2.AccNo,LEN(T1.AccNo))=T1.AccNo),
					T1.Balance_Credit=(SELECT SUM(Balance_Credit) FROM #Accs T2 WHERE LEFT(T2.AccNo,LEN(T1.AccNo))=T1.AccNo),
					T1.Debit=(SELECT SUM(Debit) FROM #Accs T2 WHERE LEFT(T2.AccNo,LEN(T1.AccNo))=T1.AccNo),
					T1.Credit=(SELECT SUM(Credit) FROM #Accs T2 WHERE LEFT(T2.AccNo,LEN(T1.AccNo))=T1.AccNo)
		FROM #Accs_Parent T1

	INSERT INTO #Accs_Heads(AccNo,EntryType,AccType)
		SELECT Code,2,Code FROM Heads
		
	UPDATE T1 SET	T1.Opening_Debit=(SELECT SUM(Opening_Debit) FROM #Accs T2 WHERE LEFT(T2.AccNo,2)=T1.AccNo),
					T1.Opening_Credit=(SELECT SUM(Opening_Credit) FROM #Accs T2 WHERE LEFT(T2.AccNo,2)=T1.AccNo),
					T1.Balance_Debit=(SELECT SUM(Balance_Debit) FROM #Accs T2 WHERE LEFT(T2.AccNo,2)=T1.AccNo),
					T1.Balance_Credit=(SELECT SUM(Balance_Credit) FROM #Accs T2 WHERE LEFT(T2.AccNo,2)=T1.AccNo),
					T1.Debit=(SELECT SUM(Debit) FROM #Accs T2 WHERE LEFT(T2.AccNo,2)=T1.AccNo),
					T1.Credit=(SELECT SUM(Credit) FROM #Accs T2 WHERE LEFT(T2.AccNo,2)=T1.AccNo)
		FROM #Accs_Heads T1
		
		
	SELECT * FROM 
	(SELECT #Accs.*,Accounts.AccTitle FROM #Accs INNER JOIN Accounts ON #Accs.AccNo=Accounts.AccNo
	UNION ALL
	SELECT #Accs_Parent.*,Accounts.AccTitle FROM #Accs_Parent INNER JOIN Accounts ON #Accs_Parent.AccNo=Accounts.AccNo
	UNION ALL
	SELECT #Accs_Heads.*,Heads.Head FROM #Accs_Heads INNER JOIN Heads ON #Accs_Heads.AccNo=Heads.Code) TUnioned 
	--WHERE (AccType=@Code OR @Code='0')
	--WHERE (LEFT(TUnioned.AccNo,@CodeLength)=@Code OR @Code IS NULL)

	ORDER BY AccNo
	
	DROP TABLE #Accs
	DROP TABLE #Accs_Parent
	DROP TABLE #Accs_Heads
END

GO

-- ====================================================================================================
-- [19/49] SCRIPT: 24-07-26-2-Trial_Balance_SP_Ex.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  StoredProcedure [dbo].[Trial_Balance_SP] ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- =============================================
-- Author:		Asim Arif
-- Refactored:  Performance Optimized (No Resultset Changes)
-- Create date: Feb-2017
-- Description:	Trial Balance (Fastest, Simplest)
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[Trial_Balance_SP_Ex] (
    @DTFrom DATETIME,
    @DTTo DATETIME,
    @Code VARCHAR(50)='0'
)
AS
BEGIN
    SET NOCOUNT ON;
	
    DECLARE @CodeLength AS INT
    IF ISNULL(@Code,'0') = '0'
        SET @CodeLength = 0
    ELSE
        SET @CodeLength = LEN(@Code)

    -- Single temp table for base accounts (Parent = 0)
    CREATE TABLE #Accs (
        AccNo VARCHAR(50),
        Opening_Balance BIGINT,
        Opening_Debit BIGINT,
        Opening_Credit BIGINT,
        Debit BIGINT,
        Credit BIGINT,
        Closing_Balance BIGINT,
        Balance_Debit BIGINT,
        Balance_Credit BIGINT,
        EntryType TINYINT,
        AccType VARCHAR(50)
    )

    -- 1. Insert and calculate child accounts directly without UPDATE passes
    INSERT INTO #Accs (
        AccNo, Opening_Balance, Closing_Balance,
        Opening_Debit, Opening_Credit,
        Balance_Debit, Balance_Credit,
        Debit, Credit, EntryType, AccType
    )
    SELECT 
        A.AccNo, 
        Base.OpBal, 
        Base.ClBal,
        CASE WHEN Base.OpBal >= 0 THEN Base.OpBal ELSE 0 END,
        CASE WHEN Base.OpBal < 0 THEN ABS(Base.OpBal) ELSE 0 END,
        CASE WHEN Base.ClBal >= 0 THEN Base.ClBal ELSE 0 END,
        CASE WHEN Base.ClBal < 0 THEN ABS(Base.ClBal) ELSE 0 END,
        Tot.TotalDebit,
        Tot.TotalCredit,
        0,
        A.Type
    FROM Accounts A
    CROSS APPLY (
        -- Replaces expensive MAX(SNo) groupings with highly targeted Top 1 index seeks
        SELECT 
            OpBal = ISNULL((SELECT TOP 1 Balance FROM Vouchers V WHERE V.AccNo = A.AccNo AND V.VDate < @DTFrom ORDER BY SNo DESC), A.openbal),
            ClBal = ISNULL((SELECT TOP 1 Balance FROM Vouchers V WHERE V.AccNo = A.AccNo AND V.VDate <= @DTTo ORDER BY SNo DESC), A.openbal)
    ) Base
    OUTER APPLY (
        SELECT SUM(Debit) AS TotalDebit, SUM(Credit) AS TotalCredit 
        FROM Vouchers V 
        WHERE V.AccNo = A.AccNo AND V.VDate BETWEEN @DTFrom AND @DTTo
    ) Tot
    WHERE A.Parent = 0
      AND (LEFT(A.AccNo, @CodeLength) = @Code OR @CodeLength = 0)


    -- 2. Output combined resultset directly (Base + Parents + Heads)
    SELECT 
        A.AccNo, A.Opening_Balance, A.Opening_Debit, A.Opening_Credit, 
        A.Debit, A.Credit, A.Closing_Balance, A.Balance_Debit, A.Balance_Credit, 
        A.EntryType, A.AccType, Acc.AccTitle
    FROM #Accs A
    INNER JOIN Accounts Acc ON A.AccNo = Acc.AccNo

    UNION ALL

    -- Aggregate Parent Accounts (Parent = 1)
    SELECT 
        P.AccNo, 
        CAST(NULL AS BIGINT) AS Opening_Balance,
        SUM(C.Opening_Debit) AS Opening_Debit,
        SUM(C.Opening_Credit) AS Opening_Credit,
        SUM(C.Debit) AS Debit,
        SUM(C.Credit) AS Credit,
        CAST(NULL AS BIGINT) AS Closing_Balance,
        SUM(C.Balance_Debit) AS Balance_Debit,
        SUM(C.Balance_Credit) AS Balance_Credit,
        CAST(1 AS TINYINT) AS EntryType, 
        P.Type AS AccType,
        P.AccTitle
    FROM Accounts P
    LEFT JOIN #Accs C ON LEFT(C.AccNo, LEN(P.AccNo)) = P.AccNo
    WHERE P.Parent = 1
      AND (LEFT(P.AccNo, @CodeLength) = @Code OR @CodeLength = 0)
    GROUP BY P.AccNo, P.Type, P.AccTitle

    UNION ALL

    -- Aggregate Head Accounts
    SELECT 
        H.Code AS AccNo, 
        CAST(NULL AS BIGINT) AS Opening_Balance,
        SUM(C.Opening_Debit) AS Opening_Debit,
        SUM(C.Opening_Credit) AS Opening_Credit,
        SUM(C.Debit) AS Debit,
        SUM(C.Credit) AS Credit,
        CAST(NULL AS BIGINT) AS Closing_Balance,
        SUM(C.Balance_Debit) AS Balance_Debit,
        SUM(C.Balance_Credit) AS Balance_Credit,
        CAST(2 AS TINYINT) AS EntryType, 
        H.Code AS AccType,
        H.Head AS AccTitle
    FROM Heads H
    LEFT JOIN #Accs C ON LEFT(C.AccNo, 2) = H.Code
    GROUP BY H.Code, H.Head

    ORDER BY AccNo
	
    DROP TABLE #Accs
END

GO

-- ====================================================================================================
-- [20/49] SCRIPT: 24-07-26-3-CREATE NONCLUSTERED INDEX [IX_Vouchers_AccNo_SNo].sql
-- ====================================================================================================
CREATE NONCLUSTERED INDEX [IX_Vouchers_AccNo_SNo] 
ON [dbo].[Vouchers] (AccNo, VDate) 
INCLUDE (Debit, Credit, Balance) 
WITH (DROP_EXISTING = ON);

GO

-- ====================================================================================================
-- [21/49] SCRIPT: 24-07-26-4-ChequePrintHistory.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'ChequePrintHistory')
BEGIN
    CREATE TABLE [dbo].[ChequePrintHistory](
        [Sno] [bigint] NULL,
        [Payee] [varchar](500) NULL,
        [PrintDT] [datetime] NULL,
        [Designation] [varchar](255) NULL,
        [Company] [varchar](255) NULL,
        [EntryDT] [datetime] NULL CONSTRAINT [DF_ChequePrintHistory_EntryDT] DEFAULT (getdate()),
        [UserName] [varchar](50) NULL,
        [MachineName] [varchar](50) NULL,
        [EntryID] [int] IDENTITY(1,1) NOT NULL PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

GO

-- ====================================================================================================
-- [22/49] SCRIPT: 25-07-26-1-UPDATE VendOrderDetail.sql
-- ====================================================================================================
UPDATE VendOrderDetail SET CCItem=0 WHERE CCItem IS NULL

GO

-- ====================================================================================================
-- [23/49] SCRIPT: 31-07-26-1-INSERT INTO GeneralData.sql
-- ====================================================================================================
INSERT INTO GeneralData(DataName,DataValue)
	VALUES('Company','IAA')

GO

-- ====================================================================================================
-- [24/49] SCRIPT: 08-08-26-1-WastageTypes.sql
-- ====================================================================================================
-- Replaced by 08-08-26-2-WastageTypes.sql which adds IDENTITY(1,1)
PRINT '  * 08-08-26-1-WastageTypes.sql supersceded by 08-08-26-2-WastageTypes.sql';
GO

GO

-- ====================================================================================================
-- [25/49] SCRIPT: 08-08-26-2-WastageTypes.sql
-- ====================================================================================================
IF COLUMNPROPERTY(OBJECT_ID('dbo.WastageTypes'), 'EntryID', 'IsIdentity') = 1
BEGIN
    PRINT '  * WastageTypes.EntryID is already an identity column. Skipping table rebuild.';
END
ELSE
BEGIN
    EXEC sp_executesql N'/*
   Saturday, August 8, 20267:05:49 PM
   User: sa
   Server: Asim-PC\SQL2014STD
   Database: SMBI_AWM
   Application: 
*/

/* To prevent any potential data loss issues, you should review this script in detail before running it outside the context of the database designer.*/
BEGIN TRANSACTION
SET QUOTED_IDENTIFIER ON
SET ARITHABORT ON
SET NUMERIC_ROUNDABORT OFF
SET CONCAT_NULL_YIELDS_NULL ON
SET ANSI_NULLS ON
SET ANSI_PADDING ON
SET ANSI_WARNINGS ON
COMMIT
BEGIN TRANSACTION
GO
ALTER TABLE dbo.WastageTypes
	DROP CONSTRAINT DF_WastageTypes_Closed
GO
CREATE TABLE dbo.Tmp_WastageTypes
	(
	EntryID int NOT NULL IDENTITY (1, 1),
	WastageName varchar(50) NULL,
	WastageType tinyint NULL,
	Closed bit NULL
	)  ON [PRIMARY]
GO
ALTER TABLE dbo.Tmp_WastageTypes SET (LOCK_ESCALATION = TABLE)
GO
ALTER TABLE dbo.Tmp_WastageTypes ADD CONSTRAINT
	DF_WastageTypes_Closed DEFAULT ((0)) FOR Closed
GO
SET IDENTITY_INSERT dbo.Tmp_WastageTypes ON
GO
IF EXISTS(SELECT * FROM dbo.WastageTypes)
	 EXEC(''INSERT INTO dbo.Tmp_WastageTypes (EntryID, WastageName, WastageType, Closed)
		SELECT EntryID, WastageName, WastageType, Closed FROM dbo.WastageTypes WITH (HOLDLOCK TABLOCKX)'')
GO
SET IDENTITY_INSERT dbo.Tmp_WastageTypes OFF
GO
ALTER TABLE dbo.VendRcvdDetailWastageDetail
	DROP CONSTRAINT FK_VendRcvdDetailWastageDetail_WastageTypes
GO
DROP TABLE dbo.WastageTypes
GO
EXECUTE sp_rename N''dbo.Tmp_WastageTypes'', N''WastageTypes'', ''OBJECT'' 
GO
ALTER TABLE dbo.WastageTypes ADD CONSTRAINT
	PK_WastageTypes PRIMARY KEY CLUSTERED 
	(
	EntryID
	) WITH( STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]

GO
COMMIT
BEGIN TRANSACTION
GO
ALTER TABLE dbo.VendRcvdDetailWastageDetail WITH NOCHECK ADD CONSTRAINT
	FK_VendRcvdDetailWastageDetail_WastageTypes FOREIGN KEY
	(
	Wastage_RefID
	) REFERENCES dbo.WastageTypes
	(
	EntryID
	) ON UPDATE  CASCADE 
	 ON DELETE  CASCADE 
	
GO
ALTER TABLE dbo.VendRcvdDetailWastageDetail SET (LOCK_ESCALATION = TABLE)
GO
COMMIT
';
END
GO

GO

-- ====================================================================================================
-- [26/49] SCRIPT: 24-08-26-1-Users.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='Users' AND COLUMN_NAME='EmpID')
BEGIN
    ALTER TABLE dbo.Users ADD EmpID varchar(50) NULL;
END
GO

GO

-- ====================================================================================================
-- [27/49] SCRIPT: 24-08-26-2-Intraoffice Tables.sql
-- ====================================================================================================
-- ==============================================================================================
-- IntraOffice Communication Suite - Clean Table Creation Script for SMBI_AWM
-- Target: Microsoft SQL Server 2012 / 2014 / 2016 / 2019 / 2022
-- Integrates directly with existing [Departments] (deptid varchar(50)) and [Users] (UserName / EmpID)
-- ==============================================================================================
-- [USE statement stripped for database independence]
GO

-- 1. CHANNELS (Departmental & Custom Group Chat)
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'Channels')
BEGIN
    CREATE TABLE [dbo].[Channels] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Name] NVARCHAR(200) NOT NULL,
        [Description] NVARCHAR(1000) NULL,
        [DepartmentId] VARCHAR(50) NULL,
        [IsPrivate] BIT NOT NULL DEFAULT 0,
        [IsActive] BIT NOT NULL DEFAULT 1,
        [CreatedBy] NVARCHAR(100) NOT NULL,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );
    CREATE NONCLUSTERED INDEX [IX_Channels_DepartmentId] ON [dbo].[Channels]([DepartmentId]);
    CREATE NONCLUSTERED INDEX [IX_Channels_CreatedBy] ON [dbo].[Channels]([CreatedBy]);
    PRINT 'Created table: Channels';
END
GO

-- 2. CHANNEL MEMBERS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'ChannelMembers')
BEGIN
    CREATE TABLE [dbo].[ChannelMembers] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [ChannelId] INT NOT NULL,
        [UserId] NVARCHAR(100) NOT NULL,
        [IsAdmin] BIT NOT NULL DEFAULT 0,
        [JoinedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_ChannelMembers_Channels] FOREIGN KEY ([ChannelId]) REFERENCES [dbo].[Channels]([Id]) ON DELETE CASCADE
    );
    CREATE UNIQUE NONCLUSTERED INDEX [IX_ChannelMembers_ChannelId_UserId] ON [dbo].[ChannelMembers]([ChannelId], [UserId]);
    CREATE NONCLUSTERED INDEX [IX_ChannelMembers_UserId] ON [dbo].[ChannelMembers]([UserId]);
    PRINT 'Created table: ChannelMembers';
END
GO

-- 3. MESSAGES (Direct 1-on-1 & Channel Messages)
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'Messages')
BEGIN
    CREATE TABLE [dbo].[Messages] (
        [Id] BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [ChannelId] INT NULL,
        [SenderId] NVARCHAR(100) NOT NULL,
        [ReceiverId] NVARCHAR(100) NULL,
        [Content] NVARCHAR(MAX) NOT NULL,
        [MessageType] INT NOT NULL DEFAULT 0, -- 0=Text, 1=File, 2=Audio/Voice, 3=System
        [IsRead] BIT NOT NULL DEFAULT 0,
        [IsDeleted] BIT NOT NULL DEFAULT 0,
        [ParentMessageId] BIGINT NULL,
        [SentAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [EditedAt] DATETIME2 NULL,
        CONSTRAINT [FK_Messages_Channels] FOREIGN KEY ([ChannelId]) REFERENCES [dbo].[Channels]([Id]) ON DELETE SET NULL,
        CONSTRAINT [FK_Messages_ParentMessage] FOREIGN KEY ([ParentMessageId]) REFERENCES [dbo].[Messages]([Id])
    );
    CREATE NONCLUSTERED INDEX [IX_Messages_ChannelId_SentAt] ON [dbo].[Messages]([ChannelId], [SentAt] DESC);
    CREATE NONCLUSTERED INDEX [IX_Messages_Sender_Receiver] ON [dbo].[Messages]([SenderId], [ReceiverId], [SentAt] DESC);
    CREATE NONCLUSTERED INDEX [IX_Messages_ParentMessageId] ON [dbo].[Messages]([ParentMessageId]);
    PRINT 'Created table: Messages';
END
GO

-- 4. MESSAGE ATTACHMENTS (Images, Documents, Voice Notes)
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'MessageAttachments')
BEGIN
    CREATE TABLE [dbo].[MessageAttachments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [MessageId] BIGINT NOT NULL,
        [FileName] NVARCHAR(510) NOT NULL,
        [FilePath] NVARCHAR(1000) NOT NULL,
        [FileSize] BIGINT NOT NULL DEFAULT 0,
        [ContentType] NVARCHAR(200) NULL,
        [UploadedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_MessageAttachments_Messages] FOREIGN KEY ([MessageId]) REFERENCES [dbo].[Messages]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_MessageAttachments_MessageId] ON [dbo].[MessageAttachments]([MessageId]);
    PRINT 'Created table: MessageAttachments';
END
GO

-- 5. ANNOUNCEMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'Announcements')
BEGIN
    CREATE TABLE [dbo].[Announcements] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Title] NVARCHAR(400) NOT NULL,
        [Content] NVARCHAR(MAX) NOT NULL,
        [Priority] INT NOT NULL DEFAULT 0, -- 0=Normal, 1=Important, 2=Critical
        [CreatedBy] NVARCHAR(100) NOT NULL,
        [DepartmentId] VARCHAR(50) NULL,
        [IsPinned] BIT NOT NULL DEFAULT 0,
        [IsActive] BIT NOT NULL DEFAULT 1,
        [IsAcknowledged] BIT NOT NULL DEFAULT 0,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [UpdatedAt] DATETIME2 NULL,
        [ExpiresAt] DATETIME2 NULL
    );
    CREATE NONCLUSTERED INDEX [IX_Announcements_CreatedBy] ON [dbo].[Announcements]([CreatedBy]);
    CREATE NONCLUSTERED INDEX [IX_Announcements_DepartmentId] ON [dbo].[Announcements]([DepartmentId]);
    CREATE NONCLUSTERED INDEX [IX_Announcements_CreatedAt] ON [dbo].[Announcements]([CreatedAt] DESC);
    PRINT 'Created table: Announcements';
END
GO

-- 6. ANNOUNCEMENT ATTACHMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'AnnouncementAttachments')
BEGIN
    CREATE TABLE [dbo].[AnnouncementAttachments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [AnnouncementId] INT NOT NULL,
        [FileName] NVARCHAR(MAX) NOT NULL,
        [FilePath] NVARCHAR(MAX) NOT NULL,
        [FileSize] BIGINT NOT NULL,
        [ContentType] NVARCHAR(MAX) NULL,
        [UploadedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_AnnouncementAttachments_Announcements] FOREIGN KEY ([AnnouncementId]) REFERENCES [dbo].[Announcements]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_AnnouncementAttachments_AnnouncementId] ON [dbo].[AnnouncementAttachments]([AnnouncementId]);
    PRINT 'Created table: AnnouncementAttachments';
END
GO

-- 7. ANNOUNCEMENT ACKNOWLEDGMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'AnnouncementAcknowledgments')
BEGIN
    CREATE TABLE [dbo].[AnnouncementAcknowledgments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [AnnouncementId] INT NOT NULL,
        [UserId] NVARCHAR(100) NOT NULL,
        [AcknowledgedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_AnnouncementAcknowledgments_Announcements] FOREIGN KEY ([AnnouncementId]) REFERENCES [dbo].[Announcements]([Id]) ON DELETE CASCADE
    );
    CREATE UNIQUE NONCLUSTERED INDEX [IX_AnnouncementAcknowledgments_Announcement_User] ON [dbo].[AnnouncementAcknowledgments]([AnnouncementId], [UserId]);
    PRINT 'Created table: AnnouncementAcknowledgments';
END
GO

-- 8. TASK ITEMS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'TaskItems')
BEGIN
    CREATE TABLE [dbo].[TaskItems] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Title] NVARCHAR(400) NOT NULL,
        [Description] NVARCHAR(MAX) NULL,
        [AssignedTo] NVARCHAR(100) NULL,
        [AssignedBy] NVARCHAR(100) NOT NULL,
        [DepartmentId] VARCHAR(50) NULL,
        [Priority] INT NOT NULL DEFAULT 1, -- 0=Low, 1=Normal, 2=High, 3=Urgent
        [Status] INT NOT NULL DEFAULT 0,   -- 0=Pending, 1=InProgress, 2=Completed, 3=Cancelled
        [DueDate] DATETIME2 NULL,
        [WhatsAppMessageSent] BIT NOT NULL DEFAULT 0,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [UpdatedAt] DATETIME2 NULL,
        [CompletedAt] DATETIME2 NULL
    );
    CREATE NONCLUSTERED INDEX [IX_TaskItems_AssignedTo] ON [dbo].[TaskItems]([AssignedTo]);
    CREATE NONCLUSTERED INDEX [IX_TaskItems_AssignedBy] ON [dbo].[TaskItems]([AssignedBy]);
    CREATE NONCLUSTERED INDEX [IX_TaskItems_Status] ON [dbo].[TaskItems]([Status]);
    CREATE NONCLUSTERED INDEX [IX_TaskItems_DepartmentId] ON [dbo].[TaskItems]([DepartmentId]);
    PRINT 'Created table: TaskItems';
END
GO

-- 9. TASK COMMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'TaskComments')
BEGIN
    CREATE TABLE [dbo].[TaskComments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [TaskId] INT NOT NULL,
        [UserId] NVARCHAR(100) NOT NULL,
        [Content] NVARCHAR(MAX) NOT NULL,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_TaskComments_TaskItems] FOREIGN KEY ([TaskId]) REFERENCES [dbo].[TaskItems]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_TaskComments_TaskId] ON [dbo].[TaskComments]([TaskId]);
    PRINT 'Created table: TaskComments';
END
GO

-- 10. TASK ATTACHMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'TaskAttachments')
BEGIN
    CREATE TABLE [dbo].[TaskAttachments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [TaskId] INT NOT NULL,
        [FileName] NVARCHAR(510) NOT NULL,
        [FilePath] NVARCHAR(1000) NOT NULL,
        [FileSize] BIGINT NOT NULL DEFAULT 0,
        [ContentType] NVARCHAR(200) NULL,
        [UploadedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_TaskAttachments_TaskItems] FOREIGN KEY ([TaskId]) REFERENCES [dbo].[TaskItems]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_TaskAttachments_TaskId] ON [dbo].[TaskAttachments]([TaskId]);
    PRINT 'Created table: TaskAttachments';
END
GO

-- 11. USER PRESENCE (Real-time Online Status via SignalR)
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'UserPresences')
BEGIN
    CREATE TABLE [dbo].[UserPresences] (
        [UserId] NVARCHAR(100) NOT NULL PRIMARY KEY,
        [Status] INT NOT NULL DEFAULT 0, -- 0=Offline, 1=Online, 2=Away, 3=Busy
        [LastSeen] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [ConnectionId] NVARCHAR(400) NULL
    );
    PRINT 'Created table: UserPresences';
END
GO

-- 12. MEETINGS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'Meetings')
BEGIN
    CREATE TABLE [dbo].[Meetings] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Title] NVARCHAR(400) NOT NULL,
        [OrganizerId] NVARCHAR(100) NOT NULL,
        [MeetingUrl] NVARCHAR(1000) NULL,
        [ScheduledStartTime] DATETIME2 NOT NULL,
        [ScheduledEndTime] DATETIME2 NULL,
        [Status] INT NOT NULL DEFAULT 0, -- 0=Scheduled, 1=InProgress, 2=Completed, 3=Cancelled
        [MeetingMinutes] NVARCHAR(MAX) NULL,
        [IsReminderSent] BIT NOT NULL DEFAULT 0,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );
    CREATE NONCLUSTERED INDEX [IX_Meetings_OrganizerId] ON [dbo].[Meetings]([OrganizerId]);
    CREATE NONCLUSTERED INDEX [IX_Meetings_ScheduledStartTime] ON [dbo].[Meetings]([ScheduledStartTime]);
    PRINT 'Created table: Meetings';
END
GO

-- 13. MEETING PARTICIPANTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'MeetingParticipants')
BEGIN
    CREATE TABLE [dbo].[MeetingParticipants] (
        [MeetingId] INT NOT NULL,
        [UserId] NVARCHAR(100) NOT NULL,
        [HasAttended] BIT NOT NULL DEFAULT 0,
        CONSTRAINT [PK_MeetingParticipants] PRIMARY KEY ([MeetingId], [UserId]),
        CONSTRAINT [FK_MeetingParticipants_Meetings] FOREIGN KEY ([MeetingId]) REFERENCES [dbo].[Meetings]([Id]) ON DELETE CASCADE
    );
    PRINT 'Created table: MeetingParticipants';
END
GO

-- 14. MINUTE TYPES
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'MinuteTypes')
BEGIN
    CREATE TABLE [dbo].[MinuteTypes] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Name] NVARCHAR(200) NOT NULL,
        [IsActive] BIT NOT NULL DEFAULT 1,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );
    PRINT 'Created table: MinuteTypes';
END
GO

-- 15. MINUTE APPROVALS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'MinuteApprovals')
BEGIN
    CREATE TABLE [dbo].[MinuteApprovals] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Date] DATETIME2 NOT NULL,
        [No] NVARCHAR(100) NOT NULL,
        [Type] NVARCHAR(100) NOT NULL,
        [Subject] NVARCHAR(MAX) NOT NULL,
        [Points] NVARCHAR(MAX) NOT NULL,
        [ForwardToUserId] NVARCHAR(100) NULL,
        [Currency] NVARCHAR(20) NULL,
        [TotalAmount] DECIMAL(18,2) NULL,
        [AdvancePercentage] DECIMAL(5,2) NULL,
        [AdvanceAmount] DECIMAL(18,2) NULL,
        [IsUrgent] BIT NOT NULL DEFAULT 0,
        [CloseByInitiator] BIT NOT NULL DEFAULT 0,
        [CreatedByUserId] NVARCHAR(100) NOT NULL,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [Status] NVARCHAR(100) NOT NULL DEFAULT 'Pending',
        [SignaturePath] NVARCHAR(MAX) NULL,
        [PurchaseOrderValue] DECIMAL(18,2) NULL,
        [PurchaseAdvanceRecommend] DECIMAL(18,2) NULL,
        [PurchaseApprovedAmount] DECIMAL(18,2) NULL,
        [RequestedStockQty] DECIMAL(18,2) NULL,
        [CurrentStockQty] DECIMAL(18,2) NULL,
        [ApprovedStockQty] DECIMAL(18,2) NULL,
        [HRLeaveType] NVARCHAR(510) NULL,
        [FinancialType] NVARCHAR(510) NULL
    );
    CREATE NONCLUSTERED INDEX [IX_MinuteApprovals_CreatedByUserId] ON [dbo].[MinuteApprovals]([CreatedByUserId]);
    CREATE NONCLUSTERED INDEX [IX_MinuteApprovals_ForwardToUserId] ON [dbo].[MinuteApprovals]([ForwardToUserId]);
    CREATE NONCLUSTERED INDEX [IX_MinuteApprovals_Date] ON [dbo].[MinuteApprovals]([Date] DESC);
    PRINT 'Created table: MinuteApprovals';
END
GO

-- 16. MINUTE ATTACHMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'MinuteAttachments')
BEGIN
    CREATE TABLE [dbo].[MinuteAttachments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [MinuteApprovalId] INT NOT NULL,
        [FileName] NVARCHAR(510) NOT NULL,
        [FilePath] NVARCHAR(1000) NOT NULL,
        [FileSize] BIGINT NOT NULL DEFAULT 0,
        [ContentType] NVARCHAR(200) NULL,
        [UploadedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_MinuteAttachments_MinuteApprovals] FOREIGN KEY ([MinuteApprovalId]) REFERENCES [dbo].[MinuteApprovals]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_MinuteAttachments_MinuteApprovalId] ON [dbo].[MinuteAttachments]([MinuteApprovalId]);
    PRINT 'Created table: MinuteAttachments';
END
GO

-- 17. MINUTE WORKFLOW HISTORIES
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'MinuteWorkflowHistories')
BEGIN
    CREATE TABLE [dbo].[MinuteWorkflowHistories] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [MinuteApprovalId] INT NOT NULL,
        [UserId] NVARCHAR(100) NOT NULL,
        [ActionTaken] NVARCHAR(100) NOT NULL,
        [Remarks] NVARCHAR(MAX) NULL,
        [SignaturePath] NVARCHAR(MAX) NULL,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_MinuteWorkflowHistories_MinuteApprovals] FOREIGN KEY ([MinuteApprovalId]) REFERENCES [dbo].[MinuteApprovals]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_MinuteWorkflowHistories_MinuteApprovalId] ON [dbo].[MinuteWorkflowHistories]([MinuteApprovalId]);
    PRINT 'Created table: MinuteWorkflowHistories';
END
GO

-- 18. WORKFLOW TEMPLATES
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'WorkflowTemplates')
BEGIN
    CREATE TABLE [dbo].[WorkflowTemplates] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [Name] NVARCHAR(400) NOT NULL,
        [Description] NVARCHAR(MAX) NULL,
        [RequestType] NVARCHAR(200) NOT NULL,
        [IsActive] BIT NOT NULL DEFAULT 1,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [UpdatedAt] DATETIME2 NULL
    );
    PRINT 'Created table: WorkflowTemplates';
END
GO

-- 19. WORKFLOW STEPS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'WorkflowSteps')
BEGIN
    CREATE TABLE [dbo].[WorkflowSteps] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [WorkflowTemplateId] INT NOT NULL,
        [StepOrder] INT NOT NULL,
        [StepName] NVARCHAR(MAX) NOT NULL,
        [ApproverType] INT NOT NULL, -- 0=Manager, 1=Role, 2=SpecificUser
        [SpecificUserId] NVARCHAR(100) NULL,
        [RoleName] NVARCHAR(MAX) NULL,
        [RequiredAction] INT NOT NULL,
        [SLAHours] INT NOT NULL DEFAULT 24,
        CONSTRAINT [FK_WorkflowSteps_WorkflowTemplates] FOREIGN KEY ([WorkflowTemplateId]) REFERENCES [dbo].[WorkflowTemplates]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_WorkflowSteps_WorkflowTemplateId] ON [dbo].[WorkflowSteps]([WorkflowTemplateId]);
    PRINT 'Created table: WorkflowSteps';
END
GO

-- 20. APPROVAL REQUESTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'ApprovalRequests')
BEGIN
    CREATE TABLE [dbo].[ApprovalRequests] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [RequestNumber] NVARCHAR(100) NOT NULL,
        [Title] NVARCHAR(MAX) NOT NULL,
        [Description] NVARCHAR(MAX) NULL,
        [WorkflowTemplateId] INT NOT NULL,
        [RequesterId] NVARCHAR(100) NOT NULL,
        [DepartmentId] VARCHAR(50) NULL,
        [Priority] INT NOT NULL DEFAULT 1,
        [Status] INT NOT NULL DEFAULT 0,
        [RequestedDate] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [EffectiveDate] DATETIME2 NULL,
        [Amount] DECIMAL(18,2) NULL,
        [CostCenter] NVARCHAR(MAX) NULL,
        [Project] NVARCHAR(MAX) NULL,
        [CurrentStepOrder] INT NOT NULL DEFAULT 1,
        CONSTRAINT [FK_ApprovalRequests_WorkflowTemplates] FOREIGN KEY ([WorkflowTemplateId]) REFERENCES [dbo].[WorkflowTemplates]([Id])
    );
    CREATE NONCLUSTERED INDEX [IX_ApprovalRequests_RequesterId] ON [dbo].[ApprovalRequests]([RequesterId]);
    CREATE NONCLUSTERED INDEX [IX_ApprovalRequests_WorkflowTemplateId] ON [dbo].[ApprovalRequests]([WorkflowTemplateId]);
    CREATE NONCLUSTERED INDEX [IX_ApprovalRequests_DepartmentId] ON [dbo].[ApprovalRequests]([DepartmentId]);
    PRINT 'Created table: ApprovalRequests';
END
GO

-- 21. APPROVAL REQUEST ATTACHMENTS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'ApprovalRequestAttachments')
BEGIN
    CREATE TABLE [dbo].[ApprovalRequestAttachments] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [ApprovalRequestId] INT NOT NULL,
        [FileName] NVARCHAR(MAX) NOT NULL,
        [FilePath] NVARCHAR(MAX) NOT NULL,
        [FileSize] BIGINT NOT NULL,
        [ContentType] NVARCHAR(MAX) NULL,
        [UploadedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CONSTRAINT [FK_ApprovalRequestAttachments_ApprovalRequests] FOREIGN KEY ([ApprovalRequestId]) REFERENCES [dbo].[ApprovalRequests]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_ApprovalRequestAttachments_ApprovalRequestId] ON [dbo].[ApprovalRequestAttachments]([ApprovalRequestId]);
    PRINT 'Created table: ApprovalRequestAttachments';
END
GO

-- 22. APPROVAL REQUEST HISTORIES
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'ApprovalRequestHistories')
BEGIN
    CREATE TABLE [dbo].[ApprovalRequestHistories] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [ApprovalRequestId] INT NOT NULL,
        [StepOrder] INT NOT NULL,
        [ActionTaken] INT NOT NULL,
        [ActionById] NVARCHAR(100) NOT NULL,
        [ActionDate] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [Comments] NVARCHAR(MAX) NULL,
        CONSTRAINT [FK_ApprovalRequestHistories_ApprovalRequests] FOREIGN KEY ([ApprovalRequestId]) REFERENCES [dbo].[ApprovalRequests]([Id]) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX [IX_ApprovalRequestHistories_ApprovalRequestId] ON [dbo].[ApprovalRequestHistories]([ApprovalRequestId]);
    PRINT 'Created table: ApprovalRequestHistories';
END
GO

-- 23. APPROVAL DELEGATIONS
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'ApprovalDelegations')
BEGIN
    CREATE TABLE [dbo].[ApprovalDelegations] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [DelegatorId] NVARCHAR(100) NOT NULL,
        [DelegateeId] NVARCHAR(100) NOT NULL,
        [StartDate] DATETIME2 NOT NULL,
        [EndDate] DATETIME2 NOT NULL,
        [IsActive] BIT NOT NULL DEFAULT 1,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );
    CREATE NONCLUSTERED INDEX [IX_ApprovalDelegations_DelegatorId] ON [dbo].[ApprovalDelegations]([DelegatorId]);
    CREATE NONCLUSTERED INDEX [IX_ApprovalDelegations_DelegateeId] ON [dbo].[ApprovalDelegations]([DelegateeId]);
    PRINT 'Created table: ApprovalDelegations';
END
GO

-- 24. STICKY NOTES
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'StickyNotes')
BEGIN
    CREATE TABLE [dbo].[StickyNotes] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [UserId] NVARCHAR(100) NOT NULL,
        [Content] NVARCHAR(MAX) NOT NULL,
        [Color] NVARCHAR(100) NOT NULL DEFAULT '#fffa65',
        [XPos] INT NOT NULL DEFAULT 100,
        [YPos] INT NOT NULL DEFAULT 100,
        [ReminderTime] DATETIME2 NULL,
        [IsReminderSent] BIT NOT NULL DEFAULT 0,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );
    CREATE NONCLUSTERED INDEX [IX_StickyNotes_UserId] ON [dbo].[StickyNotes]([UserId]);
    PRINT 'Created table: StickyNotes';
END
GO

-- 25. GAME SCORES
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'GameScores')
BEGIN
    CREATE TABLE [dbo].[GameScores] (
        [Id] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [UserId] NVARCHAR(100) NOT NULL,
        [GameName] NVARCHAR(200) NOT NULL,
        [Score] INT NOT NULL,
        [PlayedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );
    CREATE NONCLUSTERED INDEX [IX_GameScores_UserId] ON [dbo].[GameScores]([UserId]);
    PRINT 'Created table: GameScores';
END
GO

-- 26. DEFAULT SEED DATA (Minute Types)
IF NOT EXISTS (SELECT * FROM [dbo].[MinuteTypes] WHERE [Name] = 'General Memo')
BEGIN
    INSERT INTO [dbo].[MinuteTypes] ([Name]) VALUES 
    ('General Memo'),
    ('Purchase Approval'),
    ('Leave Request'),
    ('Financial Clearance'),
    ('Store & Inventory Request');
    PRINT 'Seeded default MinuteTypes';
END
GO

PRINT '==============================================================================================';
PRINT 'IntraOffice clean tables created successfully on SMBI_AWM!';
PRINT '==============================================================================================';
GO

GO

-- ====================================================================================================
-- [28/49] SCRIPT: 25-09-26-1-User_Roles.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  Table [dbo].[User_Roles]    Script Date: 9/25/2026 1:17:09 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'User_Roles')
CREATE TABLE [dbo].[User_Roles](
	[User_Role] [varchar](50) NOT NULL,
 CONSTRAINT [PK_User_Roles] PRIMARY KEY CLUSTERED 
(
	[User_Role] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY]
GO

GO

-- ====================================================================================================
-- [29/49] SCRIPT: 25-09-26-2-INSERT INTO User_Roles.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM User_Roles WHERE User_Role = 'Stock')
INSERT INTO User_Roles(User_Role)
VALUES ('Stock')
	,('PPC')
	,('Purchaser')

GO

-- ====================================================================================================
-- [30/49] SCRIPT: 25-09-26-3-Users_User_Roles.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Users_User_Roles')
BEGIN
    CREATE TABLE [dbo].[Users_User_Roles](
        [EntryID] [int] IDENTITY(1,1) NOT NULL PRIMARY KEY CLUSTERED ([EntryID]),
        [UserID] [int] NOT NULL,
        [User_Role] [varchar](50) NOT NULL,
        CONSTRAINT [FK_Users_User_Roles_User_Roles] FOREIGN KEY([User_Role]) REFERENCES [dbo].[User_Roles] ([User_Role]) ON UPDATE CASCADE ON DELETE CASCADE,
        CONSTRAINT [FK_Users_User_Roles_Users] FOREIGN KEY([UserID]) REFERENCES [dbo].[Users] ([UserID]) ON UPDATE CASCADE ON DELETE CASCADE
    );
END
GO

GO

-- ====================================================================================================
-- [31/49] SCRIPT: 26-09-26-1-Users.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='Users' AND COLUMN_NAME='IntraOfficeMainLink')
BEGIN
    ALTER TABLE dbo.Users ADD IntraOfficeMainLink bit NOT NULL CONSTRAINT DF_Users_IntraOfficeMainLink DEFAULT 0;
END
GO

GO

-- ====================================================================================================
-- [32/49] SCRIPT: 26-09-26-2-Hub_Names.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  Table [dbo].[Hub_Names]    Script Date: 9/26/2026 11:19:56 AM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Hub_Names')
CREATE TABLE [dbo].[Hub_Names](
	[Hub_Name] [varchar](50) NOT NULL,
 CONSTRAINT [PK_Hub_Names] PRIMARY KEY CLUSTERED 
(
	[Hub_Name] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY]
GO

GO

-- ====================================================================================================
-- [33/49] SCRIPT: 26-09-26-3-INSERT INTO Hub_Names.sql
-- ====================================================================================================
INSERT INTO Hub_Names(Hub_Name)
SELECT DISTINCT Hub_Name FROM ProcessGroupsProcesses WHERE Hub_Name IS NOT NULL AND Hub_Name <> '' AND Hub_Name NOT IN (SELECT Hub_Name FROM Hub_Names);
GO

GO

-- ====================================================================================================
-- [34/49] SCRIPT: 26-09-26-4-PPC_Order_Planning_Master.sql
-- ====================================================================================================
-- 1. PPC Order Planning Master
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'PPC_Order_Planning_Master')
BEGIN
    CREATE TABLE [dbo].[PPC_Order_Planning_Master] (
        [OrderNo] VARCHAR(50) NOT NULL PRIMARY KEY,
        [PlannedBy] NVARCHAR(100) NOT NULL,
        [PlannedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [Status] VARCHAR(20) NOT NULL DEFAULT 'Planned', -- 'Draft', 'Planned', 'InExecution'
        [Notes] NVARCHAR(500) NULL,
        CONSTRAINT [FK_PpcPlanningMaster_OrderNo] FOREIGN KEY ([OrderNo]) REFERENCES [dbo].[FCustomerOrders] ([OrderNo]) ON DELETE CASCADE
    );
END

-- 2. PPC Item Planning (Overall Item Summary: Order Qty, Stock Qty, Total Purchase Qty, Production Qty)
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'PPC_Order_Item_Planning')
BEGIN
    CREATE TABLE [dbo].[PPC_Order_Item_Planning] (
        [EntryID] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [OrderNo] VARCHAR(50) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [OrderQty] INT NOT NULL,
        [StockQty] INT NOT NULL DEFAULT 0,              -- Planned stock quantity to issue
        [TotalPurchaseQty] INT NOT NULL DEFAULT 0,      -- Sum of all purchase splits
        [ProductionQty] INT NOT NULL DEFAULT 0,         -- Remaining quantity to manufacture in hubs
        [Remarks] NVARCHAR(250) NULL,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [CreatedBy] NVARCHAR(100) NOT NULL,
        CONSTRAINT [FK_PpcItemPlanning_OrderNo] FOREIGN KEY ([OrderNo]) REFERENCES [dbo].[FCustomerOrders] ([OrderNo]) ON DELETE CASCADE
    );

    CREATE NONCLUSTERED INDEX [IX_PpcItemPlanning_Order_Item] 
    ON [dbo].[PPC_Order_Item_Planning] ([OrderNo], [ItemID]);
END

-- 3. PPC Item Purchases (Supports MULTIPLE purchase splits per item)
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'PPC_Order_Item_Purchases')
BEGIN
    CREATE TABLE [dbo].[PPC_Order_Item_Purchases] (
        [EntryID] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [OrderNo] VARCHAR(50) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [ProcessID] INT NOT NULL,                       -- From Processes_Purchase / ItemProcesses
        [VendID] INT NULL,                              -- Maker from VendAssItems (optional)
        [PurchaseQty] INT NOT NULL,
        [PurchaseRate] FLOAT NULL DEFAULT 0,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [CreatedBy] NVARCHAR(100) NOT NULL,
        CONSTRAINT [FK_PpcItemPurchases_OrderNo] FOREIGN KEY ([OrderNo]) REFERENCES [dbo].[FCustomerOrders] ([OrderNo]) ON DELETE CASCADE
    );

    CREATE NONCLUSTERED INDEX [IX_PpcItemPurchases_Order_Item] 
    ON [dbo].[PPC_Order_Item_Purchases] ([OrderNo], [ItemID]);
END

-- 4. PPC Item Hub Schedules (Stores Start Date and End Date per Item Hub)
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'PPC_Order_Item_Hub_Schedules')
BEGIN
    CREATE TABLE [dbo].[PPC_Order_Item_Hub_Schedules] (
        [EntryID] INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [OrderNo] VARCHAR(50) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [Hub_Name] VARCHAR(50) NOT NULL,
        [PlannedQty] INT NOT NULL DEFAULT 0,
        [StartDate] DATETIME NOT NULL,
        [EndDate] DATETIME NOT NULL,
        [CreatedAt] DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        [CreatedBy] NVARCHAR(100) NOT NULL,
        CONSTRAINT [FK_PpcHubSchedules_OrderNo] FOREIGN KEY ([OrderNo]) REFERENCES [dbo].[FCustomerOrders] ([OrderNo]) ON DELETE CASCADE
    );

    CREATE NONCLUSTERED INDEX [IX_PpcHubSchedules_Order_Item] 
    ON [dbo].[PPC_Order_Item_Hub_Schedules] ([OrderNo], [ItemID]);
END

GO

-- ====================================================================================================
-- [35/49] SCRIPT: 26-09-26-5-ProcessGroup_Hub_Supervisors.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'ProcessGroup_Hub_Supervisors')
BEGIN
    CREATE TABLE [dbo].[ProcessGroup_Hub_Supervisors](
        [GroupID] [int] NOT NULL,
        [Hub_Name] [varchar](50) NOT NULL,
        [UserID] [int] NOT NULL,
        [UserName] [nvarchar](100) NOT NULL,
        [AssignedAt] [datetime2](7) NOT NULL DEFAULT (getdate()),
        CONSTRAINT [PK_ProcessGroup_Hub_Supervisors] PRIMARY KEY CLUSTERED ([GroupID] ASC, [Hub_Name] ASC, [UserID] ASC),
        CONSTRAINT [FK_PG_HubSupervisors_HubNames] FOREIGN KEY([Hub_Name]) REFERENCES [dbo].[Hub_Names] ([Hub_Name]) ON UPDATE CASCADE,
        CONSTRAINT [FK_PG_HubSupervisors_ProcessGroups] FOREIGN KEY([GroupID]) REFERENCES [dbo].[ProcessGroups] ([EntryID]) ON DELETE CASCADE,
        CONSTRAINT [FK_PG_HubSupervisors_Users] FOREIGN KEY([UserID]) REFERENCES [dbo].[Users] ([UserID])
    );
END
GO

GO

-- ====================================================================================================
-- [36/49] SCRIPT: 26-09-26-6-TaskItems.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('TaskItems') AND name = 'SourceEntityType')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [SourceEntityType] NVARCHAR(50) NULL;
    ALTER TABLE [dbo].[TaskItems] ADD [SourceEntityRefId] NVARCHAR(100) NULL;
    ALTER TABLE [dbo].[TaskItems] ADD [TargetRole] NVARCHAR(50) NULL;
    ALTER TABLE [dbo].[TaskItems] ADD [CompletedBy] NVARCHAR(100) NULL;
    ALTER TABLE [dbo].[TaskItems] ADD [ActionUrl] NVARCHAR(300) NULL;
    CREATE NONCLUSTERED INDEX [IX_TaskItems_SourceEntity] ON [dbo].[TaskItems]([SourceEntityType], [SourceEntityRefId]);
    CREATE NONCLUSTERED INDEX [IX_TaskItems_TargetRole_Status] ON [dbo].[TaskItems]([TargetRole], [Status]);
    PRINT 'Added workflow columns to TaskItems';
END
GO

GO

-- ====================================================================================================
-- [37/49] SCRIPT: 26-09-26-7-VFOrderList.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

CREATE OR ALTER VIEW [dbo].[VFOrderList]
AS
SELECT     dbo.FCustomerOrders.OrderNo, dbo.FCustomerOrders.DT, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.F_OrderAmt(dbo.FCustomerOrders.OrderNo, 0) AS OrderAmt, 
                      dbo.ForeignCustomers.Curr, dbo.VFOrderTotalQty.TotalInvQty, dbo.VFOrderTotalQty.TotalOrderQty, dbo.FCustomerOrders.DeliveryDT, dbo.FCustomerOrders.CompanyRefID, 
                      dbo.Companies.CompanyName, dbo.VUnshippedOrderList.OrderNo AS UnshippedOrderNo, TotalShipped.TotalShippedQty, dbo.VCurrencyExchangeRates.ExchRate, 
                      dbo.FCustomerOrders.InternalRefNo, ROUND(dbo.VFOrderTotalQty.TotalWeight, 2) AS TotalWeight, TotalShipped.TotalShippedAmt, ISNULL(dbo.FCustomerFinalOrders.Cancelled, 0) AS Cancelled, 
                      TotalQuantities.TotalArticles, dbo.FCustomerFinalOrders.Remarks, TotalShipped.ShippedItemCount, TotalShipped.ShippedItemQty, TotalShipped.PartiallyShippedItemCount, 
                      TotalShipped.PartiallyShippedItemQty, TotalShipped.TotalBalanceQty, dbo.FCustomerOrders.OrderType, T1.TotalPlannedQty, dbo.FCustomerOrders.OrderPlanApproved
                      ,dbo.ForeignCustomers.LateOrderAlerts
                      ,ISNULL(dbo.FCustomerOrders.Authorized, 0) AS Authorized
                      ,dbo.FCustomerOrders.AuthorizedBy
                      ,dbo.FCustomerOrders.AuthorizedDT
FROM         dbo.FCustomerOrders INNER JOIN
                      dbo.ForeignCustomers ON dbo.FCustomerOrders.CustCode = dbo.ForeignCustomers.CustCode AND dbo.FCustomerOrders.Country = dbo.ForeignCustomers.Country INNER JOIN
                      dbo.VFOrderTotalQty ON dbo.FCustomerOrders.OrderNo = dbo.VFOrderTotalQty.OrderNo INNER JOIN
                      dbo.Companies ON dbo.FCustomerOrders.CompanyRefID = dbo.Companies.EntryID LEFT OUTER JOIN
                      dbo.VUnshippedOrderList ON dbo.FCustomerOrders.OrderNo = dbo.VUnshippedOrderList.OrderNo INNER JOIN
                          (SELECT     OrderNo, SUM(Qty) AS TotalOrderQty, COUNT(*) AS TotalArticles
                            FROM          dbo.FOrderItems
                            GROUP BY OrderNo) AS TotalQuantities ON dbo.FCustomerOrders.OrderNo = TotalQuantities.OrderNo LEFT OUTER JOIN
                      dbo.FCustomerFinalOrders ON dbo.FCustomerOrders.OrderNo = dbo.FCustomerFinalOrders.OrderNo LEFT OUTER JOIN
                          (SELECT     OrderNo, SUM(ShippedQty) AS TotalShippedQty, SUM(ShippedQty * Price) AS TotalShippedAmt, SUM(CASE WHEN ShippedQty >= Qty THEN 1 ELSE 0 END) AS ShippedItemCount, 
                                                   SUM(CASE WHEN ShippedQty >= Qty THEN ShippedQty ELSE 0 END) AS ShippedItemQty, SUM(CASE WHEN ShippedQty > 0 AND ShippedQty < Qty THEN 1 ELSE 0 END) 
                                                   AS PartiallyShippedItemCount, SUM(CASE WHEN ShippedQty > 0 AND ShippedQty < Qty THEN ShippedQty ELSE 0 END) AS PartiallyShippedItemQty, 
                                                   SUM(CASE WHEN ShippedQty >= Qty THEN 0 ELSE Qty - ShippedQty END) AS TotalBalanceQty
                            FROM          dbo.VFOrderItemswithShippedQty
                            WHERE      (CompItemCode IN
                                                       (SELECT     ItemID
                                                         FROM          dbo.Items))
                            GROUP BY OrderNo) AS TotalShipped ON dbo.FCustomerOrders.OrderNo = TotalShipped.OrderNo LEFT OUTER JOIN
                      dbo.VCurrencyExchangeRates ON dbo.ForeignCustomers.Curr = dbo.VCurrencyExchangeRates.Currency LEFT OUTER JOIN
                          (SELECT     OrderNo, SUM(Qty) AS TotalPlannedQty
                            FROM          dbo.OrderPlanningDetails
                            GROUP BY OrderNo) AS T1 ON dbo.FCustomerOrders.OrderNo = T1.OrderNo
GO

GO

-- ====================================================================================================
-- [38/49] SCRIPT: 26-09-26-8-Task_Roles.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Task_Roles')
BEGIN
    CREATE TABLE [dbo].[Task_Roles](
        [TaskID] [int] NOT NULL,
        [RoleName] [nvarchar](50) NOT NULL,
        [AssignedAt] [datetime2](7) NOT NULL DEFAULT (getdate()),
        CONSTRAINT [PK_Task_Roles] PRIMARY KEY CLUSTERED ([TaskID] ASC, [RoleName] ASC),
        CONSTRAINT [FK_Task_Roles_TaskItems] FOREIGN KEY([TaskID]) REFERENCES [dbo].[TaskItems] ([Id]) ON DELETE CASCADE
    );
END
GO

GO

-- ====================================================================================================
-- [39/49] SCRIPT: 26-09-26-9-Task_Assignees.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Task_Assignees')
BEGIN
    CREATE TABLE [dbo].[Task_Assignees](
        [TaskID] [int] NOT NULL,
        [UserID] [int] NOT NULL,
        [UserName] [nvarchar](100) NOT NULL,
        [AssignedAt] [datetime2](7) NOT NULL DEFAULT (getdate()),
        CONSTRAINT [PK_Task_Assignees] PRIMARY KEY CLUSTERED ([TaskID] ASC, [UserID] ASC),
        CONSTRAINT [FK_Task_Assignees_TaskItems] FOREIGN KEY([TaskID]) REFERENCES [dbo].[TaskItems] ([Id]) ON DELETE CASCADE,
        CONSTRAINT [FK_Task_Assignees_Users] FOREIGN KEY([UserID]) REFERENCES [dbo].[Users] ([UserID])
    );
END
GO

GO

-- ====================================================================================================
-- [40/49] SCRIPT: 26-09-26-10-Processes.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('Processes') AND name = 'EstimatedMinutes')
BEGIN
    ALTER TABLE [dbo].[Processes] ADD [EstimatedMinutes] INT NOT NULL CONSTRAINT [DF_Processes_EstimatedMinutes] DEFAULT 0;
    PRINT 'Added column EstimatedMinutes to Processes';
END
GO

IF EXISTS (SELECT 1 FROM sys.views WHERE name = 'VProcesses')
BEGIN
    EXEC('
    CREATE OR ALTER VIEW dbo.VProcesses
    AS
    SELECT     dbo.Processes.ProcessID, dbo.Processes.SNO, dbo.Processes.Description, dbo.Processes.Supervisor, dbo.Processes.Operation, dbo.Processes.AuthRequired, 
                          dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Processes.Insp_RefID, dbo.Processes.Fix_Maker_RefID, dbo.Makers.VenderName, 
                          dbo.InspectionProcesses.Code AS Insp_Code, dbo.InspectionProcesses.ProcessName AS Insp_ProcessName, 
                          dbo.InspectionProcesses.ProcessNameUrdu AS Insp_ProcessNameUrdu, dbo.Processes.InspectionProcess, dbo.Processes.ProcessNameUrduOther, 
                          dbo.Processes.BillingProcessID,
                          ISNULL(dbo.Processes.EstimatedMinutes, 0) AS EstimatedMinutes
    FROM         dbo.Processes LEFT OUTER JOIN
                          dbo.InspectionProcesses ON dbo.Processes.Insp_RefID = dbo.InspectionProcesses.EntryID LEFT OUTER JOIN
                          dbo.Makers ON dbo.Processes.Fix_Maker_RefID = dbo.Makers.VendID
    ');
    PRINT 'Updated view: VProcesses with EstimatedMinutes';
END
GO

GO

-- ====================================================================================================
-- [41/49] SCRIPT: 26-09-26-11-VVendIssdDetail_ForRunningLots.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VVendIssdDetail_ForRunningLots]    Script Date: 9/28/2026 12:20:51 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


CREATE OR ALTER VIEW [dbo].[VVendIssdDetail_ForRunningLots]
AS
SELECT        dbo.VendIssued.VendID, dbo.VendIssued.DT, dbo.VendIssued.UserID, dbo.VendIssued.ProcessID, dbo.VendIssdDetail.EntryID, dbo.VendIssdDetail.RefID, 
                         dbo.VendIssdDetail.RecieptID, dbo.VendIssdDetail.ItemCode, dbo.VendIssdDetail.Rate, dbo.VendIssdDetail.IssQty, dbo.VendIssdDetail.RcvdQty, 
                         dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail.ReqAuth, dbo.VendIssdDetail.OrderNo, dbo.VendIssdDetail.RcvProcessID, dbo.VendIssdDetail.Rcvd_RefID, 
                         dbo.VendIssdDetail.ReWorkLot, dbo.VendIssdDetail.Repair_RefID, dbo.VendIssued.RecieptID AS MainRecieptID, dbo.Processes.Description, dbo.Processes.Code, 
                         dbo.ItemProcesses.SNO, dbo.VendIssued.Closed, dbo.VendIssdDetail.ReturnDT, dbo.VendIssued.MasterPONo, dbo.FCustomerOrders.InternalRefNo
                         ,dbo.VendIssued.IssEmpID
FROM            dbo.VendIssued INNER JOIN
                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
                         dbo.Processes ON dbo.VendIssued.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         dbo.FCustomerOrders ON dbo.VendIssdDetail.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                         dbo.ItemProcesses ON dbo.VendIssued.ProcessID = dbo.ItemProcesses.ProcessID AND dbo.VendIssdDetail.ItemCode = dbo.ItemProcesses.ItemID

GO

GO

-- ====================================================================================================
-- [42/49] SCRIPT: 26-09-26-12-VRunningLots_Simple_Main.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VRunningLots_Simple_Main]    Script Date: 9/28/2026 12:16:31 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO





CREATE OR ALTER VIEW [dbo].[VRunningLots_Simple_Main]
AS
SELECT        TOP (100) PERCENT T1.ItemCode, T1.LotNo, T1.OrderNo, T1.Description, T1.Qty, T1.ProcessID, T1.VendID, T1.ReWorkLot, dbo.VLotWithR2InDate.DT AS R2InDT, dbo.VItemPolishingProcessSNo.PolishingItemSNo, 
                         dbo.ItemProcesses.SNO, T1.DT, T1.LotType,T1.VRD_EntryID,T1.Lot_Available_On_ProcessID
                         ,T1.IssEmpID
FROM            (SELECT        ItemCode, LotNo, OrderNo, Description, IssQty - RcvdQty AS Qty, ProcessID, VendID, ReWorkLot, DT, 0 AS LotType,0 AS VRD_EntryID,RcvProcessID AS Lot_Available_On_ProcessID
                                ,dbo.VVendIssdDetail_ForRunningLots.IssEmpID
                          FROM            dbo.VVendIssdDetail_ForRunningLots
                          WHERE        (LotNo <> '0') AND (IssQty - RcvdQty > 0) AND (EntryID NOT IN
                                                        (SELECT        Issue_RefID
                                                          FROM            dbo.VendRcvdDetail))
                          UNION
                          SELECT        ItemCode, LotNo, OrderNo, Description, RcvdQty - IssQty - ISNULL(Wastage, 0) - ISNULL(ReWorkQty, 0) AS Qty, ProcessID, VendID, ReWorkLot, DT, 1 AS LotType,dbo.VVendRcvdDetail_Simple.EntryID AS VRD_EntryID,NextProcessID  AS Lot_Available_On_ProcessID
                                ,'' AS IssEmpID
                          FROM            dbo.VVendRcvdDetail_Simple
                          WHERE        (LotNo <> '0') AND (RcvdQty - IssQty - ISNULL(Wastage, 0) - ISNULL(ReWorkQty, 0) > 0) AND (EntryID NOT IN
                                                       (SELECT        Rcvd_RefID
                                                         FROM            dbo.VendIssdDetail)) AND (ISNULL(Opening_RefID, 0) = 0)) AS T1 LEFT OUTER JOIN
                         dbo.VLotWithR2InDate ON T1.LotNo = dbo.VLotWithR2InDate.LotNo LEFT OUTER JOIN
                         dbo.VItemPolishingProcessSNo ON T1.ItemCode = dbo.VItemPolishingProcessSNo.ItemCode LEFT OUTER JOIN
                         dbo.ItemProcesses ON T1.ItemCode = dbo.ItemProcesses.ItemID AND dbo.ItemProcesses.ProcessID = T1.ProcessID
WHERE        (T1.LotNo NOT IN
                             (SELECT        LotNo
                               FROM            dbo.Lots_Closed))
ORDER BY T1.ProcessID
GO

GO

-- ====================================================================================================
-- [43/49] SCRIPT: 26-09-26-13-VRunningLots_Simple.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VRunningLots_Simple]    Script Date: 9/28/2026 12:16:23 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO



CREATE OR ALTER VIEW [dbo].[VRunningLots_Simple]
AS
SELECT        dbo.VRunningLots_Simple_Main.ItemCode, dbo.VRunningLots_Simple_Main.LotNo, dbo.VRunningLots_Simple_Main.OrderNo, dbo.VRunningLots_Simple_Main.Description, dbo.VRunningLots_Simple_Main.Qty, 
                         dbo.VRunningLots_Simple_Main.ProcessID, dbo.VRunningLots_Simple_Main.VendID, dbo.VRunningLots_Simple_Main.ReWorkLot, dbo.VRunningLots_Simple_Main.R2InDT, dbo.VRunningLots_Simple_Main.PolishingItemSNo, 
                         dbo.VRunningLots_Simple_Main.SNO, dbo.VRunningLots_Simple_Main.DT, T1.LotNo AS Expr1, T1.MaxSno, dbo.VRunningLots_Simple_Main.LotType,dbo.VRunningLots_Simple_Main.VRD_EntryID
                         ,dbo.VRunningLots_Simple_Main.IssEmpID
FROM            dbo.VRunningLots_Simple_Main LEFT OUTER JOIN
                             (SELECT        LotNo, MAX(SNO) AS MaxSno
                               FROM            dbo.VRunningLots_Simple_Main AS VRunningLots_Simple_Main_1
                               GROUP BY LotNo) AS T1 ON dbo.VRunningLots_Simple_Main.LotNo = T1.LotNo AND dbo.VRunningLots_Simple_Main.SNO = T1.MaxSno
GO

GO

-- ====================================================================================================
-- [44/49] SCRIPT: 26-09-26-14-DispatchListDetail_VRD.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('DispatchListDetail_VRD') AND name = 'EntryDT')
BEGIN
    ALTER TABLE DispatchListDetail_VRD ADD EntryDT DATETIME NULL CONSTRAINT DF_DispatchListDetail_VRD_EntryDT DEFAULT GETDATE();
    PRINT 'Added EntryDT to DispatchListDetail_VRD';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('DispatchListDetail_VRD') AND name = 'AddedBy')
BEGIN
    ALTER TABLE DispatchListDetail_VRD ADD AddedBy VARCHAR(50) NULL;
    PRINT 'Added AddedBy to DispatchListDetail_VRD';
END
GO

GO

-- ====================================================================================================
-- [45/49] SCRIPT: 26-09-26-15-VHubSupervisors.sql
-- ====================================================================================================
CREATE OR ALTER VIEW [dbo].[VHubSupervisors]
AS
SELECT 
    s1.GroupID,
    s1.Hub_Name,
    STUFF((
        SELECT ', ' + s2.UserName
        FROM dbo.ProcessGroup_Hub_Supervisors s2
        WHERE s2.GroupID = s1.GroupID AND s2.Hub_Name = s1.Hub_Name
        ORDER BY s2.UserName
        FOR XML PATH(''), TYPE
    ).value('.', 'NVARCHAR(MAX)'), 1, 2, '') AS Supervisors
FROM dbo.ProcessGroup_Hub_Supervisors s1
GROUP BY s1.GroupID, s1.Hub_Name
GO

GO

-- ====================================================================================================
-- [46/49] SCRIPT: 26-09-26-16-VVendReceivingList.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VVendReceivingList]    Script Date: 9/29/2026 10:27:13 AM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER VIEW [dbo].[VVendReceivingList]
AS
SELECT     dbo.VendReceived.EntryID, dbo.VendReceived.VendID, dbo.VendReceived.DT, dbo.VendReceived.UserID, dbo.VendReceived.ProcessID, dbo.vendRcvdDetail.RecieptID, dbo.vendRcvdDetail.ItemCode, dbo.vendRcvdDetail.RcvdQty, dbo.vendRcvdDetail.Wastage, 
                  dbo.vendRcvdDetail.LostQty, dbo.Makers.VenderName, dbo.Makers.VendID1, CAST(CONVERT(Varchar(10), dbo.VendReceived.DT, 1) AS DATETIME) AS OnlyDT, dbo.vendRcvdDetail.ReqAuth, dbo.VendReceived.Issuance_RefID, dbo.Processes.Description, 
                  dbo.ItemProcesses.Scanning, dbo.vendRcvdDetail.LotNo, dbo.vendRcvdDetail.NextProcessID, dbo.vendRcvdDetail.IssQty, dbo.vendRcvdDetail.EntryID AS VRD_EntryID, dbo.vendRcvdDetail.Opening_RefID, dbo.Items.CatID, dbo.vendRcvdDetail.OrderNo, 
                  dbo.VendIssued.MasterPONo, dbo.vendRcvdDetail.ReWorkLot, FOrderItems.CompItemCode, dbo.vendRcvdDetail.ReWorkQty, dbo.FCustomerOrders.CustCode, dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.Items.GroupID, 
                  dbo.ItemGroups.Description AS ItemGroup, dbo.VendReceived.EmpID, T1.VRD_From_RefID, dbo.VendIssued.DT AS IssDT, dbo.VendIssdDetail.IssQty AS Issuance_IssQty, dbo.VendIssdDetail.RcvdQty AS Issuance_RcvdQty, 
                  dbo.VendReceived_Employees_F(dbo.VendReceived.EntryID) AS Empoloyees, TDL.VRD_RefID, dbo.VendIssdDetail.ReturnDT, dbo.MakerPostedBillsDetail_Receivings.EntryID AS MPB_D_EntryID, dbo.MakerPostedBills.BillNo, dbo.FCustomerOrders.InternalRefNo, 
                  FOrderItems.OrderQty, dbo.VendIssued.Closed, dbo.VItems_Complaints.ItemID AS ComplaintItemID, dbo.Lots_List.Batch_No, dbo.Lots_List.Mill_Certificate_No, dbo.Items.TipSize, dbo.VendReceived.EntryDT, dbo.Employees.Phone1, 
                VHubSupervisors.Hub_Name,VHubSupervisors.Supervisors,
                ISNULL(TDL.DispatchQty, 0) AS DispatchQty,
                ISNULL(TTRF.StoreTransferQty, 0) AS StoreTransferQty,
                CASE WHEN TLC.ClosedLotNo IS NOT NULL THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsLotClosed
FROM        dbo.Employees RIGHT OUTER JOIN
                  dbo.VendReceived INNER JOIN
                  dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID INNER JOIN
                  dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID INNER JOIN
                  dbo.Processes ON dbo.VendReceived.ProcessID = dbo.Processes.ProcessID INNER JOIN
                  dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID LEFT OUTER JOIN
                  dbo.Lots_List ON dbo.vendRcvdDetail.LotNo = dbo.Lots_List.LotNo LEFT OUTER JOIN
                  dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                  dbo.VItems_Complaints ON dbo.Items.ItemID = dbo.VItems_Complaints.ItemID LEFT OUTER JOIN
                  dbo.MakerPostedBillsDetail_Receivings INNER JOIN
                  dbo.MakerPostedBills ON dbo.MakerPostedBillsDetail_Receivings.MPB_RefID = dbo.MakerPostedBills.EntryID ON dbo.vendRcvdDetail.EntryID = dbo.MakerPostedBillsDetail_Receivings.VRD_RefID LEFT OUTER JOIN
                  dbo.VendIssued INNER JOIN
                  dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID ON dbo.vendRcvdDetail.Issue_RefID = dbo.VendIssdDetail.EntryID LEFT OUTER JOIN
                  dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID ON dbo.Employees.empid = dbo.VendReceived.EmpID LEFT OUTER JOIN
                  dbo.VFOrderItems_Grouped AS FOrderItems ON dbo.vendRcvdDetail.OrderNo = FOrderItems.OrderNo AND dbo.vendRcvdDetail.ItemCode = FOrderItems.CompItemCode LEFT OUTER JOIN
                  dbo.ItemProcesses ON dbo.Processes.ProcessID = dbo.ItemProcesses.ProcessID AND dbo.vendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID AND dbo.VendReceived.ProcessID = dbo.ItemProcesses.ProcessID LEFT OUTER JOIN
                      (SELECT     VRD_From_RefID
                       FROM        dbo.LotTransferDetails
                       WHERE     (Type = 1)
                       GROUP BY VRD_From_RefID) AS T1 ON dbo.vendRcvdDetail.EntryID = T1.VRD_From_RefID LEFT OUTER JOIN
                      (SELECT     VRD_RefID, SUM(Qty) AS DispatchQty
                       FROM        dbo.DispatchListDetail_VRD
                       GROUP BY VRD_RefID) AS TDL ON dbo.vendRcvdDetail.EntryID = TDL.VRD_RefID LEFT OUTER JOIN
                      (SELECT     VRD_RefID, SUM(Qty) AS StoreTransferQty
                       FROM        dbo.TransferredToReadyFinishLotsDetail
                       GROUP BY VRD_RefID) AS TTRF ON dbo.vendRcvdDetail.EntryID = TTRF.VRD_RefID LEFT OUTER JOIN
                      (SELECT     LotNo AS ClosedLotNo
                       FROM        dbo.Lots_Closed
                       GROUP BY LotNo) AS TLC ON dbo.vendRcvdDetail.LotNo = TLC.ClosedLotNo
                LEFT OUTER JOIN dbo.ItemProcessGroups ON dbo.vendRcvdDetail.ItemCode = dbo.ItemProcessGroups.ItemID 
                LEFT OUTER JOIN dbo.ProcessGroupsProcesses ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID 
                                                          AND dbo.VendReceived.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID 
                LEFT OUTER JOIN dbo.VHubSupervisors ON dbo.ProcessGroupsProcesses.Group_RefID = dbo.VHubSupervisors.GroupID 
                                                  AND dbo.ProcessGroupsProcesses.Hub_Name = dbo.VHubSupervisors.Hub_Name

GO

GO

-- ====================================================================================================
-- [47/49] SCRIPT: 26-09-26-17-VVendIssued.sql
-- ====================================================================================================
-- [USE statement stripped for database independence]
GO

/****** Object:  View [dbo].[VVendIssued]    Script Date: 9/29/2026 9:11:49 AM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO





CREATE OR ALTER VIEW [dbo].[VVendIssued]
AS
SELECT     dbo.VendIssued.VendID, dbo.VendIssued.DT, dbo.VendIssued.RecieptID, dbo.VendIssued.ItemID, dbo.Makers.VendID1, dbo.Makers.VenderName, CAST(CONVERT(Varchar(10), dbo.VendIssued.DT, 1) AS DATETIME) AS OnlyDT, TabValue.TotalValue, 
                  dbo.VendIssued.Authorized, dbo.MakerPOPromises_F(dbo.VendIssued.EntryID) AS MakerPOReturnDTs, dbo.Processes.Description, dbo.Items.ItemName, TabValue.TotalIssQty, TabValue.LotNo, dbo.VendIssued.MasterPONo, TabValue.RcvdQty, dbo.Items.CatID, 
                  TabValue.ReWorkLot, dbo.VendIssued.ProcessID, dbo.Items.GroupID, TabValue.OrderNo, dbo.VendIssued.Closed, dbo.FCustomerOrders.CustCode, TabValue.LastRcvDT, TabValue.EntryID AS DetailEntryID, dbo.FCustomerOrders.InternalRefNo, 
                  TabValue.BookMarkEntryID, dbo.VendIssued.EntryID, dbo.Items.TipSize, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Makers.Phone1, dbo.Makers.Phone2, dbo.Makers.CPhone, dbo.Makers.ContactPerson, dbo.Makers.Address, dbo.Makers.Mobile, 
                  dbo.Makers.CompanyName, dbo.Makers.Maker_Second_Name, dbo.Makers.MakerNameUrdu, dbo.Makers.Fax1,
				  dbo.VendIssued.IssEmpID,dbo.VEmp.Name AS Emp_Name,VendIssued.DTEntry
                  ,TabValue.Batch_No
                  ,VHubSupervisors.Hub_Name,VHubSupervisors.Supervisors
FROM        dbo.VendIssued INNER JOIN
                  dbo.Items ON dbo.VendIssued.ItemID = dbo.Items.ItemID INNER JOIN
                  dbo.Processes ON dbo.VendIssued.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
                  dbo.Makers ON dbo.VendIssued.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                  dbo.FCustomerOrders RIGHT OUTER JOIN
                      (SELECT     dbo.VVendIssdDetailWithValueWORcving.OrderNo, dbo.VVendIssdDetailWithValueWORcving.EntryID, dbo.VVendIssdDetailWithValueWORcving.RefID, dbo.VVendIssdDetailWithValueWORcving.ReWorkLot, 
                                         dbo.VVendIssdDetailWithValueWORcving.BookMarkEntryID, SUM(dbo.VVendIssdDetailWithValueWORcving.IssValue) AS TotalValue, SUM(dbo.VVendIssdDetailWithValueWORcving.IssQty) AS TotalIssQty, 
                                         MAX(dbo.VVendIssdDetailWithValueWORcving.LotNo) AS LotNo, SUM(TRcv.RcvRcvdQty) AS RcvdQty, MAX(TRcv.RcvDT) AS LastRcvDT
                                         ,dbo.VVendIssdDetailWithValueWORcving.Batch_No
                       FROM        dbo.VVendIssdDetailWithValueWORcving LEFT OUTER JOIN
                                             (SELECT     dbo.vendRcvdDetail.Issue_RefID, MAX(dbo.VendReceived.DT) AS RcvDT, SUM(dbo.vendRcvdDetail.RcvdQty) AS RcvRcvdQty
                                              FROM        dbo.VendReceived INNER JOIN
                                                                dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID
                                              GROUP BY dbo.vendRcvdDetail.Issue_RefID) AS TRcv ON dbo.VVendIssdDetailWithValueWORcving.EntryID = TRcv.Issue_RefID
                       GROUP BY dbo.VVendIssdDetailWithValueWORcving.OrderNo, dbo.VVendIssdDetailWithValueWORcving.EntryID, dbo.VVendIssdDetailWithValueWORcving.RefID, dbo.VVendIssdDetailWithValueWORcving.ReWorkLot, 
                                         dbo.VVendIssdDetailWithValueWORcving.BookMarkEntryID,dbo.VVendIssdDetailWithValueWORcving.Batch_No) AS TabValue ON dbo.FCustomerOrders.OrderNo = TabValue.OrderNo ON dbo.VendIssued.EntryID = TabValue.RefID
				LEFT JOIN VEmp ON dbo.VendIssued.IssEmpID=VEmp.EmpID
                LEFT OUTER JOIN dbo.ItemProcessGroups ON VendIssued.ItemID = dbo.ItemProcessGroups.ItemID 
                LEFT OUTER JOIN dbo.ProcessGroupsProcesses ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID 
                                                          AND dbo.VendIssued.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID 
                LEFT OUTER JOIN dbo.VHubSupervisors ON dbo.ProcessGroupsProcesses.Group_RefID = dbo.VHubSupervisors.GroupID 
                                                  AND dbo.ProcessGroupsProcesses.Hub_Name = dbo.VHubSupervisors.Hub_Name
                                                  
GO

GO

-- ====================================================================================================
-- [48/49] SCRIPT: 26-09-26-18-AppNotifications.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'AppNotifications')
BEGIN
    CREATE TABLE [dbo].[AppNotifications](
        [Id] [nvarchar](50) NOT NULL PRIMARY KEY CLUSTERED ([Id] ASC),
        [Category] [int] NOT NULL DEFAULT ((5)),
        [Title] [nvarchar](250) NOT NULL,
        [Message] [nvarchar](max) NOT NULL,
        [SenderName] [nvarchar](100) NULL,
        [TargetUserId] [nvarchar](100) NULL,
        [ActionUrl] [nvarchar](500) NOT NULL DEFAULT ('/'),
        [CreatedAt] [datetime2](7) NOT NULL DEFAULT (getutcdate()),
        [IsRead] [bit] NOT NULL DEFAULT ((0)),
        [IsReadReceipt] [bit] NOT NULL DEFAULT ((0))
    );
    CREATE NONCLUSTERED INDEX [IX_AppNotifications_TargetUser_IsRead] 
        ON [dbo].[AppNotifications] ([TargetUserId], [IsRead], [CreatedAt] DESC);
END
GO

GO

-- ====================================================================================================
-- [49/49] SCRIPT: 26-09-26-19-TaskItems.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('TaskItems') AND name = 'DueWarningSent')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [DueWarningSent] BIT NOT NULL CONSTRAINT [DF_TaskItems_DueWarningSent] DEFAULT 0;
    PRINT 'Added column DueWarningSent to TaskItems';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('TaskItems') AND name = 'OverdueWarningSent')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [OverdueWarningSent] BIT NOT NULL CONSTRAINT [DF_TaskItems_OverdueWarningSent] DEFAULT 0;
    PRINT 'Added column OverdueWarningSent to TaskItems';
END
GO

GO


-- ====================================================================================================
-- [50/50] SCRIPT: 26-09-29-20-Items-VItems-Sync.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Items') AND name = 'Fig_No')
BEGIN
    ALTER TABLE dbo.Items ADD [Fig_No] [varchar](255) NULL;
    PRINT 'Added Fig_No to Items';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Items') AND name = 'Scale')
BEGIN
    ALTER TABLE dbo.Items ADD [Scale] [varchar](255) NULL;
    PRINT 'Added Scale to Items';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Items') AND name = 'Additional_Detail')
BEGIN
    ALTER TABLE dbo.Items ADD [Additional_Detail] [varchar](4000) NULL;
    PRINT 'Added Additional_Detail to Items';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Items') AND name = 'MakerDescription')
BEGIN
    ALTER TABLE dbo.Items ADD [MakerDescription] [varchar](4000) NULL;
    PRINT 'Added MakerDescription to Items';
END
GO

CREATE OR ALTER VIEW [dbo].[VItems]
AS
SELECT dbo.Items.CreateDT, dbo.Items.CatID, dbo.Items.ItemID, dbo.Items.ItemName, dbo.Items.Unit, dbo.Items.Type, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.ItemUsage, dbo.Items.Attributes, dbo.Items.FinQuality, dbo.Items.SteelUsed, dbo.Items.Gage, dbo.Items.PacknLabel, dbo.Items.AssetAccNo, dbo.Items.SaleAccNo, dbo.Items.SRTAccNo, dbo.Items.FOB, dbo.Items.CIFSea, 
         dbo.Items.CIFAir, dbo.Items.CnFSea, dbo.Items.CnFAir, dbo.Items.ExWorks, dbo.Items.CnISea, dbo.Items.CnIAir, dbo.Items.ItemCurr, dbo.Items.UnitWeight, dbo.Items.ForgingWeight, dbo.Items.WasteVisible, dbo.Items.FinishedWeight, dbo.Items.InActive, dbo.Items.ItemPic, dbo.Items.RevID, dbo.Items.GroupID, dbo.Items.PlantRate, dbo.Items.SnaffRate, dbo.Items.StampRate, 
         dbo.Items.ReorderPoint, dbo.Items.FinishDescription1, dbo.Items.FinishDescription2, dbo.Items.MakerDescription1, dbo.Items.MakerDescription2, dbo.Items.Tagging, dbo.Items.EAN128, dbo.Items.CustomDescription, dbo.Items.ItemColor, dbo.Items.PackingInstructions, dbo.Items.MasterCartonL, dbo.Items.MasterCartonW, dbo.Items.MasterCartonH, dbo.Items.SmallCartonL, 
         dbo.Items.SmallCartonW, dbo.Items.SmallCartonH, dbo.Items.PolyBag, dbo.Items.FixedPackingUnit, dbo.VItemWithStocks.TotalFinishedStock AS InHand, dbo.Items.OpenBal, dbo.Items.ItemNameUrdu, dbo.Items.PriceForCost, dbo.Items.TechnicalDrawing, dbo.Items.TipSize, dbo.Items.MinLevel, dbo.Items.MaxLevel, dbo.Items.ReOrderLevel, dbo.Items.ItemType, dbo.Items.FOBTop, 
         dbo.Items.CIFSeaTop, dbo.Items.CIFAirTop, dbo.Items.CnFSeaTop, dbo.Items.CnFAirTop, dbo.Items.ExWorksTop, dbo.Items.CnISeaTop, dbo.Items.CnIAirTop, dbo.Items.GTINBarcodeNo, dbo.Items.Description, dbo.Items.UMDNSCode, dbo.Items.FDAListingNo, dbo.Items.FDAProductCode, dbo.Items.EuropeanRegNo, dbo.Items.FDA510K, dbo.Items.ItemMaxLotSize, 
         dbo.Items.ItemLotSizeBuffer, dbo.Items.ReadyFinishPrice, dbo.Items.FillingPrice, dbo.Items.MainGroupID, dbo.Items.Sample, dbo.Items.Type AS Typ1, Accounts_3.AccTitle AS AssetAccNoText, Accounts_1.AccTitle AS SaleAccNoText, Accounts_2.AccTitle AS SRTAccNoText, dbo.SteelGages.Gage AS SteelGage, dbo.SteelTypes.SteelType, dbo.ItemGroups.Description AS ItemGroup, 
         dbo.ItemGroups.GrpColor, dbo.ItemCatagories.Description AS Category, dbo.ItemGroupsMain.MainGroupName, dbo.Items.SmallBoxPcs, dbo.Items.MasterCartonSmallBoxes, dbo.Items.AvailableForECommerce, dbo.Items.PicForECommerce, dbo.Items.DescriptionForECommerce, dbo.Items.PriceForECommerce, dbo.Items.GroupIDForECommerce, 
         dbo.ItemGroups_ECommerce.ECommerceGroupName, dbo.Items.POInustructions, dbo.Items.SFDA_Name, dbo.Items.SFDA_No, dbo.Items.SFDA_Listing, dbo.Items.HRC_From, dbo.Items.HRC_To,
         dbo.Items.Fig_No, dbo.Items.Scale, dbo.Items.Additional_Detail, dbo.SteelGages.GageUnit, dbo.Items.MakerDescription
FROM  dbo.SteelTypes RIGHT OUTER JOIN
         dbo.Items INNER JOIN
         dbo.ItemCatagories ON dbo.Items.CatID = dbo.ItemCatagories.CatID LEFT OUTER JOIN
         dbo.ItemGroups_ECommerce ON dbo.Items.GroupIDForECommerce = dbo.ItemGroups_ECommerce.ID LEFT OUTER JOIN
         dbo.ItemGroupsMain ON dbo.Items.MainGroupID = dbo.ItemGroupsMain.MainGroupID LEFT OUTER JOIN
         dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID ON dbo.SteelTypes.SteelID = dbo.Items.SteelUsed LEFT OUTER JOIN
         dbo.SteelGages ON dbo.Items.Gage = dbo.SteelGages.GageID LEFT OUTER JOIN
         dbo.Accounts AS Accounts_2 ON dbo.Items.SRTAccNo = Accounts_2.AccNo LEFT OUTER JOIN
         dbo.Accounts AS Accounts_1 ON dbo.Items.SaleAccNo = Accounts_1.AccNo LEFT OUTER JOIN
         dbo.Accounts AS Accounts_3 ON dbo.Items.AssetAccNo = Accounts_3.AccNo LEFT OUTER JOIN
         dbo.VItemWithStocks ON dbo.Items.ItemID = dbo.VItemWithStocks.ItemID
GO


-- ====================================================================================================
-- [51/51] SCRIPT: 26-09-29-21-TaskItems-IntraOffice-Columns.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'AdditionalAssigneeIds')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [AdditionalAssigneeIds] NVARCHAR(MAX) NULL;
    PRINT 'Added column AdditionalAssigneeIds to TaskItems';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'AssignedToNames')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [AssignedToNames] NVARCHAR(MAX) NULL;
    PRINT 'Added column AssignedToNames to TaskItems';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'EmailMessageSent')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [EmailMessageSent] BIT NOT NULL CONSTRAINT [DF_TaskItems_EmailSent] DEFAULT 0;
    PRINT 'Added column EmailMessageSent to TaskItems';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'IsRead')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [IsRead] BIT NOT NULL CONSTRAINT [DF_TaskItems_IsRead] DEFAULT 0;
    PRINT 'Added column IsRead to TaskItems';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'StartedAt')
BEGIN
    ALTER TABLE [dbo].[TaskItems] ADD [StartedAt] DATETIME2 NULL;
    PRINT 'Added column StartedAt to TaskItems';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Meetings') AND name = 'VoiceNotePath')
BEGIN
    ALTER TABLE [dbo].[Meetings] ADD [VoiceNotePath] NVARCHAR(500) NULL;
    PRINT 'Added column VoiceNotePath to Meetings';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MinuteApprovals') AND name = 'IsRead')
BEGIN
    ALTER TABLE [dbo].[MinuteApprovals] ADD [IsRead] BIT NOT NULL CONSTRAINT [DF_MinuteApprovals_IsRead] DEFAULT 0;
    PRINT 'Added column IsRead to MinuteApprovals';
END
GO

IF NOT EXISTS (SELECT * FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MinuteApprovals') AND name = 'ReadAt')
BEGIN
    ALTER TABLE [dbo].[MinuteApprovals] ADD [ReadAt] DATETIME2 NULL;
    PRINT 'Added column ReadAt to MinuteApprovals';
END
GO


-- ====================================================================================================
-- [52/52] SCRIPT: 26-09-29-22-Processes_Purchase-Table.sql
-- ====================================================================================================
IF OBJECT_ID('dbo.Processes_Purchase', 'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Processes_Purchase](
        [ProcessID] [int] NOT NULL,
        CONSTRAINT [PK_Processes_Purchase] PRIMARY KEY CLUSTERED ([ProcessID] ASC)
    );
    PRINT 'Created table dbo.Processes_Purchase';
END
GO

IF OBJECT_ID('dbo.Processes_Purchase', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.Processes_Purchase)
    BEGIN
        INSERT INTO dbo.Processes_Purchase (ProcessID)
        VALUES 
            (1), (26), (79), (112), (119), (153), (210), (270), (271), (272),
            (273), (274), (275), (309), (310), (311), (312), (313), (314), (315),
            (316), (361);
        PRINT 'Seeded 22 standard processes into dbo.Processes_Purchase';
    END
END
GO


-- ====================================================================================================
-- [53/53] SCRIPT: 26-09-29-23-MonthlySalaries-SalaryPaid-Columns.sql
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'OTHrs_Original')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [OTHrs_Original] [real] NULL;
    PRINT 'Added column OTHrs_Original to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'LateHrs_Original')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [LateHrs_Original] [real] NULL;
    PRINT 'Added column LateHrs_Original to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'OTHrs_Net')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [OTHrs_Net] [real] NULL;
    PRINT 'Added column OTHrs_Net to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'LateHrs_Net')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [LateHrs_Net] [real] NULL;
    PRINT 'Added column LateHrs_Net to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'Salary_Paid')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [Salary_Paid] [bit] NOT NULL CONSTRAINT [DF_MonthlySalaries_Salary_Paid] DEFAULT ((0));
    PRINT 'Added column Salary_Paid to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'Salary_Paid_UserName')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [Salary_Paid_UserName] [varchar](50) NULL;
    PRINT 'Added column Salary_Paid_UserName to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'Salary_Paid_MachineName')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [Salary_Paid_MachineName] [varchar](50) NULL;
    PRINT 'Added column Salary_Paid_MachineName to MonthlySalaries';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MonthlySalaries') AND name = 'Salary_Paid_DTEntry')
BEGIN
    ALTER TABLE [dbo].[MonthlySalaries] ADD [Salary_Paid_DTEntry] [datetime] NULL;
    PRINT 'Added column Salary_Paid_DTEntry to MonthlySalaries';
END
GO

CREATE OR ALTER VIEW [dbo].[VMonthlySalaries]
AS
SELECT        dbo.MonthlySalaries.EntryID, dbo.MonthlySalaries.EmpID, dbo.MonthlySalaries.DT, dbo.MonthlySalaries.IsForSA, dbo.MonthlySalaries.BSal, dbo.MonthlySalaries.Rate, dbo.MonthlySalaries.ADays, dbo.MonthlySalaries.AAmt, 
                         dbo.MonthlySalaries.AAllow, dbo.MonthlySalaries.AAllowAmt, dbo.MonthlySalaries.SDays, dbo.MonthlySalaries.SAmt, dbo.MonthlySalaries.Leaves, dbo.MonthlySalaries.LeaveAmt, dbo.MonthlySalaries.OHrs, 
                         dbo.MonthlySalaries.OAmt, dbo.MonthlySalaries.LHrs, dbo.MonthlySalaries.LAmt, dbo.MonthlySalaries.Total, dbo.MonthlySalaries.Tax, dbo.MonthlySalaries.NetTtl, dbo.MonthlySalaries.ShortTerm, 
                         dbo.MonthlySalaries.LongTerm, dbo.MonthlySalaries.AdvSal, dbo.MonthlySalaries.Unionfund, dbo.MonthlySalaries.Fine, dbo.MonthlySalaries.Bonus, dbo.MonthlySalaries.Lunch, dbo.MonthlySalaries.EOBI, 
                         dbo.MonthlySalaries.Balance, dbo.MonthlySalaries.PrevLTLoan, dbo.MonthlySalaries.CasualLeaves, dbo.MonthlySalaries.SickLeaves, dbo.MonthlySalaries.AnnualLeaves, dbo.MonthlySalaries.CompensatoryLeaves, 
                         dbo.MonthlySalaries.WPLeaves, dbo.MonthlySalaries.MaternityLeaves, dbo.MonthlySalaries.HrsPerDay, dbo.MonthlySalaries.TotalMonthHrs, dbo.MonthlySalaries.DTFinal, dbo.MonthlySalaries.FakeWorkingHrs, 
                         dbo.MonthlySalaries.FakeRate, dbo.MonthlySalaries.FakeSalary, dbo.MonthlySalaries.SundayOTHrs, dbo.MonthlySalaries.SundayOTRate, dbo.MonthlySalaries.FixAllowance, dbo.MonthlySalaries.HoldSalaryAmt, 
                         dbo.MonthlySalaries.PresentDays, dbo.MonthlySalaries.LeaveDays, dbo.MonthlySalaries.LateComingHrs, dbo.MonthlySalaries.ShortHrs, dbo.MonthlySalaries.AmtPaid, dbo.MonthlySalaries.GPHrs, 
                         dbo.MonthlySalaries.GPHrsAmt, dbo.MonthlySalaries.DeptID, dbo.MonthlySalaries.OTDinnerCount, dbo.MonthlySalaries.OTDinnerAmount, dbo.MonthlySalaries.DedOnePercent, dbo.MonthlySalaries.PerformanceDedAmt, 
                         dbo.MonthlySalaries.RejectionDedAmt, dbo.VEmp.name, dbo.VEmp.fname, dbo.VEmp.EmpType, dbo.VEmp.EmpAccNo, dbo.VEmp.BankPymt, dbo.VEmp.Rel, dbo.Departments.name AS DeptName, 
                         dbo.MonthlySalaries.ShortHrsAmt, dbo.MonthlySalaries.ZeroAbsentBonus, dbo.MonthlySalaries.OTHrs_Original, dbo.MonthlySalaries.LateHrs_Original, dbo.MonthlySalaries.OTHrs_Net, dbo.MonthlySalaries.LateHrs_Net
						 ,dbo.SalaryAlreadyPaid.AmtPaid AS Salary_Already_Paid_Amt
						 ,dbo.MonthlySalaries.Salary_Paid,dbo.MonthlySalaries.Salary_Paid_UserName,dbo.MonthlySalaries.Salary_Paid_MachineName,dbo.MonthlySalaries.Salary_Paid_DTEntry
FROM            dbo.MonthlySalaries INNER JOIN
                         dbo.VEmp ON dbo.MonthlySalaries.EmpID = dbo.VEmp.empid INNER JOIN
                         dbo.Departments ON dbo.MonthlySalaries.DeptID = dbo.Departments.deptid
						 LEFT JOIN dbo.SalaryAlreadyPaid ON dbo.MonthlySalaries.EmpID=dbo.SalaryAlreadyPaid.EmpID AND dbo.MonthlySalaries.DT=dbo.SalaryAlreadyPaid.ForMonth
GO

-- ====================================================================================================
-- [54/54] SCRIPT: 26-09-29-24-SMBI-Impulse-Schema-Sync.sql
-- ====================================================================================================
-- ====================================================================================================
-- Script Name: 26-09-29-24-SMBI-Impulse-Schema-Sync.sql
-- Description: Complete one-way schema synchronization from SMBI_AWM (SQL2014STD) to Impulse_AWM (SQL2017STD).
--              Synchronizes missing tables, missing columns, prerequisite views, user-defined functions,
--              views, and stored procedures.
-- Target DB:   Impulse_AWM or any target ERP database (100% Idempotent & Database-Agnostic).
-- ====================================================================================================

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

PRINT '>>> Starting Schema Synchronization from SMBI_AWM on ' + DB_NAME() + '...';
GO

-- ====================================================================================================
-- PART 1: MISSING TABLES (10)
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'ForeignCustomers_InvoiceTo' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[ForeignCustomers_InvoiceTo](
    [EntryID] [int] IDENTITY(1,1) NOT NULL,
    [CustCode] [varchar](50) NULL,
    [Country] [varchar](50) NULL,
    [InvoiceTo] [varchar](1000) NULL
    );
    PRINT 'Created table [dbo].[ForeignCustomers_InvoiceTo]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'RawMaterialIssuanceDetail_Hidden_From_Maker_Billing' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[RawMaterialIssuanceDetail_Hidden_From_Maker_Billing](
    [EntryID] [int] IDENTITY(1,1) NOT NULL,
    [RMID_RefID] [int] NOT NULL,
    [UserName] [varchar](50) NULL,
    [MachineName] [varchar](50) NULL,
    [DTEntry] [datetime] NULL DEFAULT (getdate())
    );
    PRINT 'Created table [dbo].[RawMaterialIssuanceDetail_Hidden_From_Maker_Billing]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VenderAssItems_Revisions' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[VenderAssItems_Revisions](
    [EntryID] [int] IDENTITY(1,1) NOT NULL,
    [VAI_RefID] [int] NOT NULL,
    [Rate] [float] NULL,
    [Remarks] [varchar](255) NULL,
    [UserName] [varchar](50) NULL,
    [MachineName] [varchar](50) NULL,
    [DTEntry] [datetime] NULL DEFAULT (getdate())
    );
    PRINT 'Created table [dbo].[VenderAssItems_Revisions]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'License_Keys' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[License_Keys](
        [EntryID] [int] IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [LicenseKey] [varchar](max) NULL,
        [MachineName] [varchar](100) NULL,
        [CreatedAt] [datetime] DEFAULT GETUTCDATE()
    );
    PRINT 'Created table [dbo].[License_Keys]';
END
ELSE
BEGIN
    -- Ensure LicenseKey column is varchar(max)
    IF EXISTS (
        SELECT 1 FROM sys.columns 
        WHERE object_id = OBJECT_ID('dbo.License_Keys') 
          AND name = 'LicenseKey' 
          AND max_length <> -1
    )
    BEGIN
        ALTER TABLE [dbo].[License_Keys] ALTER COLUMN [LicenseKey] [varchar](max) NULL;
        PRINT 'Altered [dbo].[License_Keys].[LicenseKey] to varchar(max)';
    END
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'EmailTemplates' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[EmailTemplates](
    [Id] [int] IDENTITY(1,1) NOT NULL,
    [TemplateCode] [nvarchar](50) NOT NULL,
    [Name] [nvarchar](150) NOT NULL,
    [Category] [nvarchar](50) NOT NULL DEFAULT ('QuotationFollowUp'),
    [SubjectTemplate] [nvarchar](255) NOT NULL,
    [BodyTemplate] [nvarchar](max) NOT NULL,
    [AvailablePlaceholders] [nvarchar](500) NULL,
    [IsActive] [bit] NOT NULL DEFAULT ((1)),
    [CreatedAt] [datetime2] NOT NULL DEFAULT (getutcdate()),
    CONSTRAINT [PK_EmailTemplates] PRIMARY KEY CLUSTERED ([Id])
    );
    PRINT 'Created table [dbo].[EmailTemplates]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FCO_Qualities' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[FCO_Qualities](
    [EntryID] [int] IDENTITY(1,1) NOT NULL,
    [Quality] [varchar](50) NOT NULL,
    CONSTRAINT [PK_FCO_Qualities] PRIMARY KEY CLUSTERED ([Quality])
    );
    PRINT 'Created table [dbo].[FCO_Qualities]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VendRcvdDetail_QC_Report' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[VendRcvdDetail_QC_Report](
    [VRD_RefID] [int] NOT NULL,
    [TrayNo] [varchar](50) NULL,
    [UserName] [varchar](50) NULL,
    [MachineName] [varchar](50) NULL,
    [DTEntry] [datetime] NULL DEFAULT (getdate()),
    [PassQty] [int] NULL,
    CONSTRAINT [PK_VendRcvdDetail_QC_Report] PRIMARY KEY CLUSTERED ([VRD_RefID])
    );
    PRINT 'Created table [dbo].[VendRcvdDetail_QC_Report]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VendRcvdDetail_QC_Report_PIP' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[VendRcvdDetail_QC_Report_PIP](
    [VRD_RefID] [int] NOT NULL,
    [PIP_RefID] [int] NOT NULL,
    [DT] [datetime] NULL,
    [EmpID] [varchar](50) NOT NULL,
    [Pieces] [int] NULL,
    [Remarks] [varchar](255) NULL,
    [Action] [tinyint] NULL,
    CONSTRAINT [PK_VendRcvdDetail_QC_Report_PIP] PRIMARY KEY CLUSTERED ([VRD_RefID], [PIP_RefID])
    );
    PRINT 'Created table [dbo].[VendRcvdDetail_QC_Report_PIP]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VendRcvdDetailPO_Hidden_Billing' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[VendRcvdDetailPO_Hidden_Billing](
    [EntryID] [int] IDENTITY(1,1) NOT NULL,
    [VRDPO_RefID] [int] NOT NULL,
    [UserName] [varchar](50) NULL,
    [MachineName] [varchar](50) NULL,
    [DTEntry] [datetime] NULL DEFAULT (getdate())
    );
    PRINT 'Created table [dbo].[VendRcvdDetailPO_Hidden_Billing]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'PrintEmpAbsentList_Summary' AND schema_id = SCHEMA_ID('dbo'))
BEGIN
    CREATE TABLE [dbo].[PrintEmpAbsentList_Summary](
    [EmpID] [varchar](50) NULL,
    [Total_Absents] [int] NULL
    );
    PRINT 'Created table [dbo].[PrintEmpAbsentList_Summary]';
END
GO
-- ====================================================================================================
-- PART 2: MISSING COLUMNS IN EXISTING TABLES
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendIssdDetail_ReturnDTs_Revisions]') AND name = 'Qty_New')
BEGIN
    ALTER TABLE [dbo].[VendIssdDetail_ReturnDTs_Revisions] ADD [Qty_New] [int] NULL;
    PRINT 'Added column [Qty_New] to [dbo].[VendIssdDetail_ReturnDTs_Revisions]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendIssdDetail_ReturnDTs_Revisions]') AND name = 'Qty_Old')
BEGIN
    ALTER TABLE [dbo].[VendIssdDetail_ReturnDTs_Revisions] ADD [Qty_Old] [int] NULL;
    PRINT 'Added column [Qty_Old] to [dbo].[VendIssdDetail_ReturnDTs_Revisions]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendIssdDetail_ReturnDTs_Revisions]') AND name = 'Rate_New')
BEGIN
    ALTER TABLE [dbo].[VendIssdDetail_ReturnDTs_Revisions] ADD [Rate_New] [real] NULL;
    PRINT 'Added column [Rate_New] to [dbo].[VendIssdDetail_ReturnDTs_Revisions]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendIssdDetail_ReturnDTs_Revisions]') AND name = 'Rate_Old')
BEGIN
    ALTER TABLE [dbo].[VendIssdDetail_ReturnDTs_Revisions] ADD [Rate_Old] [real] NULL;
    PRINT 'Added column [Rate_Old] to [dbo].[VendIssdDetail_ReturnDTs_Revisions]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Employees]') AND name = 'Caste')
BEGIN
    ALTER TABLE [dbo].[Employees] ADD [Caste] [varchar](50) NULL;
    PRINT 'Added column [Caste] to [dbo].[Employees]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Employees]') AND name = 'CNIC_PDF')
BEGIN
    ALTER TABLE [dbo].[Employees] ADD [CNIC_PDF] [image] NULL;
    PRINT 'Added column [CNIC_PDF] to [dbo].[Employees]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Employees]') AND name = 'CNIC_PDF_FileName')
BEGIN
    ALTER TABLE [dbo].[Employees] ADD [CNIC_PDF_FileName] [varchar](1000) NULL;
    PRINT 'Added column [CNIC_PDF_FileName] to [dbo].[Employees]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Employees]') AND name = 'Maslak')
BEGIN
    ALTER TABLE [dbo].[Employees] ADD [Maslak] [varchar](50) NULL;
    PRINT 'Added column [Maslak] to [dbo].[Employees]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Employees]') AND name = 'Pay_Full_Salary')
BEGIN
    ALTER TABLE [dbo].[Employees] ADD [Pay_Full_Salary] [bit] NOT NULL CONSTRAINT [DF_Employees_Pay_Full_Salary] DEFAULT ((0));
    PRINT 'Added column [Pay_Full_Salary] to [dbo].[Employees]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[RM]') AND name = 'RM_Maker_Description')
BEGIN
    ALTER TABLE [dbo].[RM] ADD [RM_Maker_Description] [varchar](1000) NULL;
    PRINT 'Added column [RM_Maker_Description] to [dbo].[RM]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[RM]') AND name = 'Weight_Length')
BEGIN
    ALTER TABLE [dbo].[RM] ADD [Weight_Length] [varchar](255) NULL;
    PRINT 'Added column [Weight_Length] to [dbo].[RM]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[ForeignCustomers]') AND name = 'FC_Note_I')
BEGIN
    ALTER TABLE [dbo].[ForeignCustomers] ADD [FC_Note_I] [varchar](4000) NULL;
    PRINT 'Added column [FC_Note_I] to [dbo].[ForeignCustomers]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[ForeignCustomers]') AND name = 'FC_Note_II')
BEGIN
    ALTER TABLE [dbo].[ForeignCustomers] ADD [FC_Note_II] [varchar](4000) NULL;
    PRINT 'Added column [FC_Note_II] to [dbo].[ForeignCustomers]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[ForeignCustomers]') AND name = 'Inner_Label_Manual_I')
BEGIN
    ALTER TABLE [dbo].[ForeignCustomers] ADD [Inner_Label_Manual_I] [varchar](255) NULL;
    PRINT 'Added column [Inner_Label_Manual_I] to [dbo].[ForeignCustomers]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[ForeignCustomers]') AND name = 'Inner_Label_Manual_II')
BEGIN
    ALTER TABLE [dbo].[ForeignCustomers] ADD [Inner_Label_Manual_II] [varchar](255) NULL;
    PRINT 'Added column [Inner_Label_Manual_II] to [dbo].[ForeignCustomers]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendOrders]') AND name = 'Order_Collection_By')
BEGIN
    ALTER TABLE [dbo].[VendOrders] ADD [Order_Collection_By] [varchar](255) NULL;
    PRINT 'Added column [Order_Collection_By] to [dbo].[VendOrders]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[EmployeeAttendanceCatagories]') AND name = 'Saturday_Early_Out_Mins')
BEGIN
    ALTER TABLE [dbo].[EmployeeAttendanceCatagories] ADD [Saturday_Early_Out_Mins] [int] NOT NULL CONSTRAINT [DF_EmployeeAttendanceCatagories_Saturday_Early_Out_Mins] DEFAULT ((0));
    PRINT 'Added column [Saturday_Early_Out_Mins] to [dbo].[EmployeeAttendanceCatagories]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[ItemsRMComp]') AND name = 'Functional_Status')
BEGIN
    ALTER TABLE [dbo].[ItemsRMComp] ADD [Functional_Status] [tinyint] NOT NULL CONSTRAINT [DF_ItemsRMComp_Functional_Status] DEFAULT ((0));
    PRINT 'Added column [Functional_Status] to [dbo].[ItemsRMComp]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[CustomerQuotationsItems]') AND name = 'ItemRemarks')
BEGIN
    ALTER TABLE [dbo].[CustomerQuotationsItems] ADD [ItemRemarks] [varchar](max) NULL;
    PRINT 'Added column [ItemRemarks] to [dbo].[CustomerQuotationsItems]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VenderAssItems]') AND name = 'Remarks')
BEGIN
    ALTER TABLE [dbo].[VenderAssItems] ADD [Remarks] [varchar](255) NULL;
    PRINT 'Added column [Remarks] to [dbo].[VenderAssItems]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Lots_List]') AND name = 'Forge_Batch_No')
BEGIN
    ALTER TABLE [dbo].[Lots_List] ADD [Forge_Batch_No] [varchar](50) NULL;
    PRINT 'Added column [Forge_Batch_No] to [dbo].[Lots_List]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Lots_List]') AND name = 'Lot_Remarks')
BEGIN
    ALTER TABLE [dbo].[Lots_List] ADD [Lot_Remarks] [varchar](4000) NULL;
    PRINT 'Added column [Lot_Remarks] to [dbo].[Lots_List]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[FPInvoice]') AND name = 'InvoiceTo')
BEGIN
    ALTER TABLE [dbo].[FPInvoice] ADD [InvoiceTo] [varchar](255) NULL;
    PRINT 'Added column [InvoiceTo] to [dbo].[FPInvoice]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PrintSalary]') AND name = 'LateHrs_Net')
BEGIN
    ALTER TABLE [dbo].[PrintSalary] ADD [LateHrs_Net] [real] NULL;
    PRINT 'Added column [LateHrs_Net] to [dbo].[PrintSalary]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PrintSalary]') AND name = 'LateHrs_Original')
BEGIN
    ALTER TABLE [dbo].[PrintSalary] ADD [LateHrs_Original] [real] NULL;
    PRINT 'Added column [LateHrs_Original] to [dbo].[PrintSalary]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PrintSalary]') AND name = 'OTHrs_Net')
BEGIN
    ALTER TABLE [dbo].[PrintSalary] ADD [OTHrs_Net] [real] NULL;
    PRINT 'Added column [OTHrs_Net] to [dbo].[PrintSalary]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PrintSalary]') AND name = 'OTHrs_Original')
BEGIN
    ALTER TABLE [dbo].[PrintSalary] ADD [OTHrs_Original] [real] NULL;
    PRINT 'Added column [OTHrs_Original] to [dbo].[PrintSalary]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendOrderDetail]') AND name = 'ItemRemarks')
BEGIN
    ALTER TABLE [dbo].[VendOrderDetail] ADD [ItemRemarks] [varchar](4000) NULL;
    PRINT 'Added column [ItemRemarks] to [dbo].[VendOrderDetail]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[MaterialMovements]') AND name = 'QtyMoved')
BEGIN
    ALTER TABLE [dbo].[MaterialMovements] ADD [QtyMoved] [real] NULL;
    PRINT 'Added column [QtyMoved] to [dbo].[MaterialMovements]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PPC_Order_Item_Purchases]') AND name = 'IssuedAt')
BEGIN
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [IssuedAt] [datetime2] NULL;
    PRINT 'Added column [IssuedAt] to [dbo].[PPC_Order_Item_Purchases]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PPC_Order_Item_Purchases]') AND name = 'IssuedBy')
BEGIN
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [IssuedBy] [nvarchar](100) NULL;
    PRINT 'Added column [IssuedBy] to [dbo].[PPC_Order_Item_Purchases]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PPC_Order_Item_Purchases]') AND name = 'MasterPONo')
BEGIN
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [MasterPONo] [varchar](50) NULL;
    PRINT 'Added column [MasterPONo] to [dbo].[PPC_Order_Item_Purchases]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PPC_Order_Item_Purchases]') AND name = 'VendIssued_RefID')
BEGIN
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [VendIssued_RefID] [bigint] NULL;
    PRINT 'Added column [VendIssued_RefID] to [dbo].[PPC_Order_Item_Purchases]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[PPC_Order_Item_Purchases]') AND name = 'ExcessQtyPercentage')
BEGIN
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [ExcessQtyPercentage] [real] NOT NULL DEFAULT ((50));
    PRINT 'Added column [ExcessQtyPercentage] to [dbo].[PPC_Order_Item_Purchases]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Users]') AND name = 'MIL_Print_Maker_Issuance_Report_Valuewise')
BEGIN
    ALTER TABLE [dbo].[Users] ADD [MIL_Print_Maker_Issuance_Report_Valuewise] [bit] NOT NULL CONSTRAINT [DF_Users_MIL_Print_Maker_Issuance_Report_Valuewise] DEFAULT ((0));
    PRINT 'Added column [MIL_Print_Maker_Issuance_Report_Valuewise] to [dbo].[Users]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Users]') AND name = 'MIL_Print_Master_PO')
BEGIN
    ALTER TABLE [dbo].[Users] ADD [MIL_Print_Master_PO] [bit] NOT NULL CONSTRAINT [DF_Users_MIL_Print_Master_PO] DEFAULT ((0));
    PRINT 'Added column [MIL_Print_Master_PO] to [dbo].[Users]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Users]') AND name = 'Show_Balance_Vendor_List')
BEGIN
    ALTER TABLE [dbo].[Users] ADD [Show_Balance_Vendor_List] [bit] NOT NULL CONSTRAINT [DF_Users_Show_Balance_Vendor_List] DEFAULT ((0));
    PRINT 'Added column [Show_Balance_Vendor_List] to [dbo].[Users]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Users]') AND name = 'Show_Values_Company_Catalog')
BEGIN
    ALTER TABLE [dbo].[Users] ADD [Show_Values_Company_Catalog] [bit] NOT NULL CONSTRAINT [DF_Users_Show_Values_Company_Catalog] DEFAULT ((0));
    PRINT 'Added column [Show_Values_Company_Catalog] to [dbo].[Users]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[CustomInvoice]') AND name = 'GDNo')
BEGIN
    ALTER TABLE [dbo].[CustomInvoice] ADD [GDNo] [varchar](50) NULL;
    PRINT 'Added column [GDNo] to [dbo].[CustomInvoice]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[CustomInvoice]') AND name = 'InvoiceTo')
BEGIN
    ALTER TABLE [dbo].[CustomInvoice] ADD [InvoiceTo] [varchar](255) NULL;
    PRINT 'Added column [InvoiceTo] to [dbo].[CustomInvoice]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[Employees_ST_Sheet_Posting]') AND name = 'Posting_Type')
BEGIN
    ALTER TABLE [dbo].[Employees_ST_Sheet_Posting] ADD [Posting_Type] [tinyint] NOT NULL CONSTRAINT [DF_Employees_ST_Sheet_Posting_Posting_Type] DEFAULT ((0));
    PRINT 'Added column [Posting_Type] to [dbo].[Employees_ST_Sheet_Posting]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[VendIssdDetail]') AND name = 'CountedBy')
BEGIN
    ALTER TABLE [dbo].[VendIssdDetail] ADD [CountedBy] [varchar](255) NULL;
    PRINT 'Added column [CountedBy] to [dbo].[VendIssdDetail]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[RunningLots_Temp]') AND name = 'TrayNo')
BEGIN
    ALTER TABLE [dbo].[RunningLots_Temp] ADD [TrayNo] [varchar](50) NULL;
    PRINT 'Added column [TrayNo] to [dbo].[RunningLots_Temp]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[vendRcvdDetail]') AND name = 'Not_Available_For_Billing')
BEGIN
    ALTER TABLE [dbo].[vendRcvdDetail] ADD [Not_Available_For_Billing] [bit] NOT NULL CONSTRAINT [DF_vendRcvdDetail_Not_Available_For_Billing] DEFAULT ((0));
    PRINT 'Added column [Not_Available_For_Billing] to [dbo].[vendRcvdDetail]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[FOrderItems]') AND name = 'IW_BatchNo')
BEGIN
    ALTER TABLE [dbo].[FOrderItems] ADD [IW_BatchNo] [varchar](50) NULL;
    PRINT 'Added column [IW_BatchNo] to [dbo].[FOrderItems]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[FOrderItems]') AND name = 'IW_OrderNo')
BEGIN
    ALTER TABLE [dbo].[FOrderItems] ADD [IW_OrderNo] [varchar](50) NULL;
    PRINT 'Added column [IW_OrderNo] to [dbo].[FOrderItems]';
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[EmpFine]') AND name = 'FineID')
BEGIN
    IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.[EmpFine]') AND name = 'EntryID' AND is_identity = 1)
    BEGIN
        ALTER TABLE [dbo].[EmpFine] ADD [FineID] AS [EntryID];
        PRINT 'Added computed column [FineID] to [dbo].[EmpFine]';
    END
    ELSE
    BEGIN
        ALTER TABLE [dbo].[EmpFine] ADD [FineID] [int] IDENTITY(1,1) NOT NULL;
        PRINT 'Added identity column [FineID] to [dbo].[EmpFine]';
    END
END
GO
-- ====================================================================================================
-- PART 3: PREREQUISITE SYNCHRONIZED VIEWS
-- ====================================================================================================

CREATE OR ALTER VIEW [dbo].[VRM]
AS
SELECT        ISNULL(dbo.VRMAvgRate.AvgRate, 0) AS AvgRate, dbo.RMGroups.Description AS GroupName, dbo.RMGroups.GrpColor AS GroupColor, dbo.RM.RMID, dbo.RM.GroupID, dbo.RM.RMID1, dbo.RM.RMName, dbo.RM.Unit, 
                         dbo.RM.RMSize, dbo.RM.SizeUnit, dbo.RM.Rate, dbo.RM.RMUsage, dbo.RM.AssetAccNo, dbo.RM.SaleAccNo, dbo.RM.SRTAccNo, dbo.RM.InActive, dbo.RM.ReorderPoint, dbo.RM.MinLevel, dbo.RM.MaxLevel, 
                         dbo.RM.OpeningStock, dbo.RM.Description, dbo.RM.MaterialCode, dbo.RM.TechnicalDrawing, dbo.RM.Pic, dbo.RM.AnnealingStock, dbo.RM.MachiningStock, dbo.RM.MakerRate, dbo.RM.UrduName, Tab1.QtyInStock, 
                         dbo.RM.RequiresMaleGrinding, dbo.RM.MaleGrindingStock, dbo.RMGroupIDsForForging.Group_ID AS ForgingGroupID, Tab1.SheetsInStock, dbo.RM.Returnable, dbo.RM.Sampling, dbo.RM.RM_Maker_Description, 
                         dbo.RM.Weight_Length
FROM            dbo.RM LEFT OUTER JOIN
                         dbo.RMGroupIDsForForging ON dbo.RM.GroupID = dbo.RMGroupIDsForForging.Group_ID LEFT OUTER JOIN
                         dbo.RMGroups ON dbo.RM.GroupID = dbo.RMGroups.ID LEFT OUTER JOIN
                         dbo.VRMAvgRate ON dbo.RM.RMID = dbo.VRMAvgRate.RMID LEFT OUTER JOIN
                             (SELECT        MaterialID, SUM(QtyPlaced - QtyIssued) AS QtyInStock, SUM(ISNULL(SheetsPlaced, 0) - ISNULL(SheetsIssued, 0)) AS SheetsInStock
                               FROM            dbo.VMaterialLocationWiseStatus
                               GROUP BY MaterialID) AS Tab1 ON dbo.RM.RMID1 = Tab1.MaterialID
GO

CREATE OR ALTER VIEW [dbo].[VRMWithRMOpenPOs]
AS
SELECT        dbo.VRM.AvgRate, dbo.VRM.GroupName, dbo.VRM.GroupColor, dbo.VRM.RMID, dbo.VRM.GroupID, dbo.VRM.RMID1, dbo.VRM.RMName, dbo.VRM.RMSize, dbo.VRM.SizeUnit, dbo.VRM.Unit, dbo.VRM.Rate, 
                         dbo.VRM.RMUsage, dbo.VRM.AssetAccNo, dbo.VRM.SaleAccNo, dbo.VRM.SRTAccNo, dbo.VRM.InActive, dbo.VRM.ReorderPoint, dbo.VRM.MinLevel, dbo.VRM.MaxLevel, dbo.VRM.OpeningStock, 
                         dbo.VRM.Description, dbo.VRM.MaterialCode, dbo.VRM.TechnicalDrawing, dbo.VRM.Pic, dbo.VRM.AnnealingStock, dbo.VRM.MakerRate, dbo.VRM.MachiningStock, dbo.VRM.UrduName, dbo.VRM.QtyInStock, 
                         dbo.VRM.RequiresMaleGrinding, dbo.VRM.MaleGrindingStock, dbo.VRM.ForgingGroupID, dbo.VRM.SheetsInStock, TOpenPos.OpenPOsQty, dbo.VRM.Sampling
						 ,dbo.VRM.Weight_Length
FROM            dbo.VRM LEFT OUTER JOIN
                             (SELECT        RMID1, SUM(QtyToRcv) AS OpenPOsQty
                               FROM            dbo.VVendOrdersToRcv
                               GROUP BY RMID1) AS TOpenPos ON dbo.VRM.RMID1 = TOpenPos.RMID1
GO
CREATE OR ALTER VIEW [dbo].[VrptCustomInvoiceDetail]
AS
SELECT dbo.FOrderItems.ID, dbo.FOrderItems.ItemCode, dbo.FCustomerCatalog.Description, dbo.FCustomerCatalog.ItemID, dbo.FCustomerCatalog.CompItemID, dbo.ForeignCustomers.Curr, dbo.FCustomerCatalog.Unit, dbo.ForeignCustomers.Name, dbo.ForeignCustomers.Address, dbo.FOrderItems.OrderNo, dbo.ForeignCustomers.Cont1name, dbo.ForeignCustomers.DTFormat, 
         dbo.FCustomerCatalog.PackingMode, dbo.VItems1.CompleteItemName, dbo.FProformaOrders.Qty AS ProformaQty, dbo.ForeignCustomers.FakeAddress, dbo.ItemCatagories.Description AS ItemCatagory, dbo.ItemCatagories.SRONo, dbo.FCustomerOrders.DeliveryDT, dbo.FProformaOrders.EntryID, dbo.FCustomerOrders.DT, dbo.VItems1.ItemGroup, 
         dbo.CustomInvoice.CustomInvoice, dbo.CustomInvoiceItems.EntryID AS CustomInvoiceItemsEntryID, dbo.CustomInvoiceItems.Qty, dbo.CustomInvoiceItems.Price, dbo.CustomInvoiceItems.CustomPrice, dbo.VItems1.CatID, dbo.VItems1.ItemName, dbo.VItems1.CustomDescription, dbo.VItems1.FinishedWeight, dbo.VItems1.ItemSize, dbo.VItems1.SizeUnit, 
         dbo.VItems1.Unit AS ItemUnit, dbo.VItems1.ItemColor, dbo.CustomInvoice.Consignee, dbo.FCustomerCatalog.ItemColor AS CustomerItemColor, dbo.VItems1.Type, dbo.CustomInvoiceItems.DTRENo, dbo.CustomInvoice.DTREDescription, dbo.CustomInvoiceItems.BatchNo, dbo.VItems1.FDAListingNo, dbo.VItems1.FDAProductCode, dbo.CustomInvoice.GrossWeight, 
         dbo.BatchNosFromPackingListForInvoice_F(dbo.CustomInvoiceItems.EntryID) AS Batches, dbo.CustomInvoice.ComDrawnUnder, dbo.CustomInvoice.ComSpecial, dbo.FCustomerOrders.InternalRefNo, dbo.FProformaOrders.ItemDescription, dbo.FOrderItems.Item_Finishing_Type
		 ,dbo.FCustomerCatalog.MDMA,dbo.FCustomerCatalog.SFDA_Listing_No,dbo.FCustomerCatalog.MD_Group,
		 LEFT(ItemCatagories.HSCode,4) AS HSCode,FOrderItems.IW_BatchNo,FOrderItems.IW_OrderNo,FOrderItems.Remarks,FOrderItems.Stamps,
		 FOrderItems.Quality,VItems1.SteelType,VItems1.SteelUsed,VItems1.SteelGage,CustomInvoice.DT AS InvoiceDT
FROM  dbo.VItems1 INNER JOIN
         dbo.CustomInvoiceItems INNER JOIN
         dbo.ForeignCustomers INNER JOIN
         dbo.FProformaOrders INNER JOIN
         dbo.FOrderItems ON dbo.FProformaOrders.OrderEntryID = dbo.FOrderItems.ID INNER JOIN
         dbo.FCustomerOrders ON dbo.FOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo ON dbo.ForeignCustomers.CustCode = dbo.FCustomerOrders.CustCode AND dbo.ForeignCustomers.Country = dbo.FCustomerOrders.Country INNER JOIN
         dbo.CustomInvoice INNER JOIN
         dbo.FCustomerCatalog ON dbo.CustomInvoice.CustCode = dbo.FCustomerCatalog.CustCode AND dbo.CustomInvoice.Country = dbo.FCustomerCatalog.Country ON dbo.ForeignCustomers.CustCode = dbo.CustomInvoice.CustCode AND dbo.ForeignCustomers.Country = dbo.CustomInvoice.Country ON dbo.CustomInvoiceItems.RefID = dbo.FProformaOrders.EntryID AND 
         dbo.CustomInvoiceItems.CustomInvoice = dbo.CustomInvoice.CustomInvoice ON dbo.VItems1.ItemID = dbo.FOrderItems.CompItemCode AND dbo.VItems1.ItemID = dbo.FCustomerCatalog.CompItemID INNER JOIN
         dbo.ItemCatagories ON dbo.VItems1.CatID = dbo.ItemCatagories.CatID
GO

CREATE OR ALTER VIEW [dbo].[VVenders]
AS
SELECT        dbo.Venders.VendID, dbo.Venders.AccNo, dbo.Venders.Phone1, dbo.Venders.Phone2, dbo.Venders.Phone3, dbo.Venders.Fax1, dbo.Venders.Fax2, dbo.Venders.Address, dbo.Venders.ContactPerson, dbo.Venders.CPhone, 
                         dbo.Venders.CEmail, dbo.Venders.Mobile, dbo.Venders.ImportVender, dbo.Venders.MakerNo, dbo.Venders.BankAccNo, dbo.Venders.ProcessID, dbo.Venders.VenderNameUrdu, dbo.Venders.VenderDescription, 
                         dbo.Venders.VenderPic, dbo.Venders.VenderSig, dbo.Accounts.Balance, dbo.Accounts.openbal, dbo.Accounts.opendate, dbo.Accounts.AccTitle, dbo.Accounts.Active, dbo.Venders.MakerNo AS MKNo, dbo.Accounts.SubAccOf
FROM            dbo.Venders INNER JOIN
                         dbo.Accounts ON dbo.Venders.AccNo = dbo.Accounts.AccNo
GO

CREATE OR ALTER VIEW [dbo].[VMakers]
AS
SELECT        dbo.Makers.VendID, dbo.Makers.VendID1, CASE WHEN dbo.Accounts.AccTitle IS NULL THEN VenderName ELSE Accounts.AccTitle END AS VenderName, dbo.Makers.Phone1, dbo.Makers.Phone2, dbo.Makers.Fax1, 
                         dbo.Makers.Address, dbo.Makers.ContactPerson, dbo.Makers.CPhone, dbo.Makers.CEmail, dbo.Makers.Mobile, dbo.Makers.NICNo, dbo.Makers.NTNNo, dbo.Makers.RefBy, dbo.Makers.RefByFName, dbo.Makers.RefByPhone1, 
                         dbo.Makers.RefByPhone2, dbo.Makers.RefByAddress, dbo.Makers.TimeLimit, dbo.Makers.MaxLimit, dbo.Makers.AccNo, dbo.Makers.VendType, dbo.Makers.PhaseID, dbo.Makers.SubVendType, dbo.Makers.Planter, 
                         dbo.Makers.Snaffer, dbo.Makers.Stamper, dbo.Makers.Experience, dbo.Makers.OtherCompany1, dbo.Makers.OtherCompany2, dbo.Makers.OpenBal, dbo.Makers.Active, dbo.Makers.OwnRepair, dbo.Makers.RepairVend, 
                         dbo.Makers.RepairDedRate, dbo.Makers.MakerNameUrdu, dbo.Makers.BankAccNo, dbo.Accounts.AccTitle, dbo.Processes.Description, dbo.Makers.VenderName AS MakerName, dbo.Makers.MakerType, dbo.Accounts.Balance, 
                         dbo.Makers.VendPic, dbo.Makers.VendThumb, dbo.Makers.AuthRequired, dbo.Makers.ExcessQtyPercentage, dbo.Makers.MaximumRcvingsAgainstPO, dbo.Makers.ShowRateOnPO, dbo.Makers.PaymentTerms, 
                         dbo.Accounts.SubAccOf, dbo.Makers.MakerCapacity, dbo.Makers.CompanyName, dbo.Makers.Maker_Second_Name
						 ,dbo.Makers.CNIC_PDF_FileName
FROM            dbo.Makers LEFT OUTER JOIN
                         dbo.Accounts ON dbo.Makers.AccNo = dbo.Accounts.AccNo LEFT OUTER JOIN
                         dbo.Processes ON dbo.Makers.PhaseID = dbo.Processes.ProcessID
GO

CREATE OR ALTER VIEW [dbo].[VVendersAndMakers]
AS
SELECT        T1.VendID, T1.AccNo, T1.AccTitle, T1.Phone1, T1.Phone2, T1.Fax1, T1.Address, T1.Active, T1.Vender, T1.MakerNo, T1.SubAccOf, dbo.Accounts.AccTitle AS AccTitle_Parent
FROM            (SELECT        VendID, AccNo, AccTitle, Phone1, Phone2, Fax1, Address, Active, 1 AS Vender, MakerNo, SubAccOf
                          FROM            dbo.VVenders
                          UNION
                          SELECT        VendID, AccNo, AccTitle, Phone1, Phone2, Fax1, Address, Active, 0 AS Vender, VendID1, SubAccOf
                          FROM            dbo.VMakers) AS T1 INNER JOIN
                         dbo.Accounts ON T1.SubAccOf = dbo.Accounts.AccNo
GO

CREATE OR ALTER VIEW [dbo].[VrptOrders_ForProduction_Simple]
AS
SELECT TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.OrderNo, dbo.FCustomerOrders.DT, dbo.FCustomerOrders.TradeTerms, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.PartialShipment, dbo.FCustomerOrders.PaymentTerms, dbo.FCustomerOrders.TransShipment, dbo.FCustomerOrders.Packaging, 
         dbo.FCustomerOrders.DeliveryDT, dbo.FCustomerOrders.BatchNo, dbo.FCustomerOrders.CompanyRefID, dbo.FCustomerOrders.StampDT, 
		 dbo.FCustomerOrders.Quality, dbo.FCustomerOrders.InternalRefNo, dbo.FCustomerOrders.OrderRcvdVia, dbo.FCustomerOrders.OrderType, TFOrderItems.SetItem, TFOrderItems.OrderItemID, TFOrderItems.CustomerItemCode, 
         TFOrderItems.CompItemCode, TFOrderItems.DeliveryDT AS DeliveryDTItem,TFOrderItems.Stamps AS FOI_Stamps,TFOrderItems.IW_BatchNo,
		 TFOrderItems.Finishing,TFOrderItems.ItemOrderNo,TFOrderItems.DeliveryDate,TFOrderItems.ItemRemarks
FROM  dbo.FCustomerOrders INNER JOIN
             (SELECT dbo.FOrderItems.OrderNo, dbo.FOrderItems.ItemCode, dbo.FOrderItems.CompItemCode, 0 AS SetItem, 
			 dbo.FOrderItems.CompItemCode AS OrderItemID, SUM(dbo.FOrderItems.Qty) AS Qty, dbo.FOrderItems.ItemCode AS CustomerItemCode, 
			 dbo.FOrderItems.DeliveryDT,dbo.FOrderItems.Stamps,IW_BatchNo AS IW_BatchNo,
			 Quality as Finishing,IW_OrderNo As ItemOrderNo,DeliveryDT AS DeliveryDate,Remarks as ItemRemarks
            FROM  dbo.FOrderItems INNER JOIN
                     dbo.Items ON dbo.Items.ItemID = dbo.FOrderItems.CompItemCode
            WHERE (dbo.Items.ItemType <> 2)
            GROUP BY dbo.FOrderItems.OrderNo, dbo.FOrderItems.ItemCode, dbo.FOrderItems.CompItemCode, dbo.FOrderItems.DeliveryDT,dbo.FOrderItems.Stamps,IW_BatchNo,
			Quality,IW_OrderNo,DeliveryDT,Remarks
            UNION ALL
            SELECT FOrderItems_1.OrderNo, dbo.ItemsSets.Set_ItemID, dbo.ItemsSets.Set_ItemID AS Expr1, 1 AS SetItem, FOrderItems_1.CompItemCode AS OrderItemID, 
			SUM(FOrderItems_1.Qty * dbo.ItemsSets.Qty) AS Qty, FOrderItems_1.ItemCode AS CustomerItemCode, FOrderItems_1.DeliveryDT,FOrderItems_1.Stamps
			,IW_BatchNo AS IW_BatchNo,Quality AS Finishing,IW_OrderNo As ItemOrderNo,DeliveryDT AS DeliveryDate,Remarks as ItemRemarks
            FROM  dbo.FOrderItems AS FOrderItems_1 INNER JOIN
                     dbo.Items AS Items_1 ON FOrderItems_1.CompItemCode = Items_1.ItemID INNER JOIN
                     dbo.ItemsSets ON dbo.ItemsSets.ItemID = Items_1.ItemID
            WHERE (Items_1.ItemType = 2)
            GROUP BY FOrderItems_1.OrderNo, dbo.ItemsSets.Set_ItemID, FOrderItems_1.CompItemCode, FOrderItems_1.ItemCode, FOrderItems_1.DeliveryDT,
			FOrderItems_1.Stamps,FOrderItems_1.IW_BatchNo,Quality,IW_OrderNo,DeliveryDT,Remarks
			) AS TFOrderItems ON dbo.FCustomerOrders.OrderNo = TFOrderItems.OrderNo
GO

-- ====================================================================================================
-- PART 4: USER-DEFINED FUNCTIONS
-- ====================================================================================================
CREATE OR ALTER FUNCTION [dbo].[FSundayOTHrs_BZeeshan](@ParDate datetime)
RETURNS TABLE AS  
RETURN(
SELECT EmpID--, SUM(CASE WHEN PayableHrs>8 THEN 8 ELSE ROUND(PayableHrs,1) END) AS SundayOTHrs
	, SUM(ROUND(PayableHrs,2)+ROUND(OTHrs,2)) AS SundayOTHrs
FROM VEmpTimes2
WHERE (MONTH(dt) = MONTH(@ParDate) AND YEAR(DT) = YEAR(@ParDate) AND DT <=@ParDATE )  AND DATENAME(WEEKDAY,DT)='Sunday'
GROUP BY EmpID)
GO

-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE OR ALTER FUNCTION GetItem_Previous_Next_ProcessID_TblFn(@ProcessID INT)

RETURNS TABLE 
AS
RETURN 
(
	SELECT T1.* FROM (
		SELECT ItemID
			,LAG(ProcessID) OVER(PARTITION BY ItemID ORDER BY SNo) AS Previous_ProcessID
			,ProcessID AS Current_ProcessID 
			,LEAD(ProcessID) OVER(PARTITION BY ItemID ORDER BY SNo) AS Next_ProcessID
		FROM ItemProcesses --WHERE ProcessID=@ProcessID
		) T1 WHERE Current_ProcessID=@ProcessID
)
GO

CREATE OR ALTER FUNCTION [dbo].[RunningLots] (@OrderNo AS VARCHAR (255),@ItemID AS VARCHAR (255))
RETURNS VARCHAR(1000) AS

BEGIN
DECLARE @ReturnStr AS VARCHAR(1000)
SET @ReturnStr=''
DECLARE @LotNo AS VARCHAR(255),@Description AS VARCHAR(255),@Qty INT
--DECLARE Abc CURSOR FOR SELECT LotNo,Description,Qty FROM VRunningLots_Simple WHERE OrderNo=@OrderNo AND ItemCode=@ItemID
DECLARE Abc CURSOR FOR SELECT DISTINCT Description FROM VRunningLots_Simple WHERE OrderNo=@OrderNo AND ItemCode=@ItemID
OPEN Abc

--FETCH NEXT FROM Abc INTO @LotNo,@Description,@Qty
FETCH NEXT FROM Abc INTO @Description
WHILE @@Fetch_Status=0
	BEGIN
		SET @ReturnStr=@ReturnStr + @Description + ',' 
		--FETCH NEXT FROM Abc INTO @LotNo,@Description,@Qty
		FETCH NEXT FROM Abc INTO @Description
	END
	IF LEN(@ReturnStr)>0 
		SET @ReturnStr = LEFT(@ReturnStr,LEN(@ReturnStr)-1)
CLOSE Abc
DEALLOCATE Abc

RETURN @ReturnStr

END
GO

CREATE OR ALTER FUNCTION [dbo].[Invoice_DispatchListNos_Fn] (@InvoiceNo VARCHAR(50))
RETURNS VARCHAR(1000) AS

BEGIN
DECLARE @ReturnStr AS VARCHAR(1000)
SET @ReturnStr=''
DECLARE @Temp AS VARCHAR(255)
DECLARE Abc CURSOR FOR SELECT DISTINCT DispatchListNo FROM CustomPList_DispatchListDetail
						INNER JOIN CustomPList ON CustomPList_DispatchListDetail.CustomPList_RefID=CustomPList.ID
						INNER JOIN DispatchList ON CustomPList_DispatchListDetail.DP_RefID=DispatchList.EntryID
						WHERE CustomPList.CustomInvoice=@InvoiceNo
OPEN Abc

FETCH NEXT FROM Abc into @Temp
WHILE @@Fetch_Status=0
	BEGIN
		SET @ReturnStr=@ReturnStr + @Temp + ',' 
		FETCH NEXT FROM Abc Into @Temp
	END
	IF LEN(@ReturnStr)>0 
		SET @ReturnStr = LEFT(@ReturnStr,LEN(@ReturnStr)-1)
CLOSE Abc
DEALLOCATE Abc

RETURN @ReturnStr

END
GO

CREATE OR ALTER FUNCTION [dbo].[Lot_State_For_Inner_Labels_F] (@EntryID AS INT,@ShowAll AS BIT=0)
RETURNS VARCHAR(1000) AS

BEGIN
DECLARE @Desc AS VARCHAR(4000)
SET @Desc=''
DECLARE  @Process AS VARCHAR(255)
/*DECLARE @Temper_Process_ID VARCHAR(50),@Inspection_Process_ID VARCHAR(50)
SET @Temper_Process_ID=dbo.GetGeneralDataValue_F('Temper_Inspection_ProcessID')
SET @Inspection_Process_ID=dbo.GetGeneralDataValue_F('First_Inspection_ProcessID')*/

IF @ShowAll=0

	DECLARE myCursor CURSOR FOR SELECT TOP 1 Processes.Description FROM DispatchListDetail_VRD 
	INNER JOIN VendRcvdDetail ON DispatchListDetail_VRD.VRD_RefID=VendRcvdDetail.EntryID 
	INNER JOIN DispatchListDetails_Adv ON DispatchListDetail_VRD.DLD_refID=DispatchListDetails_Adv.EntryID
	INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID
	INNER JOIN DispatchListDetail_Inners ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID	
	INNER JOIN Processes ON VendRcvdDetail.ProcessID=Processes.ProcessID
	WHERE DLDC_RefID=@EntryID AND DispatchList.NewFormat=1 ORDER BY DispatchListDetail_Inners.Qty DESC

ELSE

	DECLARE myCursor CURSOR FOR SELECT Processes.Description FROM DispatchListDetail_VRD 
	INNER JOIN VendRcvdDetail ON DispatchListDetail_VRD.VRD_RefID=VendRcvdDetail.EntryID 
	INNER JOIN DispatchListDetails_Adv ON DispatchListDetail_VRD.DLD_refID=DispatchListDetails_Adv.EntryID
	INNER JOIN DispatchList ON DispatchList.EntryID=DispatchListDetails_Adv.RefID
	INNER JOIN DispatchListDetail_Inners ON DispatchListDetails_Adv.EntryID=DispatchListDetail_Inners.RefID	
	INNER JOIN Processes ON VendRcvdDetail.ProcessID=Processes.ProcessID
	WHERE DLDC_RefID=@EntryID AND DispatchList.NewFormat=1 ORDER BY DispatchListDetail_Inners.Qty DESC

	
OPEN myCursor

FETCH NEXT FROM myCursor INTO @Process
WHILE @@Fetch_Status=0
	BEGIN
		SET @Desc=@Desc +  @Process + ','
		FETCH NEXT FROM myCursor INTO @Process
	END
	IF LEN(@Desc)>0
		SET @Desc = LEFT(@Desc,LEN(@Desc)-1)
CLOSE myCursor
DEALLOCATE myCursor

RETURN @Desc

END
GO

CREATE OR ALTER FUNCTION [dbo].[F_CustomInvoice_HSCodes] (@CustomInvoice as Varchar(50))  
RETURNS Varchar(1000) AS

Begin
Declare @HSCodes As Varchar(1000)
Set @HSCodes=''
Declare @Temp As Varchar(255)
Declare Abc Cursor For Select Distinct HSCode From VrptCustomInvoiceDetail Where CustomInvoice=@CustomInvoice
Open Abc

Fetch Next From Abc Into @Temp
While @@Fetch_Status=0
	Begin
		Set @HSCodes=@HSCodes + ',' + @Temp
		Fetch Next From Abc Into @Temp
	End
	IF LEN(@HSCodes)>0 
		Set @HSCodes = Right(@HSCodes,Len(@HSCodes)-1)
Close Abc
Deallocate Abc

Return @HSCodes

End
GO

-- ====================================================================================================
-- PART 5: VIEWS
-- ====================================================================================================
CREATE OR ALTER VIEW dbo.VFOrderItems_PTC
AS
SELECT DISTINCT dbo.FOrderItems.OrderNo, dbo.FOrderItems.ItemCode, T2.PTC
FROM        dbo.FOrderItems LEFT OUTER JOIN
                      (SELECT     dbo.vendRcvdDetail.OrderNo, dbo.vendRcvdDetail.ItemCode, dbo.vendRcvdDetail.LotNo + ' (' + CAST(dbo.vendRcvdDetail.RcvdQty AS VARCHAR(5)) + ')' AS PTC
                       FROM        dbo.vendRcvdDetail WITH (NOLOCK) INNER JOIN
                                             (SELECT     MAX(EntryID) AS MAXEntryID
                                              FROM        dbo.vendRcvdDetail WITH (NOLOCK)
                                              GROUP BY LotNo) AS T1 ON dbo.vendRcvdDetail.EntryID = T1.MAXEntryID) AS T2 ON dbo.FOrderItems.OrderNo = T2.OrderNo AND dbo.FOrderItems.ItemCode = T2.ItemCode
GO

CREATE OR ALTER VIEW [dbo].[VEmpOTHrs_New]
AS
SELECT     EmpID, DT, SUM(PayableHrs) AS ValidOTHrs
FROM         dbo.EmpTimes
WHERE     (OverTime = 1) AND  (DateName(WeekDay,DT)<>'Sunday')
AND DT NOT IN (select DT FROM Holidays)
GROUP BY EmpID, DT
UNION ALL
SELECT     EmpID, DT, SUM(PayableHrs) AS ValidOTHrs
FROM         dbo.EmpTimes
WHERE (DateName(WeekDay,DT)<>'Sunday')
AND DT IN (select DT FROM Holidays)
GROUP BY EmpID, DT
GO

CREATE OR ALTER VIEW [dbo].[VClaims_Statistics]
AS
SELECT DispatchListNo,CustCode,DT,TotalQty AS DispatchQty,0 AS ClaimQty FROM VDispatchList
UNION ALL
SELECT CustomerComplaints.ComplaintNo,CustomerComplaints.CustCode,CustomerComplaints.DT,0,CustomerComplaints_Detail.Qty FROM CustomerComplaints 
	INNER JOIN CustomerComplaints_Detail ON CustomerComplaints.EntryID=CustomerComplaints_Detail.RefID
GO

CREATE OR ALTER VIEW [dbo].[VFOrderItems_Lots]
AS
SELECT        CustCode, Country, OrderNo, InternalRefNo, CompItemCode, DeliveryDT, Qty, ShippedQty, DeliveryStatus, ItemName, ID, DT, ItemCode, Description, Packaging, OrderDeliveryDT, Quality, ItemQuality, GroupID, Remarks, SortNo, 
                         Price, Item_Finishing_Type, dbo.RunningLots(OrderNo, CompItemCode) AS Lot_Processes
FROM            dbo.VFOrderItems
GO

CREATE OR ALTER VIEW [dbo].[VCustomPList_Itemwise]
AS
SELECT     TOP (100) PERCENT MIN(CartonFrom) AS FromCartonNo, MAX(CartonTo) AS ToCartonNo, CustomInvoice, OrderItemID, SUM(Qty) AS Expr1, COUNT(*) AS Tots
FROM        dbo.CustomPList
--WHERE     (CustomInvoice = '2322311')
GROUP BY CustomInvoice, OrderItemID
ORDER BY FromCartonNo
GO

CREATE OR ALTER VIEW [dbo].[VItemsRMCompWithLocationWiseStatus]
AS
SELECT        dbo.ItemsRMComp.EntryID, dbo.ItemsRMComp.ItemID, dbo.ItemsRMComp.RMID, dbo.ItemsRMComp.Qty, dbo.ItemsRMComp.ProcessID, dbo.VRM.RMName AS Description, dbo.Processes.Description AS ProcDesc, 
                         dbo.VRM.Description AS GroupDescription, dbo.Items.ItemName, dbo.VRM.RMID1, dbo.VRM.GroupID, 
						 dbo.VRM.QtyInStock,dbo.ItemsRMComp.Functional_Status,
						 VMaterialLocationWiseStatus.QtyRcvd,VMaterialLocationWiseStatus.QtyIssued,VMaterialLocationWiseStatus.QtyPlaced,
						 VMaterialLocationWiseStatus.StoreName,VMaterialLocationWiseStatus.RackNo,VMaterialLocationWiseStatus.ShelfNo

FROM            dbo.ItemsRMComp INNER JOIN
                         dbo.VRM ON dbo.ItemsRMComp.RMID = dbo.VRM.RMID INNER JOIN
                         dbo.Items ON dbo.ItemsRMComp.ItemID = dbo.Items.ItemID LEFT OUTER JOIN
                         dbo.Processes ON dbo.ItemsRMComp.ProcessID = dbo.Processes.ProcessID
						 LEFT OUTER JOIN VMaterialLocationWiseStatus ON VRM.RMID1=VMaterialLocationWiseStatus.MaterialID
GO

CREATE OR ALTER VIEW dbo.VItem_RunningLots
AS
SELECT     ItemCode, COUNT(*) AS RunningLots, SUM(Qty) AS Qty
FROM        dbo.VRunningLots
GROUP BY ItemCode
GO

CREATE OR ALTER VIEW dbo.VCustomInvoiceDetail_From_PList_Total
AS
SELECT     CustomInvoice, OrderNo, CompItemID, SUM(Qty) AS TotalQty
FROM        dbo.VCustomInvoiceDetail_From_PList
GROUP BY CustomInvoice, OrderNo, CompItemID
GO

CREATE OR ALTER VIEW dbo.VMakerBalance_Long
AS
SELECT     AccNo, SUM(Amount) AS Balance
FROM        dbo.VMakerAdvancesLedger
GROUP BY AccNo
GO

CREATE OR ALTER VIEW [dbo].[VItemOpenPOs_itemwise]
AS
SELECT ItemCode,SUM(Qty) AS OpenPOQty FROM VItemOpenPOs GROUP BY ItemCode
GO

CREATE OR ALTER VIEW dbo.VRunningLots_StockOrder
AS
SELECT     OrderNo, ItemCode, RunningQty
FROM        dbo.VRunningLots_Summary
WHERE     (OrderNo IN ('Stock-Order', 'Stock-OrderIss'))
GO

CREATE OR ALTER VIEW dbo.VVendIssued_rpt
AS
SELECT     dbo.VendIssued.EntryID, dbo.VendIssued.VendID, dbo.VendIssued.DT, dbo.VendIssued.RecieptID, dbo.VendIssued.UserID, dbo.VendIssued.ProcessID, dbo.VendIssued.ItemID, dbo.VendIssued.UserName, dbo.VendIssued.MachineName, 
                  dbo.VendIssued.SpecialInstructions, dbo.VendIssued.VchrNo, dbo.VendIssued.Authorized, dbo.VendIssued.ExcessQtyPercentage, dbo.VendIssued.MaximumRcvingsAgainstPO, dbo.VendIssued.ProcessOrderNo, dbo.VendIssued.MasterPONo, 
                  dbo.VendIssued.SampleProvided, dbo.VendIssued.DrawingProvided, dbo.VendIssued.ForgingProvided, dbo.VendIssued.SteelProvided, dbo.VendIssued.Closed, dbo.VendIssued.IssEmpID, dbo.VendIssued.SteelType_RefID, dbo.VendIssued.AuthUserName, 
                  dbo.VendIssued.AuthMachineName, dbo.VendIssued.AuthEntryDT, ISNULL(T1.Posted, 0) AS Posted
FROM        dbo.VendIssued LEFT OUTER JOIN
                      (SELECT     VI_RefID, SUM(CASE WHEN ISNULL(VI_RefID, 0) > 0 THEN 1 ELSE 0 END) AS Posted
                       FROM        dbo.RawMaterialIssuance
                       GROUP BY VI_RefID) AS T1 ON dbo.VendIssued.EntryID = T1.VI_RefID
GO

CREATE OR ALTER VIEW [dbo].[VClosedLots_Simple_Main]
AS
SELECT        DISTINCT T1.ItemCode, T1.OrderNo, T1.LotNo
FROM            (SELECT        ItemCode, LotNo, OrderNo, Description, IssQty - RcvdQty AS Qty, ProcessID, VendID, ReWorkLot, DT, 0 AS LotType,0 AS VRD_EntryID
                          FROM            dbo.VVendIssdDetail_ForRunningLots
                          WHERE        (LotNo <> '0') AND (IssQty - RcvdQty > 0) AND (EntryID NOT IN
                                                        (SELECT        Issue_RefID
                                                          FROM            dbo.VendRcvdDetail))
                          UNION
                          SELECT        ItemCode, LotNo, OrderNo, Description, RcvdQty - IssQty - ISNULL(Wastage, 0) - ISNULL(ReWorkQty, 0) AS Qty, ProcessID, VendID, ReWorkLot, DT, 1 AS LotType,dbo.VVendRcvdDetail_Simple.EntryID AS VRD_EntryID
                          FROM            dbo.VVendRcvdDetail_Simple
                          WHERE        (LotNo <> '0') AND (RcvdQty - IssQty - ISNULL(Wastage, 0) - ISNULL(ReWorkQty, 0) > 0) AND (EntryID NOT IN
                                                       (SELECT        Rcvd_RefID
                                                         FROM            dbo.VendIssdDetail)) AND (ISNULL(Opening_RefID, 0) = 0)) AS T1 LEFT OUTER JOIN
                         dbo.VLotWithR2InDate ON T1.LotNo = dbo.VLotWithR2InDate.LotNo LEFT OUTER JOIN
                         dbo.VItemPolishingProcessSNo ON T1.ItemCode = dbo.VItemPolishingProcessSNo.ItemCode LEFT OUTER JOIN
                         dbo.ItemProcesses ON T1.ItemCode = dbo.ItemProcesses.ItemID AND dbo.ItemProcesses.ProcessID = T1.ProcessID
WHERE        (T1.LotNo IN
                             (SELECT        LotNo
                               FROM            dbo.Lots_Closed))
--ORDER BY T1.ProcessID
GO

CREATE OR ALTER VIEW [dbo].[VItemsWithShelfWiseStock_Old]
AS
SELECT dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, T1.ItemID, T1.RcvdQty - ISNULL(T1.IssdQty, 0) AS NetQty, T1.Shelf_RefID, T2.Remarks, dbo.VStoreShelfs.Store_RefID
FROM  dbo.VStoreShelfs INNER JOIN
             (SELECT ItemID, Shelf_RefID, SUM(RcvdQty) AS RcvdQty, SUM(IssdQty) AS IssdQty
            FROM  (SELECT dbo.RcvItemsSimpleDetail.ItemID, dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID, SUM(dbo.RcvItemsSimpleDetail_Placement.RcvdQty) AS RcvdQty, 0 AS IssdQty
                     FROM  dbo.RcvItemsSimpleDetail_Placement INNER JOIN
                              dbo.RcvItemsSimpleDetail ON dbo.RcvItemsSimpleDetail_Placement.RISD_RefID = dbo.RcvItemsSimpleDetail.EntryID
                     GROUP BY dbo.RcvItemsSimpleDetail.ItemID, dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID
                     UNION ALL
                     SELECT dbo.IssItemsSimpleDetail.ItemID, dbo.IssItemsSimpleDetail_More.Shelf_RefID, 0 AS RcvdQty, SUM(dbo.IssItemsSimpleDetail_More.IssdQty) AS IssdQty
                     FROM  dbo.IssItemsSimpleDetail INNER JOIN
                              dbo.IssItemsSimpleDetail_More ON dbo.IssItemsSimpleDetail.EntryID = dbo.IssItemsSimpleDetail_More.IISD_RefID
                     GROUP BY dbo.IssItemsSimpleDetail.ItemID, dbo.IssItemsSimpleDetail_More.Shelf_RefID) AS TInner1
            GROUP BY ItemID, Shelf_RefID) AS T1 ON dbo.VStoreShelfs.EntryID = T1.Shelf_RefID LEFT OUTER JOIN
             (SELECT dbo.VRcvitemsSimpleDetail_Placement.ItemID, dbo.VRcvitemsSimpleDetail_Placement.Shelf_RefID, dbo.VRcvitemsSimpleDetail_Placement.Remarks
            FROM  dbo.VRcvitemsSimpleDetail_Placement INNER JOIN
                         (SELECT MAX(EntryID) AS MaxEntryID
                        FROM  dbo.VRcvitemsSimpleDetail_Placement AS VRcvitemsSimpleDetail_Placement_1
                        GROUP BY ItemID, Shelf_RefID) AS TMax ON dbo.VRcvitemsSimpleDetail_Placement.EntryID = TMax.MaxEntryID) AS T2 ON T1.ItemID = T2.ItemID AND T1.Shelf_RefID = T2.Shelf_RefID
WHERE (T1.RcvdQty - ISNULL(T1.IssdQty, 0) > 0)
GO

CREATE OR ALTER VIEW [dbo].[VLots_With_SOADetails]
AS
SELECT        TLots.LotNo, dbo.RcvItemsSimpleDetail.LotNo_Manual AS LotNo_SOA, dbo.Lots_List.Batch_No AS BatchNo_SOA, dbo.Lots_List.Mill_Certificate_No AS Mil_Certificate_No_SOA, 
                         dbo.StockOrderAdjustmentsDetail.Qty AS Qty_SOA
FROM            dbo.StockOrderAdjustments INNER JOIN
                             (SELECT        LotNo, MIN(EntryID) AS MinEntryID
                               FROM            dbo.VendRcvdDetail
                               GROUP BY LotNo) AS TLots ON dbo.StockOrderAdjustments.VID_RefID = TLots.MinEntryID INNER JOIN
                         dbo.StockOrderAdjustmentsDetail ON dbo.StockOrderAdjustments.EntryID = dbo.StockOrderAdjustmentsDetail.SOA_RefID INNER JOIN
                         dbo.RcvItemsSimpleDetail ON dbo.StockOrderAdjustmentsDetail.RCV_ISD_RefID = dbo.RcvItemsSimpleDetail.EntryID INNER JOIN
                         dbo.Lots_List ON dbo.RcvItemsSimpleDetail.LotNo_Manual = dbo.Lots_List.LotNo
GO

CREATE OR ALTER VIEW [dbo].[VVendRcvdDetail_QC_Report_PIP]
AS
SELECT dbo.VendRcvdDetail_QC_Report_PIP.VRD_RefID, dbo.VendRcvdDetail_QC_Report_PIP.PIP_RefID, dbo.VendRcvdDetail_QC_Report_PIP.DT, dbo.VendRcvdDetail_QC_Report_PIP.EmpID, dbo.VendRcvdDetail_QC_Report_PIP.Pieces, dbo.VendRcvdDetail_QC_Report_PIP.Remarks, dbo.VendRcvdDetail_QC_Report_PIP.Action, dbo.Process_Inspection_Points.Point_Description, 
         dbo.VEmp.name, dbo.VEmp.Designation, dbo.VEmp.DeptName
FROM  dbo.VendRcvdDetail_QC_Report_PIP INNER JOIN
         dbo.Process_Inspection_Points ON dbo.VendRcvdDetail_QC_Report_PIP.PIP_RefID = dbo.Process_Inspection_Points.EntryID LEFT OUTER JOIN
         dbo.VEmp ON dbo.VendRcvdDetail_QC_Report_PIP.EmpID = dbo.VEmp.empid
GO

CREATE OR ALTER VIEW [dbo].[VRunningLots_Simple_WPP]
AS
SELECT        dbo.VRunningLots_Simple_Main.ItemCode, dbo.VRunningLots_Simple_Main.LotNo, dbo.VRunningLots_Simple_Main.OrderNo, dbo.VRunningLots_Simple_Main.Description
						,dbo.VRunningLots_Simple_Main.Qty,dbo.VRunningLots_Simple_Main.ProcessID, dbo.VRunningLots_Simple_Main.VendID, dbo.VRunningLots_Simple_Main.ReWorkLot
						,dbo.VRunningLots_Simple_Main.R2InDT, dbo.VRunningLots_Simple_Main.PolishingItemSNo,dbo.VRunningLots_Simple_Main.SNO, dbo.VRunningLots_Simple_Main.DT
						,T1.MaxSno, dbo.VRunningLots_Simple_Main.LotType,dbo.VRunningLots_Simple_Main.VRD_EntryID
						,dbo.VRunningLots_Simple_Main.Lot_Available_On_ProcessID
FROM            dbo.VRunningLots_Simple_Main LEFT OUTER JOIN
                             (SELECT        LotNo, MAX(SNO) AS MaxSno
                               FROM            dbo.VRunningLots_Simple_Main AS VRunningLots_Simple_Main_1
                               GROUP BY LotNo) AS T1 ON dbo.VRunningLots_Simple_Main.LotNo = T1.LotNo AND dbo.VRunningLots_Simple_Main.SNO = T1.MaxSno
GO

CREATE OR ALTER VIEW [dbo].[VLot_With_TrayNo]
AS
SELECT dbo.vendRcvdDetail.LotNo, dbo.VendRcvdDetail_QC_Report.TrayNo
FROM  dbo.VendRcvdDetail_QC_Report INNER JOIN
         dbo.vendRcvdDetail ON dbo.VendRcvdDetail_QC_Report.VRD_RefID = dbo.vendRcvdDetail.EntryID
GO

CREATE OR ALTER VIEW [dbo].[VLot_With_ForgeBatchNo]
AS
SELECT dbo.vendRcvdDetail.LotNo, dbo.VendRcvdDetailPO.RcvID
FROM  dbo.VendIssdDetail INNER JOIN
         dbo.VendIssued ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
         dbo.RawMaterialIssuance ON dbo.VendIssued.EntryID = dbo.RawMaterialIssuance.VI_RefID INNER JOIN
         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
         dbo.RMID_MLS_Details ON dbo.RawMaterialIssuanceDetail.EntryID = dbo.RMID_MLS_Details.RMID_RefID INNER JOIN
         dbo.MaterialLocationwiseStatus ON dbo.RMID_MLS_Details.MLS_RefID = dbo.MaterialLocationwiseStatus.EntryID INNER JOIN
         dbo.VendRcvdDetailPO ON dbo.MaterialLocationwiseStatus.Rcvd_RefID = dbo.VendRcvdDetailPO.EntryID INNER JOIN
         dbo.vendRcvdDetail ON dbo.VendIssdDetail.EntryID = dbo.vendRcvdDetail.Issue_RefID
GO

CREATE OR ALTER VIEW [dbo].[VItems_StockReport_New]
AS
SELECT     dbo.VItems.CatID, dbo.VItems.ItemID, dbo.VItems.ItemName, dbo.VItems.Unit, dbo.VItems.Type, dbo.VItems.ItemSize, dbo.VItems.SizeUnit, dbo.VItems.ItemUsage, dbo.VItems.FinQuality, dbo.VItems.ItemGroup, dbo.VItems.InActive, TSF.SFStock, 
                  TForging.ForgingStock, dbo.VItems.MinLevel, dbo.VItems.MaxLevel, dbo.VItems.ReOrderLevel, TFinished.InHand, TRunning.InProductionQty, dbo.VStoreShelfs.ShelfNo, TFinished.Shelf_RefID, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.StoreName, 
                  dbo.VItems.PriceForCost, dbo.VItems.FillingPrice, dbo.VItems.GroupID
FROM        dbo.VStoreShelfs RIGHT OUTER JOIN
                      (SELECT     ItemID, SUM(NetQty) AS InHand, MAX(Shelf_RefID) AS Shelf_RefID
                       FROM        dbo.VItemsWithShelfWiseStock_Simple
                       GROUP BY ItemID) AS TFinished ON dbo.VStoreShelfs.EntryID = TFinished.Shelf_RefID RIGHT OUTER JOIN
                  dbo.VItems LEFT OUTER JOIN
                      (SELECT     ItemID, SUM(Qty) AS SFStock
                       FROM        dbo.VItemSFStock
                       GROUP BY ItemID) AS TSF ON dbo.VItems.ItemID = TSF.ItemID LEFT OUTER JOIN
                      (SELECT     dbo.ItemsRMComp.ItemID, SUM(dbo.VRM.QtyInStock) AS ForgingStock
                       FROM        dbo.ItemsRMComp INNER JOIN
                                         dbo.VRM ON dbo.VRM.RMID = dbo.ItemsRMComp.RMID
                       GROUP BY dbo.ItemsRMComp.ItemID) AS TForging ON dbo.VItems.ItemID = TForging.ItemID ON TFinished.ItemID = dbo.VItems.ItemID LEFT OUTER JOIN
                      (SELECT     dbo.VRunningLots_Simple_PHF.ItemCode, SUM(dbo.VRunningLots_Simple_PHF.Qty) AS InProductionQty
                       FROM        dbo.VRunningLots_Simple_PHF INNER JOIN
                                         dbo.FCustomerOrders ON dbo.VRunningLots_Simple_PHF.OrderNo = dbo.FCustomerOrders.OrderNo
                       WHERE     (dbo.FCustomerOrders.CustCode IN ('Stock'))
                       GROUP BY dbo.VRunningLots_Simple_PHF.ItemCode) AS TRunning ON dbo.VItems.ItemID = TRunning.ItemCode

WHERE TFinished.InHand>0
GO

CREATE OR ALTER VIEW [dbo].[VEmpProductivityReport_Production_New]
AS
SELECT dbo.Employees.empid, dbo.Employees.name, dbo.vendRcvdDetail.ItemCode, dbo.Items.ItemName, VEmpTimes2.DT, dbo.Processes.Description, dbo.VendReceived.ProcessID, ROUND(dbo.vendRcvdDetail.RcvdQty / TCount.EmpCount, 0) AS RcvdQty, 0 AS Type, CAST(CONVERT(VARCHAR(50), dbo.VendReceived.DT, 6) AS DATETIME) AS DTOnly, dbo.vendRcvdDetail.LotNo, 
         dbo.Departments.name AS Dname, TEmpTarget.Qty, dbo.VendReceived.OverTime, dbo.Employees.deptid, TEmpTargetOT.OTQty, TRegularGroupTargets.Qty AS GroupTargetQtyRegular, TOTGroupTargets.Qty AS GroupTargetQtyOverTime, TOTGroupTargets.GroupAvgOT, TRegularGroupTargets.GroupAvgRegular,
		 VEmpTimes2.FirstInTime,VEmpTimes2.SecondOutTime,ItemGroups.Description AS ItemGroupName
FROM VEmpTimes2 LEFT JOIN 
         dbo.VendReceived_Employees ON VEmpTimes2.empid=VendReceived_Employees.EmpID 
		 --dbo.VendReceived.EntryID = dbo.VendReceived_Employees.VR_RefID  LEFT JOIN--INNER JOIN
		 LEFT JOIN dbo.VendReceived ON dbo.VendReceived.EntryID = dbo.VendReceived_Employees.VR_RefID --AND VEmpTimes2.DT=VendReceived.DT  
		 LEFT JOIN --INNER JOIN

         dbo.Employees ON VEmpTimes2.EmpID = dbo.Employees.empid LEFT JOIN --INNER JOIN
         dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID LEFT JOIN --INNER JOIN
         dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID LEFT JOIN --INNER JOIN
         dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID LEFT JOIN --INNER JOIN
         dbo.Processes ON dbo.VendReceived.ProcessID = dbo.Processes.ProcessID LEFT JOIN --INNER JOIN
         dbo.Departments ON dbo.Employees.deptid = dbo.Departments.deptid LEFT OUTER JOIN
             (SELECT EmpID, ProcessID, GroupID, Qty
            FROM  dbo.EmpDailyTargets
            WHERE (OverTime = 0)) AS TEmpTarget 
			ON dbo.Processes.ProcessID = TEmpTarget.ProcessID AND dbo.Items.GroupID = TEmpTarget.GroupID AND dbo.Employees.empid = TEmpTarget.EmpID LEFT OUTER JOIN

             (SELECT EmpID, ProcessID, GroupID, Qty AS OTQty
            FROM  dbo.EmpDailyTargets AS EmpDailyTargets_1
            WHERE (OverTime = 1)) AS TEmpTargetOT ON dbo.Processes.ProcessID = TEmpTargetOT.ProcessID AND dbo.Items.GroupID = TEmpTargetOT.GroupID AND dbo.Employees.empid = TEmpTargetOT.EmpID LEFT OUTER JOIN
             (SELECT VR_RefID, COUNT(VR_RefID) AS EmpCount
            FROM  dbo.VendReceived_Employees AS VendReceived_Employees_1
            GROUP BY VR_RefID) AS TCount ON dbo.VendReceived.EntryID = TCount.VR_RefID LEFT OUTER JOIN
             (SELECT EmpID, SUM(Qty) AS Qty, AVG(Qty) AS GroupAvgRegular
            FROM  dbo.EmpDailyTargets AS EmpDailyTargets_Group
            WHERE (OverTime = 0)
            GROUP BY EmpID) AS TRegularGroupTargets ON dbo.Employees.empid = TRegularGroupTargets.EmpID LEFT OUTER JOIN
             (SELECT EmpID, SUM(Qty) AS Qty, AVG(Qty) AS GroupAvgOT
            FROM  dbo.EmpDailyTargets AS EmpDailyTargets_GroupOT
            WHERE (OverTime = 1)
            GROUP BY EmpID) AS TOTGroupTargets ON dbo.Employees.empid = TOTGroupTargets.EmpID
--WHERE VEmpTimes2.DT=VendReceived.DT
GO

-- ====================================================================================================
-- PART 6: STORED PROCEDURES
-- ====================================================================================================
CREATE OR ALTER PROCEDURE Running_Lots_Summary_Hubwise(@DTFrom DATETIME,@DTTo DATETIME,@OrderNo VARCHAR(50)='0')

AS
BEGIN

	SET NOCOUNT ON;

    SELECT 
	COUNT(DISTINCT (CASE WHEN Hub_Name='H1' THEN ItemCode ELSE NULL END)) AS H1_Items
	,COUNT(DISTINCT (CASE WHEN Hub_Name='H2' THEN ItemCode ELSE NULL END)) AS H2_Items
	,COUNT(DISTINCT (CASE WHEN Hub_Name='H3' THEN ItemCode ELSE NULL END)) AS H3_Items
	,COUNT(DISTINCT (CASE WHEN Hub_Name='H4' THEN ItemCode ELSE NULL END)) AS H4_Items
	,COUNT(DISTINCT (CASE WHEN Hub_Name='H5' THEN ItemCode ELSE NULL END)) AS H5_Items
	,COUNT(DISTINCT (CASE WHEN Hub_Name='H6' THEN ItemCode ELSE NULL END)) AS H6_Items
	,SUM(CASE WHEN Hub_Name='H1' THEN Qty ELSE 0 END) AS H1_Qty
	,SUM(CASE WHEN Hub_Name='H2' THEN Qty ELSE 0 END) AS H2_Qty
	,SUM(CASE WHEN Hub_Name='H3' THEN Qty ELSE 0 END) AS H3_Qty
	,SUM(CASE WHEN Hub_Name='H4' THEN Qty ELSE 0 END) AS H4_Qty
	,SUM(CASE WHEN Hub_Name='H5' THEN Qty ELSE 0 END) AS H5_Qty
	,SUM(CASE WHEN Hub_Name='H6' THEN Qty ELSE 0 END) AS H6_Qty
	FROM VRunningLots
	INNER JOIN ItemProcessGroups ON VRunningLots.ItemCode=ItemProcessGroups.ItemID
	INNER JOIN ProcessGroupsProcesses ON ItemProcessGroups.PG_RefID=ProcessGroupsProcesses.Group_RefID AND VRunningLots.ProcessID=ProcessGroupsProcesses.Process_RefID
	WHERE VRunningLots.DT BETWEEN @DTFrom AND @DTTo
	AND (VRunningLots.OrderNo=@OrderNo OR @OrderNo IN('0',''))
	GROUP BY Hub_Name

END
GO

-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[User_Activity_Report_SP] (@UserName VARCHAR(50),@DTFrom DATETIME,@DTTO DATETIME)

AS
BEGIN

	SET @DTFrom=CAST(CONVERT(VARCHAR(50),@DTFrom,6) AS DATETIME)
	SET @DTTo=CAST(CONVERT(VARCHAR(50),@DTTo,6) AS DATETIME)
	-- SET NOCOUNT ON added to prevent extra result sets from
	-- interfering with SELECT statements.
	SET NOCOUNT ON;

	SELECT T1.UserName,T1.DT,T1.ItemCode,T1.Qty,T1.ProcessID,T1.EntryType,Items.ItemName,
		   Processes.Description AS Process_Description,DTEntry,MachineName
	 FROM (
		SELECT VI.UserName,VI.DT,VID.ItemCode,VID.IssQty AS Qty,VI.ProcessID,
		CASE WHEN MasterPONo IS NULL THEN 'Process Issuance' ELSE 'Purcahse Order' END AS EntryType ,
		VI.DTEntry,VI.MachineName
		FROM VendIssued VI
		INNER JOIN VendIssdDetail VID ON VI.EntryID=VID.RefID 	
		INNER JOIN Makers ON VI.VendID=Makers.VendID
		WHERE VI.DT BETWEEN @DTFrom AND @DTTo
		AND VI.UserName=@UserName

	UNION ALL


	SELECT VR.UserName,VR.DT,VRD.ItemCode,VRD.RcvdQty,VRD.ProcessID,CASE WHEN VI.MasterPONo IS NULL THEN 'Process Receiving' ELSE 'Receiving' END AS EntryType,
		 VR.EntryDT,VR.MachineName
	FROM VendReceived VR 
		INNER JOIN VendRcvdDetail VRD ON VR.EntryID=VRD.RefID
		INNER JOIN VendIssued VI ON VR.Issuance_RefID=VI.EntryID
		WHERE VR.DT BETWEEN @DTFrom AND @DTTo
		AND VR.UserName=@UserName
		) T1

		INNER JOIN Items ON T1.ItemCode=Items.ItemID
		INNER JOIN Processes ON T1.ProcessID=Processes.ProcessID
		
END


SELECT * FROM VendIssued
GO

CREATE OR ALTER PROCEDURE [dbo].[PrintItemLabelsCustomerWise_SP] (@CustCode VARCHAR(50),@ItemID AS VARCHAR(255),@No AS INT,@PONo AS VARCHAR(255),@Qty AS INT) AS

BEGIN

	DECLARE @TempTB TABLE(AutoEntryID INT IDENTITY (1, 1),ItemNo INT,ItemID VARCHAR(255))

	DECLARE @ItemNo AS INT


	DECLARE @iCounter AS INT
	SET @iCounter=1
	WHILE @iCounter<=@No
	BEGIN
		INSERT INTO @TempTB(ItemNo,ItemID) VALUES(@iCounter,@ItemID)
		SET @iCounter=@iCounter+1
	END
			

END

SELECT TempTB.*,ItemName,@PONo AS PONo,@Qty AS Qty
	,FCustomerCatalog.ItemID AS Customer_ItemID	
	FROM @TempTB TempTB
	INNER JOIN Items ON Items.ItemID=TempTB.ItemID
	INNER JOIN FCustomerCatalog ON Items.ItemID=FCustomerCatalog.CompItemID AND FCustomerCatalog.CustCode=@CustCode
GO

CREATE OR ALTER PROCEDURE [dbo].[VendorLoanBalanceReport_SP] (@DT AS DATETIME,@InActive AS BIT) AS
SET @DT=CAST(CONVERT(VARCHAR(50),@DT,6) AS DATETIME)

SELECT     TotalAmountTaken-TotalAmountCleared AS LongTermBalance, VVendersAndMakers.SubAccOf, VVendersAndMakers.AccTitle_Parent, VVendersAndMakers.AccNo, VVendersAndMakers.AccTitle,VVendersAndMakers.MakerNo,
                      Amount-AmountCleared AS STLoan,ActualDeductionAmount AS LTLoanDed,Active
FROM         VVendersAndMakers
		LEFT OUTER JOIN VMakerAdvancesShortDeduction ON VVendersANDMakers.AccNo=VMakerAdvancesShortDeduction.AccNo
		LEFT OUTER JOIN VMakerAdvancesDeduction ON VVendersAndMakers.AccNo=VMakerAdvancesDeduction.AccNo
	WHERE (Active=0 OR @InActive=0)
GO

CREATE OR ALTER PROCEDURE [dbo].[ProductionOrderReportPHF_SP_Old] (@OrderNo AS VARCHAR(255)) AS

BEGIN
	SET ANSI_NULLS ON
	
	SET ARITHABORT ON
	

	SELECT     dbo.VrptOrders.OrderNo, dbo.VrptOrders.DT, dbo.VrptOrders.TradeTerms, dbo.VrptOrders.CustCode, dbo.VrptOrders.Country, dbo.VrptOrders.PartialShipment, 
                      dbo.VrptOrders.PaymentTerms, dbo.VrptOrders.TransShipment, dbo.VrptOrders.Packaging, dbo.VrptOrders.DeliveryDT, dbo.VrptOrders.BatchNo, 
                      dbo.VrptOrders.CompanyRefID, dbo.VrptOrders.StampDT, dbo.VrptOrders.Quality, dbo.VrptOrders.InternalRefNo, dbo.VrptOrders.OrderRcvdVia, dbo.VrptOrders.ID, 
                      dbo.VrptOrders.ItemCode, dbo.VrptOrders.Price, dbo.VrptOrders.Qty, dbo.VrptOrders.InvQty, dbo.VrptOrders.ItemName, dbo.VrptOrders.Description, 
                      dbo.VrptOrders.ItemID, dbo.VrptOrders.CompItemID, dbo.VrptOrders.Curr, dbo.VrptOrders.Unit, dbo.VrptOrders.Name, dbo.VrptOrders.Address, 
                      dbo.VrptOrders.CustomPrice, dbo.VrptOrders.CustomDescription, dbo.VrptOrders.ItemSize, dbo.VrptOrders.SizeUnit, dbo.VrptOrders.SteelType, dbo.VrptOrders.Gage, 
                      dbo.VrptOrders.ItemColor, dbo.VrptOrders.BarcodeNo, dbo.VrptOrders.PackingMode, dbo.VrptOrders.MasterCartonL, dbo.VrptOrders.MasterCartonW, 
                      dbo.VrptOrders.MasterCartonH, dbo.VrptOrders.SmallCartonL, dbo.VrptOrders.SmallCartonW, dbo.VrptOrders.SmallCartonH, dbo.VrptOrders.PolyBag, 
                      dbo.VrptOrders.SpecialInstructions, dbo.VrptOrders.StampInstructions, dbo.VrptOrders.PackingInstructions, dbo.VrptOrders.UnitItems, dbo.VrptOrders.CustomerColor, 
                      dbo.VrptOrders.ShippedQty, dbo.VrptOrders.ItemNameUrdu, dbo.VrptOrders.InHand, dbo.VrptOrders.SortNo, dbo.VrptOrders.MaxLotSize, dbo.VrptOrders.FinQuality
                      ,dbo.VrptOrders.Type, TabPO.RecieptID, TabPO.IssQty, TabAdj.AdjQty
                      ,TPTC.PTC
                      ,TProcesses.Processes
                      ,TPOQty.POQty
                      ,TPONo.PONos
                      ,TabPacked.PackQty
                      ,TCartons.Cartons
                      ,TabQC.RcvdQtyQC,TabQC.WastageQC,TabQC.ReWorkQtyQC,TabInsp.RcvdQtyInsp,TabInsp.WastageInsp,TabInsp.ReWorkQtyInsp,ReWorkQtyQCBalance,TotalQtyRcvd,TotalTransferred,ReWorkQtyInspBalance
                      ,TIMR.InitialMakerRcvings
                      ,DeliveryDTItem,DeliveryStatus,StampsItem,QualityItem,Remarks
					  ,TPOMN.POMakerName
					  ,VenderName,ReturnDT,GroupDescription,GroupID,CompanyName,FinishedWeight,SmallBoxPcs,MasterCartonSmallBoxes
					  --,dbo.VrptOrders.EmpID,dbo.VrptOrders.EmpName
					  ,VItemSFStock.Qty AS SFQty
					  ,VrptOrders.Item_Edited
					  ,VrptOrders.OrderRevisionNo
					  ,VrptOrders.ShippingMode
					  ,VrptOrders.Item_Finishing_Type_Text
FROM         dbo.VrptOrders WITH (NOLOCK) 
LEFT OUTER JOIN VItemSFStock ON dbo.VrptOrders.CompItemCode=VItemSFStock.ItemID
LEFT OUTER JOIN Companies WITH (NOLOCK)ON VrptOrders.CompanyRefID=Companies.EntryID LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, RecieptID, IssQty,VenderName,ReturnDT
                            FROM          dbo.VVendIssdDetail WITH (NOLOCK) INNER JOIN
                            (SELECT     MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo AND VendID<>653 GROUP BY OrderNo, ItemCode) TI1 ON dbo.VVendIssdDetail.EntryID=TI1.MinEntryID) TabPO ON dbo.VrptOrders.OrderNo = TabPO.OrderNo AND 
                      dbo.VrptOrders.CompItemID = TabPO.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemID, SUM(Qty) AS AdjQty
                            FROM          StockOrderAdjustments WITH (NOLOCK) WHERE OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemID) TabAdj ON dbo.VrptOrders.OrderNo = TabAdj.OrderNo AND dbo.VrptOrders.CompItemID = TabAdj.ItemID LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(Qty) AS PackQty
                            FROM          VDispatchListDetail  WITH (NOLOCK) WHERE OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabPacked ON dbo.VrptOrders.OrderNo = TabPacked.OrderNo AND 
                      dbo.VrptOrders.CompItemID = TabPacked.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(RcvdQty) AS RcvdQtyQC, SUM(Wastage + LostQty) AS WastageQC, SUM(VendRcvdDetailReWorkDetail.Qty) AS ReWorkQtyQC, 
                                                   SUM(VendRcvdDetailReWorkDetail.Qty - VendRcvdDetailReWorkDetail.IssQty) AS ReWorkQtyQCBalance
                            FROM          VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN
                                                   VendRcvdDetailReWorkDetail  WITH (NOLOCK) ON VendRcvdDetail.EntryID = VendRcvdDetailReWorkDetail.VRD_RefID
                            WHERE      ProcessID = 69 AND ReqAuth = 0 AND ReWorkLot=0 AND OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabQC ON dbo.VrptOrders.OrderNo = TabQC.OrderNo AND dbo.VrptOrders.CompItemID = TabQC.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(RcvdQty) AS RcvdQtyInsp, SUM(Wastage + LostQty) AS WastageInsp, SUM(VendRcvdDetailReWorkDetail.Qty) AS ReWorkQtyInsp,
			SUM(VendRcvdDetailReWorkDetail.Qty - VendRcvdDetailReWorkDetail.IssQty) AS ReWorkQtyInspBalance
                            FROM          VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN
                                                   VendRcvdDetailReWorkDetail  WITH (NOLOCK) ON VendRcvdDetail.EntryID = VendRcvdDetailReWorkDetail.VRD_RefID
                            WHERE      ProcessID = 65 AND ReqAuth = 0 AND ReWorkLot=0 AND OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabInsp ON dbo.VrptOrders.OrderNo = TabInsp.OrderNo AND dbo.VrptOrders.CompItemID = TabInsp.ItemCode LEFT OUTER JOIN
		(SELECT VendRcvdDetail.OrderNo,VendRcvdDetail.ItemCode,SUM(VendRcvdDetail.RcvdQty) AS TotalQtyRcvd FROM VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN VendIssdDetail  WITH (NOLOCK) ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID 
			WHERE ISNULL(VendIssdDetail.LotNo,'0')='0' AND VendRcvdDetail.OrderNo=@OrderNo--VendRcvdDetail.EntryID IN(SELECT MIN(EntryID) FROM VendRcvdDetail WHERE ReWorkLot=0)  
			GROUP BY VendRcvdDetail.OrderNo,VendRcvdDetail.ItemCode) TTotalRcvd ON dbo.VrptOrders.OrderNo = TTotalRcvd.OrderNo AND dbo.VrptOrders.CompItemID = TTotalRcvd.ItemCode LEFT OUTER JOIN
		(SELECT OrderNo,ItemCode,SUM(Qty) AS TotalTransferred FROM TransferredToReadyFinishLotsDetail  WITH (NOLOCK) INNER JOIN VendRcvdDetail  WITH (NOLOCK) ON TransferredToReadyFinishLotsDetail.VRD_RefID=VendRcvdDetail.EntryID WHERE OrderNo=@OrderNo
			GROUP BY OrderNo,ItemCode) TTTRF ON dbo.VrptOrders.OrderNo = TTTRF.OrderNo AND dbo.VrptOrders.CompItemID = TTTRF.ItemCode 
			
			
		LEFT OUTER JOIN (SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT ','+LotNo + ' ('+CAST(RcvdQty AS VARCHAR(5)) +')' FROM VendRcvdDetail WITH (NOLOCK) 
	INNER JOIN (SELECT MAX(EntryID) AS MAXEntryID FROM VendRcvdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo GROUP BY LotNo) T1 ON VendRcvdDetail.EntryID=T1.MaxEntryID
	WHERE OrderNo=@OrderNo AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=FOrderItems.CompItemCode  ORDER BY LotNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS PTC
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPTC ON VrptOrders.OrderNo=TPTC.OrderNo AND VrptOrders.ItemID=TPTC.ItemCode
		

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+Description + + ' (' + CONVERT(VARCHAR(50),DT,5) + ') ('  + CAST(RcvdQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) AS VARCHAR(10)) + ')' FROM VendRcvdDetail WITH (NOLOCK) INNER JOIN VendReceived WITH (NOLOCK) ON VendReceived.EntryID=VendRcvdDetail.RefID 
	INNER JOIN Processes ON VendReceived.ProcessID=Processes.ProcessID
	INNER JOIN (SELECT MAX(EntryID) AS MAXEntryID FROM VendRcvdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=FOrderItems.CompItemCode GROUP BY LotNo) T1 ON VendRcvdDetail.EntryID=T1.MAXEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Processes
	FROM FOrderItems WHERE OrderNo=@OrderNo) TProcesses ON VrptOrders.OrderNo=TProcesses.OrderNo AND VrptOrders.ItemID=TProcesses.ItemCode

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,	
(STUFF((SELECT CHAR(13) + CHAR(10)+CAST(IssQty AS VARCHAR(5)) FROM VVendIssdDetail_Simple WITH (NOLOCK) INNER JOIN 
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND MasterPONo<>''
	AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VVendIssdDetail_Simple.EntryID=T1.MINEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POQty
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOQty ON VrptOrders.OrderNo=TPOQty.OrderNo AND VrptOrders.ItemID=TPOQty.ItemCode
	
	
	
LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,	
(STUFF((SELECT CHAR(13) + CHAR(10)+RecieptID FROM VVendIssdDetail_Simple WITH (NOLOCK) INNER JOIN 
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND ProcessID IN(172,212) 
	AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VVendIssdDetail_Simple.EntryID=T1.MINEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS PONos
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPONo ON VrptOrders.OrderNo=TPONo.OrderNo AND VrptOrders.ItemID=TPONo.ItemCode
	
LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+CAST(CartonNo AS VARCHAR(10)) + '(' + CAST(SUM(Qty) AS VARCHAR(10)) + ')' FROM VDispatchListDetail_Adv WITH (NOLOCK) WHERE OrderNo=@OrderNo
	AND VDispatchListDetail_Adv.OrderNo=FOrderItems.OrderNo AND VDispatchListDetail_Adv.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,CartonNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Cartons
	FROM FOrderItems WHERE OrderNo=@OrderNo) TCartons ON VrptOrders.OrderNo=TCartons.OrderNo AND VrptOrders.ItemID=TCartons.ItemCode

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+VendRcvdDetail.LotNo+ ' (' + CAST(SUM(VendRcvdDetail.RcvdQty) AS VARCHAR(10)) + ')' FROM VendRcvdDetail WITH (NOLOCK) 
	INNER JOIN VendIssdDetail ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID WHERE VendIssdDetail.LotNo='0' AND VendRcvdDetail.ReWorkLot=0 AND VendRcvdDetail.EntryID NOT IN(SELECT EntryID FROM LotTransferDetails)
		AND VendRcvdDetail.OrderNo=@OrderNo	
		AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=ForderItems.CompItemCode
		GROUP BY VendRcvdDetail.LotNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS InitialMakerRcvings
	FROM FOrderItems WHERE OrderNo=@OrderNo) TIMR ON VrptOrders.OrderNo=TIMR.OrderNo AND VrptOrders.ItemID=TIMR.ItemCode
	
LEFT OUTER JOIN (SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+VenderName FROM VendIssdDetail WITH (NOLOCK) INNER JOIN VendIssued WITH (NOLOCK) ON VendIssued.EntryID=VendIssdDetail.RefID INNER JOIN Makers WITH (NOLOCK) ON Makers.VendID=VendIssued.VendID INNER JOIN
	(SELECT MIN(EntryID) MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE MasterPONo<>'' AND VVendIssdDetail_Simple.OrderNo=@OrderNo AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=ForderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VendIssdDetail.EntryID=T1.MinEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POMakerName
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOMN ON VrptOrders.OrderNo=TPOMN.OrderNo AND VrptOrders.ItemID=TPOMN.ItemCode
	WHERE VrptOrders.OrderNo=@OrderNo

END
GO

CREATE OR ALTER PROCEDURE 
	[dbo].[InsertChqBookData_SP]
    @StartingFrom INT,
    @Chqs INT,
    @ManualNo NVARCHAR(50),
    @ChqBookDetail NVARCHAR(200),
    @AccNo NVARCHAR(50)	
AS
BEGIN

	SET NOCOUNT ON;
	
	INSERT INTO ChqBooks(AccNo,StartingFrom,Chqs,ManualNo,ChqBookDetail)
	VALUES 
	(@AccNo,@StartingFrom,@Chqs,@ManualNo,@ChqBookDetail)

	SELECT MAX(ChqBookNo) FROM ChqBooks;
END
GO

CREATE OR ALTER PROCEDURE [dbo].[InsertChqBookDetailData_SP] (@StartingFrom VARCHAR(50),@Chqs INT,@ChqBookNo AS INT)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @iSrNo INT,@ChqLen INT,@EndNo INT

    --SET @iSrNo = CAST(@StartingFrom AS INT);
    SET @iSrNo = 0;
    SET @ChqLen = LEN(@StartingFrom);
    SET @EndNo = @StartingFrom + @Chqs - 1;

    --CREATE TABLE #Temp(ChqBookNo VARCHAR(50), ChqNo VARCHAR(50),Issued tinyint)
    WHILE @iSrNo <= (@Chqs-1)
    BEGIN
        INSERT INTO ChqList (ChqBookNo, ChqNo,Issued)
        --INSERT INTO #Temp(ChqBookNo, ChqNo,Issued)
        VALUES (@ChqBookNo,FORMAT(@StartingFrom + @iSrNo, REPLICATE('0', @ChqLen)),0);

        SET @iSrNo = @iSrNo + 1;
    END

    SELECT @EndNo AS LastChequeNo;
    --SELECT * FROM #Temp
    --DROP TABLE #Temp;

END;
GO

CREATE OR ALTER PROCEDURE [dbo].[PTC_SP_2_9_2023] (@LotNo AS VARCHAR(50)) AS

BEGIN
SET ANSI_WARNINGS OFF

DECLARE @RepairGeneratedFrom AS VARCHAR(4000),@RepairType AS VARCHAR(255)


--IF @Repair=0
	BEGIN
	SET @RepairGeneratedFrom=''
	SET @RepairType=''
SELECT     TFOrderItems.OrderNo, TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.DT, 
                      dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.FCustomerOrders.Packaging
					  ,CASE WHEN DeliveryDTItem='1/1/1900' THEN dbo.FCustomerOrders.DeliveryDT ELSE DeliveryDTItem END AS DeliveryDT
                      ,dbo.ItemProcesses.SNO, dbo.ItemProcesses.ProcessID, dbo.Processes.Description, Tab1.RcvdQty, Tab2.LotNo, Tab1.VendID, dbo.Makers.VenderName, Tab1.RcvDT, 
                      TabIss.IssDT, TabMin.MinProcessID, Tab1.Wastage, Tab1.PassQty, dbo.Employees.empid, dbo.Employees.name, Tab1.ReWorkQty, TFOrderItems.CompItemCode, 
                      dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Items.ItemNameUrdu, EmpRcv.name AS RcvEmpName, Tab1.Rate, TMasterPO.MasterPONo
                      ,TSteelBatch.SteelBatchNo
					  --,TForgeBatch.ForgeBatchNo
					  ,TSteelBatch.ForgeBatchNo
					  , TSFRemarks.SFRemarks, TSplit.SplitQty, ISNULL(TSplit.Type, TSplitFrom.SplitTypeFrom) AS SplitType, 
                      TSplit.ToOrderNo, TSplit.ToLotNo, TSplitFrom.FromOrderNo, TSplitFrom.FromLotNo, TSplitFrom.SplitQtyFrom, TSplit.FromItemCode, TSplit.ToItemCode, 
                      TMasterPO.RecieptID, TIssFromSF.LotNo AS IssSFLotNo, TIssFromSF.IssSFRemarks, TIssFromSF.IssSFQty, TLastRcv.LotLastEntryID, 
                      dbo.VFOrderItemsWithShippedQtyItemCodeWise.ShippedQty, ISNULL(dbo.VLotWithPolishingMaker.VenderName, '') AS FromLotPolisher, 
                      ISNULL(dbo.VLotWithFirstProcessOfIssuance.VenderName, '') AS FromLotOriginator, Tab1.RcvTemperValue, TabIss.IssSpecialInstructions, 
                      dbo.FCustomerOrders.InternalRefNo, dbo.ProcessGroups.PGReference, Tab1.ReceivedEntryID, dbo.VendReceived_Employees_F(Tab1.ReceivedEntryID) 
                      AS Employees, TFOrderItems.Quality, dbo.GetAllRepairLots_F(Tab2.LotNo) AS RepairLots, TSplit.LotTransferRemarks, 
                      TSplitFrom.LotTransferRemarks AS LotTransferRemarksFrom, Tab1.UserName, Tab1.MachineName,ProcessGroupsProcesses.Hub_Name,VI_DT,VLotsWithMasterPONo.Batch_No AS VID_Batch_No,VLotsWithMasterPONo.MasterPODT
					  ,TIssFromSF.StoreName,TIssFromSF.Location
					  ,Lots_List.Batch_No AS Lots_List_Batch_No,Lots_List.Reference_LotNo,Lots_List.Mill_Certificate_No,Mill_Certificate_No_From_RM
					  ,Items.HRC_From,Items.HRC_To
					  ,Lots_List.Forge_Batch_No AS Lots_List_Forge_Batch_No
					  ,ISNULL(TFCC.FinQuality,'') AS FinQuality,ISNULL(TFCC.SpecialInstructions,'') AS SpecialInstructions_FCC,
					  ISNULL(TFCC.StampInstructions,'') AS StampInstructions,ISNULL(TFCC.PackingInstructions,'') AS PackingInstructions,
					  TFCC.MDMA,TFCC.SFDA_Listing_No,TFCC.MD_Group
					  ,dbo.Items.ItemPic,TFOrderItems.FOI_Stamps,ISNULL(FCustomerOrders.Packaging,'') AS SpecialInstruction,
					  TFOrderItems.BatchNo,ISNULL(Makers.Maker_Second_Name,'') AS Maker_Second_Name

FROM         (SELECT     OrderNo, ItemCode, CompItemCode, Quality, SUM(Qty) AS Qty,DeliveryDTItem,FOI_Stamps,IW_BatchNo AS BatchNo
                       FROM          dbo.VrptOrders_ForProduction_Simple 
                       GROUP BY OrderNo, ItemCode, CompItemCode, Quality,DeliveryDTItem,FOI_Stamps,IW_BatchNo) AS TFOrderItems LEFT OUTER JOIN
                      dbo.VFOrderItemsWithShippedQtyItemCodeWise ON TFOrderItems.OrderNo = dbo.VFOrderItemsWithShippedQtyItemCodeWise.OrderNo AND 
                      TFOrderItems.CompItemCode = dbo.VFOrderItemsWithShippedQtyItemCodeWise.CompItemCode INNER JOIN
                      dbo.Items ON TFOrderItems.CompItemCode = dbo.Items.ItemID INNER JOIN
                      dbo.ItemProcesses ON dbo.Items.ItemID = dbo.ItemProcesses.ItemID INNER JOIN
                      dbo.FCustomerOrders ON TFOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo INNER JOIN
                      dbo.Processes ON dbo.ItemProcesses.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
                      dbo.ItemProcessGroups ON dbo.Items.ItemID = dbo.ItemProcessGroups.ItemID LEFT OUTER JOIN
                      dbo.ProcessGroups ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroups.EntryID LEFT OUTER JOIN
					  ProcessGroupsProcesses ON dbo.ProcessGroups.EntryID=ProcessGroupsProcesses.Group_RefID AND ItemProcesses.ProcessID=ProcessGroupsProcesses.Process_RefID
					  LEFT OUTER JOIN
                          (SELECT DISTINCT OrderNo, ItemCode, LotNo
                             FROM dbo.VendRcvdDetail WHERE LotNo=@LotNo) AS Tab2 ON TFOrderItems.OrderNo = Tab2.OrderNo AND TFOrderItems.CompItemCode = Tab2.ItemCode LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_2.ProcessID,VendRcvdDetail_2.LotNo,VendRcvdDetail_2.Rate,dbo.VendReceived.EmpID, 
                                                   dbo.VendReceived.TemperValue AS RcvTemperValue,VendRcvdDetail_2.RcvdQty,CASE WHEN VendRcvdDetail_2.ReqAuth = 1 THEN 0 ELSE VendRcvdDetail_2.RcvdQty END AS PassQty, 
                                                   dbo.VendReceived.VendID,dbo.VendReceived.DT AS RcvDT,VendRcvdDetail_2.Wastage,VendRcvdDetail_2.ReWorkQty, 
                                                   dbo.VendReceived.EntryID AS ReceivedEntryID, dbo.VendReceived.UserName, dbo.VendReceived.MachineName,VendRcvdDetail_2.EntryID AS VRD_EntryID,VendIssued.DT AS VI_DT,VendIssdDetail.Batch_No AS VID_Batch_No
                             FROM dbo.VendRcvdDetail AS VendRcvdDetail_2 
							 INNER JOIN dbo.VendReceived ON dbo.VendReceived.EntryID = VendRcvdDetail_2.RefID
							 LEFT JOIN VendIssdDetail ON VendRcvdDetail_2.Issue_RefID=VendIssdDetail.EntryID
							 LEFT JOIN VendIssued ON VendIssdDetail.RefID=VendIssued.EntryID
								WHERE VendRcvdDetail_2.LotNo=@LotNo) AS Tab1 ON Tab2.LotNo = Tab1.LotNo AND 
                      dbo.ItemProcesses.ProcessID = Tab1.ProcessID LEFT OUTER JOIN
                          (SELECT     dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID,
                                                   dbo.VendIssued.SpecialInstructions AS IssSpecialInstructions, MIN(dbo.VendIssued.DT) AS IssDT
                             FROM         dbo.VendIssued INNER JOIN
                                                   dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                                                   dbo.VendIssdDetail_MoreDetails ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_MoreDetails.VID_RefID
                             GROUP BY dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssued.SpecialInstructions) AS TabIss ON 
                      Tab2.LotNo = TabIss.LotNo AND dbo.ItemProcesses.ProcessID = TabIss.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_1.LotNo, MIN(VendReceived_1.ProcessID) AS MinProcessID
                             FROM         dbo.VendReceived AS VendReceived_1 INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON VendReceived_1.EntryID = VendRcvdDetail_1.RefID  WHERE VendRcvdDetail_1.LotNo=@LotNo
                             GROUP BY VendRcvdDetail_1.LotNo) AS TabMin ON Tab2.LotNo = TabMin.LotNo LEFT OUTER JOIN
                      dbo.Makers ON Tab1.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                      dbo.Employees ON TabIss.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                      dbo.Employees AS EmpRcv ON Tab1.EmpID = EmpRcv.empid LEFT OUTER JOIN
                          (SELECT     TNest1.LotNo, VendIssued_2.EntryID, VendIssued_2.MasterPONo, VendIssued_2.RecieptID
                             FROM         dbo.VendIssued AS VendIssued_2 INNER JOIN
                                                   dbo.VendIssdDetail AS VendIssdDetail_2 ON VendIssued_2.EntryID = VendIssdDetail_2.RefID INNER JOIN
                                                       (SELECT     LotNo, MIN(Issue_RefID) AS Issue_RefID
                                                          FROM         dbo.VendRcvdDetail AS VendRcvdDetail_7 WHERE LotNo=@LotNo
                                                          GROUP BY LotNo) AS TNest1 ON TNest1.Issue_RefID = VendIssdDetail_2.EntryID) AS TMasterPO ON 
                      Tab2.LotNo = TMasterPO.LotNo LEFT OUTER JOIN
                          (SELECT     dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS SteelBatchNo,MAX(VendRcvdDetailPO.RcvID) AS ForgeBatchNo
								,MAX(MaterialLocationwiseStatus.Mill_Certificate_No) AS Mill_Certificate_No_From_RM
                             FROM         dbo.RawMaterialIssuance INNER JOIN
                                                   dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                   dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
												   INNER JOIN RMID_MLS_Details ON RawMaterialIssuanceDetail.EntryID=RMID_MLS_Details.RMID_RefID
												   INNER JOIN MaterialLocationwiseStatus ON RMID_MLS_Details.MLS_RefID=MaterialLocationwiseStatus.EntryID
												   INNER JOIN VendRcvdDetailPO ON MaterialLocationwiseStatus.Rcvd_RefID=VendRcvdDetailPO.EntryID
                             WHERE     (dbo.RM.GroupID = 1)
                             GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TSteelBatch ON TMasterPO.EntryID = TSteelBatch.VI_RefID LEFT OUTER JOIN
                          /*(SELECT     RawMaterialIssuance_1.VI_RefID, MAX(RawMaterialIssuanceDetail_1.PORefNo) AS ForgeBatchNo
                             FROM         dbo.RawMaterialIssuance AS RawMaterialIssuance_1 INNER JOIN
                                                   dbo.RawMaterialIssuanceDetail AS RawMaterialIssuanceDetail_1 ON RawMaterialIssuance_1.IssNo = RawMaterialIssuanceDetail_1.IssNo INNER JOIN
                                                   dbo.RM AS RM_1 ON RawMaterialIssuanceDetail_1.RMID1 = RM_1.RMID1
                             WHERE     (RM_1.GroupID IN (25, 27, 28, 29, 30))
                             GROUP BY RawMaterialIssuance_1.VI_RefID) AS TForgeBatch ON TMasterPO.EntryID = TForgeBatch.VI_RefID LEFT OUTER JOIN*/
						
                          (SELECT     VendRcvdDetail_6.ProcessID, VendRcvdDetail_6.LotNo, '' AS SFRemarks
                             FROM         dbo.VendRcvdDetail AS VendRcvdDetail_6 INNER JOIN
                                                       (SELECT     VID_RefID
                                                          FROM         dbo.StockOrderOpening_Issuance
                                                          GROUP BY VID_RefID) AS TSOO_I ON TSOO_I.VID_RefID = VendRcvdDetail_6.Issue_RefID) AS TSFRemarks ON Tab2.LotNo = TSFRemarks.LotNo AND
                       Tab1.ProcessID = TSFRemarks.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_5.LotNo, VendRcvdDetail_5.ProcessID, dbo.LotTransferDetails.SplitQty, dbo.LotTransferDetails.Type, 
                                                   dbo.LotTransferDetails.ToOrderNo, VendRcvdDetail_1.LotNo AS ToLotNo, dbo.LotTransferDetails.FromItemCode, dbo.LotTransferDetails.ToItemCode, 
                                                   dbo.LotTransferDetails.LotTransferRemarks
                             FROM         dbo.LotTransferDetails INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_5 ON dbo.LotTransferDetails.VRD_From_RefID = VendRcvdDetail_5.EntryID LEFT OUTER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplit ON 
                      Tab2.LotNo = TSplit.LotNo AND Tab1.ProcessID = TSplit.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_4.LotNo AS FromLotNo, VendRcvdDetail_4.ProcessID, LotTransferDetails_1.SplitQty AS SplitQtyFrom, 
                                                   LotTransferDetails_1.Type AS SplitTypeFrom, LotTransferDetails_1.FromOrderNo, VendRcvdDetail_1.LotNo, 
                                                   LotTransferDetails_1.LotTransferRemarks
                             FROM         dbo.LotTransferDetails AS LotTransferDetails_1 INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_4 ON LotTransferDetails_1.VRD_From_RefID = VendRcvdDetail_4.EntryID INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON LotTransferDetails_1.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplitFrom ON 
                      Tab2.LotNo = TSplitFrom.LotNo AND Tab1.ProcessID = TSplitFrom.ProcessID LEFT OUTER JOIN
                          (SELECT     VendIssued_1.ProcessID, VendIssdDetail_1.LotNo, '' AS IssSFRemarks, VendIssdDetail_1.IssQty AS IssSFQty,TSOO_I_1.StoreName,TSOO_I_1.Location
                             FROM         dbo.VendIssdDetail AS VendIssdDetail_1 INNER JOIN
                                                       (SELECT     VID_RefID,StoreName,Location
                                                          FROM         dbo.StockOrderOpening_Issuance AS StockOrderOpening_Issuance_1
														  LEFT JOIN StockOrderOpening ON StockOrderOpening_Issuance_1.SOO_RefID=StockOrderOpening.EntryID
														  LEFT JOIN VStoreShelfs ON StockOrderOpening.Shelf_RefID=VStoreShelfs.EntryID
                                                          GROUP BY VID_RefID,StoreName,Location) AS TSOO_I_1 ON VendIssdDetail_1.EntryID = TSOO_I_1.VID_RefID INNER JOIN
                                                   dbo.VendIssued AS VendIssued_1 ON VendIssdDetail_1.RefID = VendIssued_1.EntryID) AS TIssFromSF ON Tab2.LotNo = TIssFromSF.LotNo AND 
                      Tab1.ProcessID = TIssFromSF.ProcessID LEFT OUTER JOIN
                          (SELECT     LotNo, MAX(EntryID) AS LotLastEntryID
                             FROM         dbo.VendRcvdDetail AS VendRcvdDetail_3 WHERE LotNo=@LotNo
                             GROUP BY LotNo) AS TLastRcv ON Tab2.LotNo = TLastRcv.LotNo LEFT OUTER JOIN
                      dbo.VLotWithPolishingMaker ON TSplitFrom.FromLotNo = dbo.VLotWithPolishingMaker.LotNo LEFT OUTER JOIN
                      dbo.VLotWithFirstProcessOfIssuance ON TSplitFrom.FromLotNo = dbo.VLotWithFirstProcessOfIssuance.LotNo
					  LEFT OUTER JOIN VLotsWithMasterPONo ON Tab2.LotNo=VLotsWithMasterPONo.LotNO
					  LEFT OUTER JOIN Lots_List ON Tab2.LotNo=Lots_List.LotNo
					  LEFT OUTER JOIN FCustomerCatalog TFCC ON FCustomerOrders.CustCode=TFCC.CustCode AND FCustomerOrders.Country=TFCC.Country AND TFOrderItems.CompItemCode=TFCC.CompItemID
	WHERE Tab2.LotNo=@LotNo
	
	END
/*ELSE
	BEGIN
	
	SET @RepairGeneratedFrom=dbo.RepairLot_OriginalLots_F(@LotNo)
	SELECT        TFOrderItems.OrderNo, TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.DT, 
                         dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.FCustomerOrders.Packaging, dbo.FCustomerOrders.DeliveryDT, 
                         dbo.RepairTypeProcesses.SeqNo AS SNO, dbo.RepairTypeProcesses.ProcessID, dbo.Processes.Description, Tab1.RcvdQty, Tab2.LotNo, Tab1.VendID, 
                         dbo.Makers.VenderName, Tab1.RcvDT, TabIss.IssDT, TabMin.MinProcessID, Tab1.Wastage, Tab1.PassQty, dbo.Employees.empid, dbo.Employees.name, 
                         Tab1.ReWorkQty, TFOrderItems.CompItemCode, dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Items.ItemNameUrdu, 
                         EmpRcv.name AS RcvEmpName, Tab1.Rate, TMasterPO.MasterPONo, TSteelBatch.SteelBatchNo, TForgeBatch.ForgeBatchNo, TSFRemarks.SFRemarks, 
                         TSplit.SplitQty, ISNULL(TSplit.Type, TSplitFrom.SplitTypeFrom) AS SplitType, TSplit.ToOrderNo, TSplit.ToLotNo, TSplitFrom.FromOrderNo, TSplitFrom.FromLotNo, 
                         TSplitFrom.SplitQtyFrom, @RepairGeneratedFrom AS RepairGeneratedFrom, dbo.RepairTypes.RepairType, TLastRcv.LotLastEntryID, 
                         Tab_TTRF.TTRFQty, Tab1.ReceivedEntryID, dbo.VendReceived_Employees_F(Tab1.ReceivedEntryID) AS Employees,'' AS IssEmpID,'' AS IssEmpName,dbo.GetMainLots_Repair_F(@LotNo) AS RepairLotsGenerated
FROM            (SELECT        OrderNo, ItemCode, CompItemCode, SUM(Qty) AS Qty
                           FROM            dbo.FOrderItems
                           GROUP BY OrderNo, ItemCode, CompItemCode) AS TFOrderItems INNER JOIN
                         dbo.Items ON TFOrderItems.CompItemCode = dbo.Items.ItemID INNER JOIN
                         dbo.FCustomerOrders ON TFOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                             (SELECT DISTINCT OrderNo, ItemCode, LotNo, Repair_RefID
                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo) AS Tab2 ON TFOrderItems.OrderNo = Tab2.OrderNo AND TFOrderItems.CompItemCode = Tab2.ItemCode INNER JOIN
                         dbo.RepairTypeProcesses ON dbo.RepairTypeProcesses.Repair_RefID = Tab2.Repair_RefID INNER JOIN
                         dbo.Processes ON dbo.RepairTypeProcesses.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         dbo.RepairTypes ON Tab2.Repair_RefID = dbo.RepairTypes.EntryID LEFT OUTER JOIN
                             (SELECT        VendRcvdDetail_2.ProcessID, VendRcvdDetail_2.LotNo, VendRcvdDetail_2.Rate, dbo.VendReceived.EmpID, VendRcvdDetail_2.RcvdQty, 
                                                         CASE WHEN ReqAuth = 1 THEN 0 ELSE RcvdQty END AS PassQty, dbo.VendReceived.VendID, dbo.VendReceived.DT AS RcvDT, 
                                                         VendRcvdDetail_2.Wastage, VendRcvdDetail_2.ReWorkQty, dbo.VendReceived.EntryID AS ReceivedEntryID
                                FROM            dbo.VendRcvdDetail AS VendRcvdDetail_2 INNER JOIN
                                                         dbo.VendReceived ON dbo.VendReceived.EntryID = VendRcvdDetail_2.RefID) AS Tab1 ON Tab2.LotNo = Tab1.LotNo AND 
                         dbo.RepairTypeProcesses.ProcessID = Tab1.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssdDetail.Repair_RefID, 
                                                         MIN(dbo.VendIssued.DT) AS IssDT
                                FROM            dbo.VendIssued INNER JOIN
                                                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                                                         dbo.VendIssdDetail_MoreDetails ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_MoreDetails.VID_RefID WHERE dbo.VendIssdDetail.LotNo=@LotNo
                                GROUP BY dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssdDetail.Repair_RefID) AS TabIss ON 
                         Tab2.LotNo = TabIss.LotNo AND dbo.RepairTypeProcesses.ProcessID = TabIss.ProcessID LEFT OUTER JOIN
                             (SELECT        VendRcvdDetail_1.LotNo, MIN(VendReceived_1.ProcessID) AS MinProcessID
                                FROM            dbo.VendReceived AS VendReceived_1 INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON VendReceived_1.EntryID = VendRcvdDetail_1.RefID WHERE VendRcvdDetail_1.LotNo=@LotNo
                                GROUP BY VendRcvdDetail_1.LotNo) AS TabMin ON Tab2.LotNo = TabMin.LotNo LEFT OUTER JOIN
                         dbo.Makers ON Tab1.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                         dbo.Employees ON TabIss.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                         dbo.Employees AS EmpRcv ON Tab1.EmpID = EmpRcv.empid LEFT OUTER JOIN
                             (SELECT        TNest1.LotNo, dbo.VendIssued.EntryID, dbo.VendIssued.MasterPONo
                                FROM            dbo.VendIssued INNER JOIN
                                                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
                                                             (SELECT        LotNo, MIN(Issue_RefID) AS Issue_RefID
                                                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo
                                                                GROUP BY LotNo) AS TNest1 ON TNest1.Issue_RefID = dbo.VendIssdDetail.EntryID) AS TMasterPO ON 
                         Tab1.LotNo = TMasterPO.LotNo LEFT OUTER JOIN
                             (SELECT        dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS SteelBatchNo
                                FROM            dbo.RawMaterialIssuance INNER JOIN
                                                         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                         dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
                                WHERE        (dbo.RM.GroupID = 20)
                                GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TSteelBatch ON TMasterPO.EntryID = TSteelBatch.VI_RefID LEFT OUTER JOIN
                             (SELECT        dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS ForgeBatchNo
                                FROM            dbo.RawMaterialIssuance INNER JOIN
                                                         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                         dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
                                WHERE        (dbo.RM.GroupID IN (25, 27, 28, 29, 30))
                                GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TForgeBatch ON TMasterPO.EntryID = TForgeBatch.VI_RefID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, dbo.StockOrderOpening.Remarks AS SFRemarks
                                FROM            dbo.StockOrderOpening INNER JOIN
                                                         dbo.StockOrderOpening_Issuance ON dbo.StockOrderOpening.EntryID = dbo.StockOrderOpening_Issuance.SOO_RefID INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.StockOrderOpening_Issuance.VID_RefID = dbo.VendRcvdDetail.Issue_RefID) AS TSFRemarks ON 
                         Tab2.LotNo = TSFRemarks.LotNo AND Tab1.ProcessID = TSFRemarks.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.LotNo, dbo.VendRcvdDetail.ProcessID, dbo.LotTransferDetails.SplitQty, dbo.LotTransferDetails.Type, 
                                                         dbo.LotTransferDetails.ToOrderNo, VendRcvdDetail_1.LotNo AS ToLotNo
                                FROM            dbo.LotTransferDetails INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.LotTransferDetails.VRD_From_RefID = dbo.VendRcvdDetail.EntryID INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplit ON 
                         Tab2.LotNo = TSplit.LotNo AND Tab1.ProcessID = TSplit.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.LotNo AS FromLotNo, dbo.VendRcvdDetail.ProcessID, dbo.LotTransferDetails.SplitQty AS SplitQtyFrom, 
                                                         dbo.LotTransferDetails.Type AS SplitTypeFrom, dbo.LotTransferDetails.FromOrderNo, VendRcvdDetail_1.LotNo
                                FROM            dbo.LotTransferDetails INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.LotTransferDetails.VRD_From_RefID = dbo.VendRcvdDetail.EntryID INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplitFrom ON 
                         Tab2.LotNo = TSplitFrom.LotNo AND Tab1.ProcessID = TSplitFrom.ProcessID LEFT OUTER JOIN
                             (SELECT        LotNo, MAX(EntryID) AS LotLastEntryID
                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo
                                GROUP BY LotNo) AS TLastRcv ON Tab2.LotNo = TLastRcv.LotNo LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, SUM(dbo.TransferredToReadyFinishLotsDetail.Qty) AS TTRFQty
                                FROM            dbo.TransferredToReadyFinishLotsDetail INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.VendRcvdDetail.EntryID
                                WHERE VendRcvdDetail.LotNo=@LotNo GROUP BY dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo ) AS Tab_TTRF ON Tab1.ProcessID = Tab_TTRF.ProcessID AND 
                         Tab2.LotNo = Tab_TTRF.LotNo
							WHERE Tab2.LotNo=@LotNo
		END	*/
SET ANSI_WARNINGS ON
END
GO

CREATE OR ALTER PROCEDURE [dbo].[PTC_SP_1] (@LotNo AS VARCHAR(50)) AS

BEGIN
SET ANSI_WARNINGS OFF

DECLARE @RepairGeneratedFrom AS VARCHAR(4000),@RepairType AS VARCHAR(255)


--IF @Repair=0
	BEGIN
	SET @RepairGeneratedFrom=''
	SET @RepairType=''
SELECT     TFOrderItems.OrderNo, TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.DT, 
                      dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.FCustomerOrders.Packaging
					  ,CASE WHEN DeliveryDTItem='1/1/1900' THEN dbo.FCustomerOrders.DeliveryDT ELSE DeliveryDTItem END AS DeliveryDT
                      ,dbo.ItemProcesses.SNO, dbo.ItemProcesses.ProcessID, dbo.Processes.Description, Tab1.RcvdQty, Tab2.LotNo, Tab1.VendID, dbo.Makers.VenderName, Tab1.RcvDT, 
                      TabIss.IssDT, TabMin.MinProcessID, Tab1.Wastage, Tab1.PassQty, dbo.Employees.empid, dbo.Employees.name, Tab1.ReWorkQty, TFOrderItems.CompItemCode, 
                      dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Items.ItemNameUrdu, EmpRcv.name AS RcvEmpName, Tab1.Rate, TMasterPO.MasterPONo
                      ,TSteelBatch.SteelBatchNo
					  --,TForgeBatch.ForgeBatchNo
					  ,TSteelBatch.ForgeBatchNo
					  , TSFRemarks.SFRemarks, TSplit.SplitQty, ISNULL(TSplit.Type, TSplitFrom.SplitTypeFrom) AS SplitType, 
                      TSplit.ToOrderNo, TSplit.ToLotNo, TSplitFrom.FromOrderNo, TSplitFrom.FromLotNo, TSplitFrom.SplitQtyFrom, TSplit.FromItemCode, TSplit.ToItemCode, 
                      TMasterPO.RecieptID, TIssFromSF.LotNo AS IssSFLotNo, TIssFromSF.IssSFRemarks, TIssFromSF.IssSFQty, TLastRcv.LotLastEntryID, 
                      dbo.VFOrderItemsWithShippedQtyItemCodeWise.ShippedQty, ISNULL(dbo.VLotWithPolishingMaker.VenderName, '') AS FromLotPolisher, 
                      ISNULL(dbo.VLotWithFirstProcessOfIssuance.VenderName, '') AS FromLotOriginator, Tab1.RcvTemperValue, TabIss.IssSpecialInstructions, 
                      dbo.FCustomerOrders.InternalRefNo, dbo.ProcessGroups.PGReference, Tab1.ReceivedEntryID, dbo.VendReceived_Employees_F(Tab1.ReceivedEntryID) 
                      AS Employees, TFOrderItems.Quality, dbo.GetAllRepairLots_F(Tab2.LotNo) AS RepairLots, TSplit.LotTransferRemarks, 
                      TSplitFrom.LotTransferRemarks AS LotTransferRemarksFrom, Tab1.UserName, Tab1.MachineName,ProcessGroupsProcesses.Hub_Name,VI_DT,VLotsWithMasterPONo.Batch_No AS VID_Batch_No,VLotsWithMasterPONo.MasterPODT
					  ,TIssFromSF.StoreName,TIssFromSF.Location
					  ,Lots_List.Batch_No AS Lots_List_Batch_No,Lots_List.Reference_LotNo,Lots_List.Mill_Certificate_No,Mill_Certificate_No_From_RM
					  ,Items.HRC_From,Items.HRC_To
					  ,Lots_List.Forge_Batch_No AS Lots_List_Forge_Batch_No
					  ,ISNULL(TFCC.FinQuality,'') AS FinQuality,ISNULL(TFCC.SpecialInstructions,'') AS SpecialInstructions_FCC,
					  ISNULL(TFCC.StampInstructions,'') AS StampInstructions,ISNULL(TFCC.PackingInstructions,'') AS PackingInstructions,
					  TFCC.MDMA,TFCC.SFDA_Listing_No,TFCC.MD_Group
					  ,dbo.Items.ItemPic,TFOrderItems.FOI_Stamps,ISNULL(FCustomerOrders.Packaging,'') AS SpecialInstruction,
					  TFOrderItems.BatchNo,ISNULL(Makers.Maker_Second_Name,'') AS Maker_Second_Name,
					  ISNULL(Finishing,'') AS Finishing,ISNULL(ItemOrderNo,'') AS ItemOrderNo,
					  DeliveryDate,ISNULL(ItemRemarks,'') AS ItemRemarks
					  ,TabIss.VI_UserName,TabIss.VI_MachineName
					  ,TabIss.IssEmpID,TabIss.Iss_Emp_Name,Items.Additional_Detail
FROM         (SELECT     OrderNo, ItemCode, CompItemCode, Quality, SUM(Qty) AS Qty,DeliveryDTItem,FOI_Stamps,IW_BatchNo AS BatchNo,
				Finishing AS Finishing,ItemOrderNo,DeliveryDate,ItemRemarks
                       FROM          dbo.VrptOrders_ForProduction_Simple 
                       GROUP BY OrderNo, ItemCode, CompItemCode, Quality,DeliveryDTItem,FOI_Stamps,IW_BatchNo,
					   Finishing,ItemOrderNo,DeliveryDate,ItemRemarks) AS TFOrderItems LEFT OUTER JOIN
                      dbo.VFOrderItemsWithShippedQtyItemCodeWise ON TFOrderItems.OrderNo = dbo.VFOrderItemsWithShippedQtyItemCodeWise.OrderNo AND 
                      TFOrderItems.CompItemCode = dbo.VFOrderItemsWithShippedQtyItemCodeWise.CompItemCode INNER JOIN
                      dbo.Items ON TFOrderItems.CompItemCode = dbo.Items.ItemID INNER JOIN
                      dbo.ItemProcesses ON dbo.Items.ItemID = dbo.ItemProcesses.ItemID INNER JOIN
                      dbo.FCustomerOrders ON TFOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo INNER JOIN
                      dbo.Processes ON dbo.ItemProcesses.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
                      dbo.ItemProcessGroups ON dbo.Items.ItemID = dbo.ItemProcessGroups.ItemID LEFT OUTER JOIN
                      dbo.ProcessGroups ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroups.EntryID LEFT OUTER JOIN
					  ProcessGroupsProcesses ON dbo.ProcessGroups.EntryID=ProcessGroupsProcesses.Group_RefID AND ItemProcesses.ProcessID=ProcessGroupsProcesses.Process_RefID
					  LEFT OUTER JOIN
                          (SELECT DISTINCT OrderNo, ItemCode, LotNo
                             FROM dbo.VendRcvdDetail WHERE LotNo=@LotNo) AS Tab2 ON TFOrderItems.OrderNo = Tab2.OrderNo AND TFOrderItems.CompItemCode = Tab2.ItemCode LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_2.ProcessID,VendRcvdDetail_2.LotNo,VendRcvdDetail_2.Rate,dbo.VendReceived.EmpID, 
                                                   dbo.VendReceived.TemperValue AS RcvTemperValue,VendRcvdDetail_2.RcvdQty,CASE WHEN VendRcvdDetail_2.ReqAuth = 1 THEN 0 ELSE VendRcvdDetail_2.RcvdQty END AS PassQty, 
                                                   dbo.VendReceived.VendID,dbo.VendReceived.DT AS RcvDT,VendRcvdDetail_2.Wastage,VendRcvdDetail_2.ReWorkQty, 
                                                   dbo.VendReceived.EntryID AS ReceivedEntryID, dbo.VendReceived.UserName, dbo.VendReceived.MachineName,VendRcvdDetail_2.EntryID AS VRD_EntryID,VendIssued.DT AS VI_DT
												   ,VendIssdDetail.Batch_No AS VID_Batch_No--,VendIssued.UserName AS VI_UserName,VendIssued.MachineName AS VI_MachineName
                             FROM dbo.VendRcvdDetail AS VendRcvdDetail_2 
							 INNER JOIN dbo.VendReceived ON dbo.VendReceived.EntryID = VendRcvdDetail_2.RefID
							 LEFT JOIN VendIssdDetail ON VendRcvdDetail_2.Issue_RefID=VendIssdDetail.EntryID
							 LEFT JOIN VendIssued ON VendIssdDetail.RefID=VendIssued.EntryID
								WHERE VendRcvdDetail_2.LotNo=@LotNo) AS Tab1 ON Tab2.LotNo = Tab1.LotNo AND 
                      dbo.ItemProcesses.ProcessID = Tab1.ProcessID LEFT OUTER JOIN
                          (SELECT     dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID,
                                                   dbo.VendIssued.SpecialInstructions AS IssSpecialInstructions, MIN(dbo.VendIssued.DT) AS IssDT
												   ,MIN(VendIssued.UserName) AS VI_UserName,MIN(VendIssued.MachineName) AS VI_MachineName
												   ,VendIssued.IssEmpID,VEmp.Name AS Iss_Emp_Name
                             FROM         dbo.VendIssued INNER JOIN
                                                   dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                                                   dbo.VendIssdDetail_MoreDetails ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_MoreDetails.VID_RefID
												   LEFT JOIN VEmp ON dbo.VendIssued.IssEmpID=VEmp.EmpID
                             GROUP BY dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssued.SpecialInstructions,VendIssued.IssEmpID,VEmp.Name) AS TabIss ON 
                      Tab2.LotNo = TabIss.LotNo AND dbo.ItemProcesses.ProcessID = TabIss.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_1.LotNo, MIN(VendReceived_1.ProcessID) AS MinProcessID
                             FROM         dbo.VendReceived AS VendReceived_1 INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON VendReceived_1.EntryID = VendRcvdDetail_1.RefID  WHERE VendRcvdDetail_1.LotNo=@LotNo
                             GROUP BY VendRcvdDetail_1.LotNo) AS TabMin ON Tab2.LotNo = TabMin.LotNo LEFT OUTER JOIN
                      dbo.Makers ON Tab1.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                      dbo.Employees ON TabIss.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                      dbo.Employees AS EmpRcv ON Tab1.EmpID = EmpRcv.empid LEFT OUTER JOIN
                          (SELECT     TNest1.LotNo, VendIssued_2.EntryID, VendIssued_2.MasterPONo, VendIssued_2.RecieptID
                             FROM         dbo.VendIssued AS VendIssued_2 INNER JOIN
                                                   dbo.VendIssdDetail AS VendIssdDetail_2 ON VendIssued_2.EntryID = VendIssdDetail_2.RefID INNER JOIN
                                                       (SELECT     LotNo, MIN(Issue_RefID) AS Issue_RefID
                                                          FROM         dbo.VendRcvdDetail AS VendRcvdDetail_7 WHERE LotNo=@LotNo
                                                          GROUP BY LotNo) AS TNest1 ON TNest1.Issue_RefID = VendIssdDetail_2.EntryID) AS TMasterPO ON 
                      Tab2.LotNo = TMasterPO.LotNo LEFT OUTER JOIN
                          (SELECT     dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS SteelBatchNo,MAX(VendRcvdDetailPO.RcvID) AS ForgeBatchNo
								,MAX(MaterialLocationwiseStatus.Mill_Certificate_No) AS Mill_Certificate_No_From_RM
                             FROM         dbo.RawMaterialIssuance INNER JOIN
                                                   dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                   dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
												   INNER JOIN RMID_MLS_Details ON RawMaterialIssuanceDetail.EntryID=RMID_MLS_Details.RMID_RefID
												   INNER JOIN MaterialLocationwiseStatus ON RMID_MLS_Details.MLS_RefID=MaterialLocationwiseStatus.EntryID
												   INNER JOIN VendRcvdDetailPO ON MaterialLocationwiseStatus.Rcvd_RefID=VendRcvdDetailPO.EntryID
                             WHERE     (dbo.RM.GroupID = 1)
                             GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TSteelBatch ON TMasterPO.EntryID = TSteelBatch.VI_RefID LEFT OUTER JOIN
                          /*(SELECT     RawMaterialIssuance_1.VI_RefID, MAX(RawMaterialIssuanceDetail_1.PORefNo) AS ForgeBatchNo
                             FROM         dbo.RawMaterialIssuance AS RawMaterialIssuance_1 INNER JOIN
                                                   dbo.RawMaterialIssuanceDetail AS RawMaterialIssuanceDetail_1 ON RawMaterialIssuance_1.IssNo = RawMaterialIssuanceDetail_1.IssNo INNER JOIN
                                                   dbo.RM AS RM_1 ON RawMaterialIssuanceDetail_1.RMID1 = RM_1.RMID1
                             WHERE     (RM_1.GroupID IN (25, 27, 28, 29, 30))
                             GROUP BY RawMaterialIssuance_1.VI_RefID) AS TForgeBatch ON TMasterPO.EntryID = TForgeBatch.VI_RefID LEFT OUTER JOIN*/
						
                          (SELECT     VendRcvdDetail_6.ProcessID, VendRcvdDetail_6.LotNo, '' AS SFRemarks
                             FROM         dbo.VendRcvdDetail AS VendRcvdDetail_6 INNER JOIN
                                                       (SELECT     VID_RefID
                                                          FROM         dbo.StockOrderOpening_Issuance
                                                          GROUP BY VID_RefID) AS TSOO_I ON TSOO_I.VID_RefID = VendRcvdDetail_6.Issue_RefID) AS TSFRemarks ON Tab2.LotNo = TSFRemarks.LotNo AND
                       Tab1.ProcessID = TSFRemarks.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_5.LotNo, VendRcvdDetail_5.ProcessID, dbo.LotTransferDetails.SplitQty, dbo.LotTransferDetails.Type, 
                                                   dbo.LotTransferDetails.ToOrderNo, VendRcvdDetail_1.LotNo AS ToLotNo, dbo.LotTransferDetails.FromItemCode, dbo.LotTransferDetails.ToItemCode, 
                                                   dbo.LotTransferDetails.LotTransferRemarks
                             FROM         dbo.LotTransferDetails INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_5 ON dbo.LotTransferDetails.VRD_From_RefID = VendRcvdDetail_5.EntryID LEFT OUTER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplit ON 
                      Tab2.LotNo = TSplit.LotNo AND Tab1.ProcessID = TSplit.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_4.LotNo AS FromLotNo, VendRcvdDetail_4.ProcessID, LotTransferDetails_1.SplitQty AS SplitQtyFrom, 
                                                   LotTransferDetails_1.Type AS SplitTypeFrom, LotTransferDetails_1.FromOrderNo, VendRcvdDetail_1.LotNo, 
                                                   LotTransferDetails_1.LotTransferRemarks
                             FROM         dbo.LotTransferDetails AS LotTransferDetails_1 INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_4 ON LotTransferDetails_1.VRD_From_RefID = VendRcvdDetail_4.EntryID INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON LotTransferDetails_1.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplitFrom ON 
                      Tab2.LotNo = TSplitFrom.LotNo AND Tab1.ProcessID = TSplitFrom.ProcessID LEFT OUTER JOIN
                          (SELECT     VendIssued_1.ProcessID, VendIssdDetail_1.LotNo, '' AS IssSFRemarks, VendIssdDetail_1.IssQty AS IssSFQty,TSOO_I_1.StoreName,TSOO_I_1.Location
                             FROM         dbo.VendIssdDetail AS VendIssdDetail_1 INNER JOIN
                                                       (SELECT     VID_RefID,StoreName,Location
                                                          FROM         dbo.StockOrderOpening_Issuance AS StockOrderOpening_Issuance_1
														  LEFT JOIN StockOrderOpening ON StockOrderOpening_Issuance_1.SOO_RefID=StockOrderOpening.EntryID
														  LEFT JOIN VStoreShelfs ON StockOrderOpening.Shelf_RefID=VStoreShelfs.EntryID
                                                          GROUP BY VID_RefID,StoreName,Location) AS TSOO_I_1 ON VendIssdDetail_1.EntryID = TSOO_I_1.VID_RefID INNER JOIN
                                                   dbo.VendIssued AS VendIssued_1 ON VendIssdDetail_1.RefID = VendIssued_1.EntryID) AS TIssFromSF ON Tab2.LotNo = TIssFromSF.LotNo AND 
                      Tab1.ProcessID = TIssFromSF.ProcessID LEFT OUTER JOIN
                          (SELECT     LotNo, MAX(EntryID) AS LotLastEntryID
                             FROM         dbo.VendRcvdDetail AS VendRcvdDetail_3 WHERE LotNo=@LotNo
                             GROUP BY LotNo) AS TLastRcv ON Tab2.LotNo = TLastRcv.LotNo LEFT OUTER JOIN
                      dbo.VLotWithPolishingMaker ON TSplitFrom.FromLotNo = dbo.VLotWithPolishingMaker.LotNo LEFT OUTER JOIN
                      dbo.VLotWithFirstProcessOfIssuance ON TSplitFrom.FromLotNo = dbo.VLotWithFirstProcessOfIssuance.LotNo
					  LEFT OUTER JOIN VLotsWithMasterPONo ON Tab2.LotNo=VLotsWithMasterPONo.LotNO
					  LEFT OUTER JOIN Lots_List ON Tab2.LotNo=Lots_List.LotNo
					  LEFT OUTER JOIN FCustomerCatalog TFCC ON FCustomerOrders.CustCode=TFCC.CustCode AND FCustomerOrders.Country=TFCC.Country AND TFOrderItems.CompItemCode=TFCC.CompItemID
	WHERE Tab2.LotNo=@LotNo
	
	END
/*ELSE
	BEGIN
	
	SET @RepairGeneratedFrom=dbo.RepairLot_OriginalLots_F(@LotNo)
	SELECT        TFOrderItems.OrderNo, TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.DT, 
                         dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.FCustomerOrders.Packaging, dbo.FCustomerOrders.DeliveryDT, 
                         dbo.RepairTypeProcesses.SeqNo AS SNO, dbo.RepairTypeProcesses.ProcessID, dbo.Processes.Description, Tab1.RcvdQty, Tab2.LotNo, Tab1.VendID, 
                         dbo.Makers.VenderName, Tab1.RcvDT, TabIss.IssDT, TabMin.MinProcessID, Tab1.Wastage, Tab1.PassQty, dbo.Employees.empid, dbo.Employees.name, 
                         Tab1.ReWorkQty, TFOrderItems.CompItemCode, dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Items.ItemNameUrdu, 
                         EmpRcv.name AS RcvEmpName, Tab1.Rate, TMasterPO.MasterPONo, TSteelBatch.SteelBatchNo, TForgeBatch.ForgeBatchNo, TSFRemarks.SFRemarks, 
                         TSplit.SplitQty, ISNULL(TSplit.Type, TSplitFrom.SplitTypeFrom) AS SplitType, TSplit.ToOrderNo, TSplit.ToLotNo, TSplitFrom.FromOrderNo, TSplitFrom.FromLotNo, 
                         TSplitFrom.SplitQtyFrom, @RepairGeneratedFrom AS RepairGeneratedFrom, dbo.RepairTypes.RepairType, TLastRcv.LotLastEntryID, 
                         Tab_TTRF.TTRFQty, Tab1.ReceivedEntryID, dbo.VendReceived_Employees_F(Tab1.ReceivedEntryID) AS Employees,'' AS IssEmpID,'' AS IssEmpName,dbo.GetMainLots_Repair_F(@LotNo) AS RepairLotsGenerated
FROM            (SELECT        OrderNo, ItemCode, CompItemCode, SUM(Qty) AS Qty
                           FROM            dbo.FOrderItems
                           GROUP BY OrderNo, ItemCode, CompItemCode) AS TFOrderItems INNER JOIN
                         dbo.Items ON TFOrderItems.CompItemCode = dbo.Items.ItemID INNER JOIN
                         dbo.FCustomerOrders ON TFOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                             (SELECT DISTINCT OrderNo, ItemCode, LotNo, Repair_RefID
                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo) AS Tab2 ON TFOrderItems.OrderNo = Tab2.OrderNo AND TFOrderItems.CompItemCode = Tab2.ItemCode INNER JOIN
                         dbo.RepairTypeProcesses ON dbo.RepairTypeProcesses.Repair_RefID = Tab2.Repair_RefID INNER JOIN
                         dbo.Processes ON dbo.RepairTypeProcesses.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         dbo.RepairTypes ON Tab2.Repair_RefID = dbo.RepairTypes.EntryID LEFT OUTER JOIN
                             (SELECT        VendRcvdDetail_2.ProcessID, VendRcvdDetail_2.LotNo, VendRcvdDetail_2.Rate, dbo.VendReceived.EmpID, VendRcvdDetail_2.RcvdQty, 
                                                         CASE WHEN ReqAuth = 1 THEN 0 ELSE RcvdQty END AS PassQty, dbo.VendReceived.VendID, dbo.VendReceived.DT AS RcvDT, 
                                                         VendRcvdDetail_2.Wastage, VendRcvdDetail_2.ReWorkQty, dbo.VendReceived.EntryID AS ReceivedEntryID
                                FROM            dbo.VendRcvdDetail AS VendRcvdDetail_2 INNER JOIN
                                                         dbo.VendReceived ON dbo.VendReceived.EntryID = VendRcvdDetail_2.RefID) AS Tab1 ON Tab2.LotNo = Tab1.LotNo AND 
                         dbo.RepairTypeProcesses.ProcessID = Tab1.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssdDetail.Repair_RefID, 
                                                         MIN(dbo.VendIssued.DT) AS IssDT
                                FROM            dbo.VendIssued INNER JOIN
                                                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                                                         dbo.VendIssdDetail_MoreDetails ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_MoreDetails.VID_RefID WHERE dbo.VendIssdDetail.LotNo=@LotNo
                                GROUP BY dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssdDetail.Repair_RefID) AS TabIss ON 
                         Tab2.LotNo = TabIss.LotNo AND dbo.RepairTypeProcesses.ProcessID = TabIss.ProcessID LEFT OUTER JOIN
                             (SELECT        VendRcvdDetail_1.LotNo, MIN(VendReceived_1.ProcessID) AS MinProcessID
                                FROM            dbo.VendReceived AS VendReceived_1 INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON VendReceived_1.EntryID = VendRcvdDetail_1.RefID WHERE VendRcvdDetail_1.LotNo=@LotNo
                                GROUP BY VendRcvdDetail_1.LotNo) AS TabMin ON Tab2.LotNo = TabMin.LotNo LEFT OUTER JOIN
                         dbo.Makers ON Tab1.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                         dbo.Employees ON TabIss.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                         dbo.Employees AS EmpRcv ON Tab1.EmpID = EmpRcv.empid LEFT OUTER JOIN
                             (SELECT        TNest1.LotNo, dbo.VendIssued.EntryID, dbo.VendIssued.MasterPONo
                                FROM            dbo.VendIssued INNER JOIN
                                                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
                                                             (SELECT        LotNo, MIN(Issue_RefID) AS Issue_RefID
                                                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo
                                                                GROUP BY LotNo) AS TNest1 ON TNest1.Issue_RefID = dbo.VendIssdDetail.EntryID) AS TMasterPO ON 
                         Tab1.LotNo = TMasterPO.LotNo LEFT OUTER JOIN
                             (SELECT        dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS SteelBatchNo
                                FROM            dbo.RawMaterialIssuance INNER JOIN
                                                         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                         dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
                                WHERE        (dbo.RM.GroupID = 20)
                                GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TSteelBatch ON TMasterPO.EntryID = TSteelBatch.VI_RefID LEFT OUTER JOIN
                             (SELECT        dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS ForgeBatchNo
                                FROM            dbo.RawMaterialIssuance INNER JOIN
                                                         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                         dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
                                WHERE        (dbo.RM.GroupID IN (25, 27, 28, 29, 30))
                                GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TForgeBatch ON TMasterPO.EntryID = TForgeBatch.VI_RefID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, dbo.StockOrderOpening.Remarks AS SFRemarks
                                FROM            dbo.StockOrderOpening INNER JOIN
                                                         dbo.StockOrderOpening_Issuance ON dbo.StockOrderOpening.EntryID = dbo.StockOrderOpening_Issuance.SOO_RefID INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.StockOrderOpening_Issuance.VID_RefID = dbo.VendRcvdDetail.Issue_RefID) AS TSFRemarks ON 
                         Tab2.LotNo = TSFRemarks.LotNo AND Tab1.ProcessID = TSFRemarks.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.LotNo, dbo.VendRcvdDetail.ProcessID, dbo.LotTransferDetails.SplitQty, dbo.LotTransferDetails.Type, 
                                                         dbo.LotTransferDetails.ToOrderNo, VendRcvdDetail_1.LotNo AS ToLotNo
                                FROM            dbo.LotTransferDetails INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.LotTransferDetails.VRD_From_RefID = dbo.VendRcvdDetail.EntryID INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplit ON 
                         Tab2.LotNo = TSplit.LotNo AND Tab1.ProcessID = TSplit.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.LotNo AS FromLotNo, dbo.VendRcvdDetail.ProcessID, dbo.LotTransferDetails.SplitQty AS SplitQtyFrom, 
                                                         dbo.LotTransferDetails.Type AS SplitTypeFrom, dbo.LotTransferDetails.FromOrderNo, VendRcvdDetail_1.LotNo
                                FROM            dbo.LotTransferDetails INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.LotTransferDetails.VRD_From_RefID = dbo.VendRcvdDetail.EntryID INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplitFrom ON 
                         Tab2.LotNo = TSplitFrom.LotNo AND Tab1.ProcessID = TSplitFrom.ProcessID LEFT OUTER JOIN
                             (SELECT        LotNo, MAX(EntryID) AS LotLastEntryID
                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo
                                GROUP BY LotNo) AS TLastRcv ON Tab2.LotNo = TLastRcv.LotNo LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, SUM(dbo.TransferredToReadyFinishLotsDetail.Qty) AS TTRFQty
                                FROM            dbo.TransferredToReadyFinishLotsDetail INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.VendRcvdDetail.EntryID
                                WHERE VendRcvdDetail.LotNo=@LotNo GROUP BY dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo ) AS Tab_TTRF ON Tab1.ProcessID = Tab_TTRF.ProcessID AND 
                         Tab2.LotNo = Tab_TTRF.LotNo
							WHERE Tab2.LotNo=@LotNo
		END	*/
SET ANSI_WARNINGS ON
END
GO

-- -------------------------------------------------------------
-- Ensure VMakerAssItems contains MakerDescription cleanly
-- -------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[VMakerAssItems]
AS
SELECT     dbo.ItemGroups.Description, dbo.Makers.VenderName, dbo.Makers.PhaseID, dbo.Makers.VendType, dbo.Makers.RepairDedRate, 
           dbo.VItems1.ItemName AS ItemName, dbo.VItems1.Unit, dbo.VItems1.Type, dbo.Makers.Active, dbo.Makers.VendID1, dbo.VendAssItems.EntryID, 
           dbo.VendAssItems.VendID, dbo.VendAssItems.ProcessID, dbo.VendAssItems.ItemID, dbo.VendAssItems.Rate, dbo.VendAssItems.PlantRate, 
           dbo.VendAssItems.StampRate, dbo.VendAssItems.SnaffRate, dbo.VendAssItems.Unit AS AssignedUnit, dbo.VendAssItems.Remarks,
           ISNULL(dbo.VItems1.MakerDescription, '') AS MakerDescription
FROM       dbo.VendAssItems 
INNER JOIN dbo.Makers ON dbo.VendAssItems.VendID = dbo.Makers.VendID 
INNER JOIN dbo.VItems1 ON dbo.VendAssItems.ItemID = dbo.VItems1.ItemID 
LEFT OUTER JOIN dbo.ItemGroups ON dbo.VItems1.GroupID = dbo.ItemGroups.ID
GO
-- Completed
END
GO



-- ====================================================================================================
-- SCRIPT: Users - Show_Customer_Order_No
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('Users') AND name = 'Show_Customer_Order_No')
BEGIN
    ALTER TABLE [dbo].[Users] ADD [Show_Customer_Order_No] BIT NOT NULL CONSTRAINT [DF_Users_Show_Customer_Order_No] DEFAULT (0);
    PRINT 'Added column Show_Customer_Order_No to Users';
END
GO

-- ====================================================================================================
-- SCRIPT: FOrderItems - Authorized, AuthorizedQty, AuthorizedBy, AuthorizedDT
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('FOrderItems') AND name = 'Authorized')
BEGIN
    ALTER TABLE [dbo].[FOrderItems] ADD [Authorized] BIT NOT NULL CONSTRAINT [DF_FOrderItems_Authorized] DEFAULT (0);
    PRINT 'Added column Authorized to FOrderItems';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('FOrderItems') AND name = 'AuthorizedQty')
BEGIN
    ALTER TABLE [dbo].[FOrderItems] ADD [AuthorizedQty] INT NOT NULL CONSTRAINT [DF_FOrderItems_AuthorizedQty] DEFAULT (0);
    PRINT 'Added column AuthorizedQty to FOrderItems';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('FOrderItems') AND name = 'AuthorizedBy')
BEGIN
    ALTER TABLE [dbo].[FOrderItems] ADD [AuthorizedBy] VARCHAR(50) NULL;
    PRINT 'Added column AuthorizedBy to FOrderItems';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('FOrderItems') AND name = 'AuthorizedDT')
BEGIN
    ALTER TABLE [dbo].[FOrderItems] ADD [AuthorizedDT] DATETIME NULL;
    PRINT 'Added column AuthorizedDT to FOrderItems';
END
GO

-- Backfill existing authorized orders so their items match current authorization
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('FOrderItems') AND name = 'Authorized')
BEGIN
    UPDATE oi
    SET oi.Authorized = 1,
        oi.AuthorizedQty = ISNULL(oi.Qty, 0),
        oi.AuthorizedBy = ISNULL(co.AuthorizedBy, 'System'),
        oi.AuthorizedDT = ISNULL(co.AuthorizedDT, co.DT)
    FROM [dbo].[FOrderItems] oi
    INNER JOIN [dbo].[FCustomerOrders] co ON oi.OrderNo = co.OrderNo
    WHERE ISNULL(co.Authorized, 0) = 1 AND ISNULL(oi.Authorized, 0) = 0 AND ISNULL(oi.AuthorizedQty, 0) = 0;
    PRINT 'Backfilled FOrderItems authorization for existing authorized orders';
END
GO

-- -------------------------------------------------------------
-- Update VFOrderList to include TotalAuthorizedArticles & TotalPendingArticles
-- -------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[VFOrderList]
AS
SELECT     dbo.FCustomerOrders.OrderNo, dbo.FCustomerOrders.DT, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.F_OrderAmt(dbo.FCustomerOrders.OrderNo, 0) AS OrderAmt, 
                      dbo.ForeignCustomers.Curr, dbo.VFOrderTotalQty.TotalInvQty, dbo.VFOrderTotalQty.TotalOrderQty, dbo.FCustomerOrders.DeliveryDT, dbo.FCustomerOrders.CompanyRefID, 
                      dbo.Companies.CompanyName, dbo.VUnshippedOrderList.OrderNo AS UnshippedOrderNo, TotalShipped.TotalShippedQty, dbo.VCurrencyExchangeRates.ExchRate, 
                      dbo.FCustomerOrders.InternalRefNo, ROUND(dbo.VFOrderTotalQty.TotalWeight, 2) AS TotalWeight, TotalShipped.TotalShippedAmt, ISNULL(dbo.FCustomerFinalOrders.Cancelled, 0) AS Cancelled, 
                      TotalQuantities.TotalArticles, dbo.FCustomerFinalOrders.Remarks, TotalShipped.ShippedItemCount, TotalShipped.ShippedItemQty, TotalShipped.PartiallyShippedItemCount, 
                      TotalShipped.PartiallyShippedItemQty, TotalShipped.TotalBalanceQty, dbo.FCustomerOrders.OrderType, T1.TotalPlannedQty, dbo.FCustomerOrders.OrderPlanApproved
                      ,dbo.ForeignCustomers.LateOrderAlerts
                      ,ISNULL(dbo.FCustomerOrders.Authorized, 0) AS Authorized
                      ,dbo.FCustomerOrders.AuthorizedBy
                      ,dbo.FCustomerOrders.AuthorizedDT
                      ,ISNULL(TotalQuantities.TotalAuthorizedArticles, 0) AS TotalAuthorizedArticles
                      ,ISNULL(TotalQuantities.TotalPendingArticles, 0) AS TotalPendingArticles
FROM         dbo.FCustomerOrders INNER JOIN
                      dbo.ForeignCustomers ON dbo.FCustomerOrders.CustCode = dbo.ForeignCustomers.CustCode AND dbo.FCustomerOrders.Country = dbo.ForeignCustomers.Country INNER JOIN
                      dbo.VFOrderTotalQty ON dbo.FCustomerOrders.OrderNo = dbo.VFOrderTotalQty.OrderNo INNER JOIN
                      dbo.Companies ON dbo.FCustomerOrders.CompanyRefID = dbo.Companies.EntryID LEFT OUTER JOIN
                      dbo.VUnshippedOrderList ON dbo.FCustomerOrders.OrderNo = dbo.VUnshippedOrderList.OrderNo INNER JOIN
                          (SELECT     OrderNo, 
                                      SUM(Qty) AS TotalOrderQty, 
                                      COUNT(*) AS TotalArticles,
                                      SUM(CASE WHEN ISNULL(Authorized, 0) = 1 AND ISNULL(AuthorizedQty, 0) >= ISNULL(Qty, 0) THEN 1 ELSE 0 END) AS TotalAuthorizedArticles,
                                      SUM(CASE WHEN ISNULL(Authorized, 0) = 0 OR ISNULL(AuthorizedQty, 0) < ISNULL(Qty, 0) THEN 1 ELSE 0 END) AS TotalPendingArticles
                            FROM          dbo.FOrderItems
                            GROUP BY OrderNo) AS TotalQuantities ON dbo.FCustomerOrders.OrderNo = TotalQuantities.OrderNo LEFT OUTER JOIN
                      dbo.FCustomerFinalOrders ON dbo.FCustomerOrders.OrderNo = dbo.FCustomerFinalOrders.OrderNo LEFT OUTER JOIN
                          (SELECT     OrderNo, SUM(ShippedQty) AS TotalShippedQty, SUM(ShippedQty * Price) AS TotalShippedAmt, SUM(CASE WHEN ShippedQty >= Qty THEN 1 ELSE 0 END) AS ShippedItemCount, 
                                                   SUM(CASE WHEN ShippedQty >= Qty THEN ShippedQty ELSE 0 END) AS ShippedItemQty, SUM(CASE WHEN ShippedQty > 0 AND ShippedQty < Qty THEN 1 ELSE 0 END) 
                                                   AS PartiallyShippedItemCount, SUM(CASE WHEN ShippedQty > 0 AND ShippedQty < Qty THEN ShippedQty ELSE 0 END) AS PartiallyShippedItemQty, 
                                                   SUM(CASE WHEN ShippedQty >= Qty THEN 0 ELSE Qty - ShippedQty END) AS TotalBalanceQty
                            FROM          dbo.VFOrderItemswithShippedQty
                            WHERE      (CompItemCode IN
                                                       (SELECT     ItemID
                                                         FROM          dbo.Items))
                            GROUP BY OrderNo) AS TotalShipped ON dbo.FCustomerOrders.OrderNo = TotalShipped.OrderNo LEFT OUTER JOIN
                      dbo.VCurrencyExchangeRates ON dbo.ForeignCustomers.Curr = dbo.VCurrencyExchangeRates.Currency LEFT OUTER JOIN
                          (SELECT     OrderNo, SUM(Qty) AS TotalPlannedQty
                            FROM          dbo.OrderPlanningDetails
                            GROUP BY OrderNo) AS T1 ON dbo.FCustomerOrders.OrderNo = T1.OrderNo
GO

-- ============================================================================
-- Maker Purchase Orders: Attach Master PO Maker Signed Scanned Copy
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('VendIssued') AND name = 'MakerSignedCopyPath')
BEGIN
    ALTER TABLE VendIssued ADD MakerSignedCopyPath NVARCHAR(500) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('VendIssued') AND name = 'MakerSignedCopyFileName')
BEGIN
    ALTER TABLE VendIssued ADD MakerSignedCopyFileName NVARCHAR(255) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('VendIssued') AND name = 'MakerSignedCopyUploadedAt')
BEGIN
    ALTER TABLE VendIssued ADD MakerSignedCopyUploadedAt DATETIME NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('VendIssued') AND name = 'MakerSignedCopyUploadedBy')
BEGIN
    ALTER TABLE VendIssued ADD MakerSignedCopyUploadedBy NVARCHAR(100) NULL;
END
GO

-- ============================================================================
-- Setup Module Security & Screen Rights: SetupMainLink and Setup MenuOptions
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='Users' AND COLUMN_NAME='SetupMainLink')
BEGIN
    ALTER TABLE dbo.Users ADD SetupMainLink BIT NOT NULL CONSTRAINT DF_Users_SetupMainLink DEFAULT (0);
    PRINT 'Added SetupMainLink to Users table';
END
GO

IF EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='Users' AND COLUMN_NAME='SetupMainLink')
BEGIN
    EXEC sp_executesql N'UPDATE dbo.Users SET SetupMainLink = 1 WHERE UserManagement = 1;';
    PRINT 'Updated SetupMainLink = 1 for users with UserManagement = 1';
END
GO

-- Ensure Setup Menu Options exist in MenuOptions table
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'SetupHub')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('SetupHub', 'Setups Hub', 'Setup', 'SetupDashboard');
END
ELSE
BEGIN
    UPDATE MenuOptions SET ModuleName = 'Setup', OptionName = 'Setups Hub', FormName = 'SetupDashboard' WHERE OptionID = 'SetupHub';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'SetupUsers')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('SetupUsers', 'User Management', 'Setup', 'UsersList');
END
ELSE
BEGIN
    UPDATE MenuOptions SET ModuleName = 'Setup', OptionName = 'User Management', FormName = 'UsersList' WHERE OptionID = 'SetupUsers';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'OfficeMinuteTypes')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('OfficeMinuteTypes', 'Minute Types', 'Setup', 'MinuteTypesAdmin');
END
ELSE
BEGIN
    UPDATE MenuOptions SET ModuleName = 'Setup', OptionName = 'Minute Types', FormName = 'MinuteTypesAdmin' WHERE OptionID = 'OfficeMinuteTypes';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'OfficeEmailSettings')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('OfficeEmailSettings', 'Email & SMTP Settings', 'Setup', 'EmailSettingsAdmin');
END
ELSE
BEGIN
    UPDATE MenuOptions SET ModuleName = 'Setup', OptionName = 'Email & SMTP Settings', FormName = 'EmailSettingsAdmin' WHERE OptionID = 'OfficeEmailSettings';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'IntraOfficeHealth')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('IntraOfficeHealth', 'System Diagnostics', 'Setup', 'SystemHealth');
END
ELSE
BEGIN
    UPDATE MenuOptions SET ModuleName = 'Setup', OptionName = 'System Diagnostics', FormName = 'SystemHealth' WHERE OptionID = 'IntraOfficeHealth';
END
GO

-- Backfill UserMenuOptions for users who already have legacy 'UserManagement' right
IF EXISTS (SELECT 1 FROM UserMenuOptions WHERE OptionID = 'UserManagement')
BEGIN
    INSERT INTO UserMenuOptions (UserID, OptionID)
    SELECT DISTINCT umo.UserID, 'SetupUsers'
    FROM UserMenuOptions umo
    WHERE umo.OptionID = 'UserManagement'
      AND NOT EXISTS (SELECT 1 FROM UserMenuOptions existing WHERE existing.UserID = umo.UserID AND existing.OptionID = 'SetupUsers');
    PRINT 'Backfilled SetupUsers permission for users having legacy UserManagement';
END
GO

-- ==============================================================================
-- Deduplicate and Harmonize MenuOptions with UserMenuOptions
-- Realigns Blazor OptionIDs with canonical legacy OptionIDs where user rights reside
-- ==============================================================================

-- 1. Ensure any permissions granted under duplicate OptionIDs are preserved in canonical OptionIDs
INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'CompanyCatalog'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'CmpCompanyCatalog'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'CompanyCatalog');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'CustomerCatalog'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'CmpCustomerCatalog'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'CustomerCatalog');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'OrderItemList'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'ExpOrderItemList'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'OrderItemList');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'CustomInvoice'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'ExpCustomInvoice'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'CustomInvoice');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'NewCustomInvoice'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'ExpNewCustomInvoice'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'NewCustomInvoice');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrintValuationForm'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'ExpValuationForm'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrintValuationForm');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'StkMaterialGroup'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'StkRMGroups'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'StkMaterialGroup');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'StkVenderBilling'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'StkVendorBilling'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'StkVenderBilling');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'StkVenderBillingList'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'StkVendorBillingList'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'StkVenderBillingList');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrlTakeAttendanceEx'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PayAttendanceManual'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrlTakeAttendanceEx');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrlAbsentSheet'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PayAbsentSheet'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrlAbsentSheet');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrlSocialSecurity'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PaySocialSecurity'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrlSocialSecurity');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrlEOBI'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PayEOBI'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrlEOBI');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrlPayrollPolicies'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PayPolicies'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrlPayrollPolicies');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrdReceivingAgainstPO'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PrdReceivePO'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrdReceivingAgainstPO');

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'AccMakerList'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PrdMakerList'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'AccMakerList');
GO

-- 2. Remove orphaned duplicate assignments from UserMenuOptions
DELETE FROM UserMenuOptions 
WHERE OptionID IN (
    'CmpCompanyCatalog', 'CmpCustomerCatalog', 'ExpOrderItemList', 'ExpCustomInvoice',
    'ExpNewCustomInvoice', 'ExpValuationForm', 'StkRMGroups', 'StkVendorBilling',
    'StkVendorBillingList', 'PayAttendanceManual', 'PayAbsentSheet', 'PaySocialSecurity',
    'PayEOBI', 'PayPolicies', 'PrdReceivePO', 'PrdMakerList'
);
GO

-- 3. Remove orphaned duplicate rows from MenuOptions
DELETE FROM MenuOptions 
WHERE OptionID IN (
    'CmpCompanyCatalog', 'CmpCustomerCatalog', 'ExpOrderItemList', 'ExpCustomInvoice',
    'ExpNewCustomInvoice', 'ExpValuationForm', 'StkRMGroups', 'StkVendorBilling',
    'StkVendorBillingList', 'PayAttendanceManual', 'PayAbsentSheet', 'PaySocialSecurity',
    'PayEOBI', 'PayPolicies', 'PrdReceivePO', 'PrdMakerList'
);
GO

-- 4. Disambiguate identical display names that represent different screens
UPDATE MenuOptions SET OptionName = 'Commercial Packing List' WHERE OptionID = 'ComPackingList' AND OptionName = 'Packing List';
UPDATE MenuOptions SET OptionName = 'Custom Packing List' WHERE OptionID = 'CustomPackingList' AND OptionName = 'Packing List';
UPDATE MenuOptions SET OptionName = 'Change Locations (Raw Material)' WHERE OptionID = 'StkChangeLocations' AND OptionName = 'Change Locations';
UPDATE MenuOptions SET OptionName = 'Change Locations (Semi-Finished)' WHERE OptionID = 'StkChangeLocationsSF' AND OptionName = 'Change Locations';
GO

-- 5. Add Employees_Prefix to Company table if not exists
IF NOT EXISTS (
    SELECT 1 FROM sys.columns 
    WHERE object_id = OBJECT_ID('dbo.Company') 
      AND name = 'Employees_Prefix'
)
BEGIN
    ALTER TABLE [dbo].[Company] ADD [Employees_Prefix] VARCHAR(10) NULL;
    PRINT 'Added Employees_Prefix column to Company table.';
END
GO

-- 6. Clean up invalid/empty department records
DELETE FROM Departments WHERE LTRIM(RTRIM(ISNULL(deptid, ''))) = '';
GO

-- 7. Ensure GetNextAccno function handles alphabetical and numeric account prefixes safely
CREATE OR ALTER FUNCTION [dbo].[GetNextAccno](@AccountName AS VARCHAR(255),@AccType AS VARCHAR(50),@ParentAccount As Varchar(255)=NULL,@IsParent As BIT=0)
RETURNS VARCHAR(255) AS  
BEGIN
DECLARE @AccNo AS VARCHAR(255)
DECLARE @NewVal AS VARCHAR(255), @Prefix As VARCHAR(50)

IF @IsParent=1
	BEGIN
		SET @NewVal=(SELECT MAX(CAST(RIGHT(AccNo,3) AS INT)) from Accounts WHERE SubAccOf=@ParentAccount)
		SET @NewVal=CAST(ISNULL(@NewVal,'') AS INT)+1
		SET @AccNo=@ParentAccount + '-' + REPLICATE('0',3-LEN(@NewVal)) + @NewVal
	END
ELSE
	BEGIN
		SET @Prefix=ASCII(UPPER(LEFT(LTRIM(RTRIM(ISNULL(@AccountName,''))),1)))
		IF @Prefix>=65 AND @Prefix<=90
			SET @Prefix=REPLICATE('0',2-LEN(@Prefix-64)) + CAST(@Prefix-64 AS VARCHAR)
		ELSE 
			SET @Prefix='00'
		
		SET @NewVal=(SELECT MAX(CAST(RIGHT(AccNo,3) AS INT)) FROM Accounts WHERE SubAccOf=@ParentAccount AND SUBSTRING(AccNo,LEN(Accno)-4,2)=@Prefix)
		SET @NewVal=CAST(ISNULL(@NewVal,'') AS INT)+1
		SET @AccNo=@ParentAccount + '-' + @Prefix + REPLICATE('0',3-LEN(@NewVal)) + @NewVal
	END
RETURN @AccNo
END
GO

-- ============================================================================
-- Maker Receiving List: VRD_Mark_Move_To_Store Table
-- Tracks receiving records marked for transfer / move to store
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VRD_Mark_Move_To_Store')
BEGIN
    CREATE TABLE dbo.VRD_Mark_Move_To_Store (
        VRD_EntryID INT NOT NULL PRIMARY KEY,
        UserName VARCHAR(50) NULL,
        MachineName VARCHAR(50) NULL,
        DTEntry DATETIME NULL DEFAULT (GETDATE())
    );
END
GO

-- ============================================================================
-- Web Push Notifications: UserPushSubscriptions Table
-- Stores browser and mobile push notification device subscriptions
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'UserPushSubscriptions')
BEGIN
    CREATE TABLE dbo.UserPushSubscriptions (
        Id INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        UserID INT NULL,
        UserName VARCHAR(50) NOT NULL,
        Endpoint VARCHAR(MAX) NOT NULL,
        P256dh VARCHAR(255) NOT NULL,
        Auth VARCHAR(255) NOT NULL,
        DeviceName VARCHAR(500) NULL,
        CreatedAt DATETIME NOT NULL DEFAULT (GETDATE()),
        LastUsedAt DATETIME NULL
    );
    CREATE NONCLUSTERED INDEX IX_UserPushSubscriptions_UserName ON dbo.UserPushSubscriptions (UserName);
END
ELSE
BEGIN
    IF EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'UserPushSubscriptions' AND COLUMN_NAME = 'DeviceName' AND (CHARACTER_MAXIMUM_LENGTH < 500 OR CHARACTER_MAXIMUM_LENGTH IS NULL))
    BEGIN
        ALTER TABLE dbo.UserPushSubscriptions ALTER COLUMN DeviceName VARCHAR(500) NULL;
    END
END
GO

-- ============================================================================
-- Workflow Tasks & Governance Engine Tables
-- Used by: Voucher Deletion, Attendance Modifications/Approvals, Order Authorizations
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'TaskItems')
BEGIN
    CREATE TABLE dbo.TaskItems (
        Id INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        Title NVARCHAR(400) NOT NULL,
        Description NVARCHAR(MAX) NULL,
        AssignedTo NVARCHAR(100) NULL,
        AssignedBy NVARCHAR(100) NOT NULL,
        DepartmentId VARCHAR(50) NULL,
        Priority INT NOT NULL DEFAULT (1),
        Status INT NOT NULL DEFAULT (0),
        DueDate DATETIME2(7) NULL,
        WhatsAppMessageSent BIT NOT NULL DEFAULT (0),
        CreatedAt DATETIME2(7) NOT NULL DEFAULT (GETUTCDATE()),
        UpdatedAt DATETIME2(7) NULL,
        CompletedAt DATETIME2(7) NULL,
        AdditionalAssigneeIds NVARCHAR(MAX) NULL,
        AssignedToNames NVARCHAR(MAX) NULL,
        EmailMessageSent BIT NOT NULL DEFAULT (0),
        IsRead BIT NOT NULL DEFAULT (0),
        StartedAt DATETIME2(7) NULL,
        SourceEntityType NVARCHAR(50) NULL,
        SourceEntityRefId NVARCHAR(100) NULL,
        TargetRole NVARCHAR(50) NULL,
        CompletedBy NVARCHAR(100) NULL,
        ActionUrl NVARCHAR(300) NULL,
        DueWarningSent BIT NOT NULL DEFAULT (0),
        OverdueWarningSent BIT NOT NULL DEFAULT (0)
    );
    CREATE NONCLUSTERED INDEX IX_TaskItems_AssignedTo ON dbo.TaskItems (AssignedTo ASC);
    CREATE NONCLUSTERED INDEX IX_TaskItems_AssignedBy ON dbo.TaskItems (AssignedBy ASC);
    CREATE NONCLUSTERED INDEX IX_TaskItems_Status ON dbo.TaskItems (Status ASC);
    CREATE NONCLUSTERED INDEX IX_TaskItems_DepartmentId ON dbo.TaskItems (DepartmentId ASC);
    CREATE NONCLUSTERED INDEX IX_TaskItems_SourceEntity ON dbo.TaskItems (SourceEntityType ASC, SourceEntityRefId ASC);
    CREATE NONCLUSTERED INDEX IX_TaskItems_TargetRole_Status ON dbo.TaskItems (TargetRole ASC, Status ASC);
END
GO

-- Ensure workflow governance columns exist if TaskItems was created earlier
IF EXISTS (SELECT 1 FROM sys.tables WHERE name = 'TaskItems')
BEGIN
    IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'SourceEntityType')
        ALTER TABLE dbo.TaskItems ADD SourceEntityType NVARCHAR(50) NULL;

    IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'SourceEntityRefId')
        ALTER TABLE dbo.TaskItems ADD SourceEntityRefId NVARCHAR(100) NULL;

    IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'TargetRole')
        ALTER TABLE dbo.TaskItems ADD TargetRole NVARCHAR(50) NULL;

    IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'ActionUrl')
        ALTER TABLE dbo.TaskItems ADD ActionUrl NVARCHAR(300) NULL;

    IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TaskItems') AND name = 'CompletedBy')
        ALTER TABLE dbo.TaskItems ADD CompletedBy NVARCHAR(100) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Task_Assignees')
BEGIN
    CREATE TABLE dbo.Task_Assignees (
        TaskID INT NOT NULL,
        UserID INT NOT NULL,
        UserName NVARCHAR(100) NOT NULL,
        AssignedAt DATETIME2(7) NOT NULL DEFAULT (GETDATE()),
        CONSTRAINT PK_Task_Assignees PRIMARY KEY (TaskID ASC, UserID ASC),
        CONSTRAINT FK_Task_Assignees_TaskItems FOREIGN KEY (TaskID) REFERENCES dbo.TaskItems (Id) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX IX_Task_Assignees_User ON dbo.Task_Assignees (UserID ASC, UserName ASC);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Task_Roles')
BEGIN
    CREATE TABLE dbo.Task_Roles (
        TaskID INT NOT NULL,
        RoleName NVARCHAR(50) NOT NULL,
        AssignedAt DATETIME2(7) NOT NULL DEFAULT (GETDATE()),
        CONSTRAINT PK_Task_Roles PRIMARY KEY (TaskID ASC, RoleName ASC),
        CONSTRAINT FK_Task_Roles_TaskItems FOREIGN KEY (TaskID) REFERENCES dbo.TaskItems (Id) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX IX_Task_Roles_Role ON dbo.Task_Roles (RoleName ASC);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'TaskComments')
BEGIN
    CREATE TABLE dbo.TaskComments (
        Id INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        TaskId INT NOT NULL,
        UserId NVARCHAR(100) NOT NULL,
        Content NVARCHAR(MAX) NOT NULL,
        CreatedAt DATETIME2(7) NOT NULL DEFAULT (GETUTCDATE()),
        CONSTRAINT FK_TaskComments_TaskItems FOREIGN KEY (TaskId) REFERENCES dbo.TaskItems (Id) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX IX_TaskComments_TaskId ON dbo.TaskComments (TaskId ASC);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'TaskAttachments')
BEGIN
    CREATE TABLE dbo.TaskAttachments (
        Id INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        TaskId INT NOT NULL,
        FileName NVARCHAR(510) NOT NULL,
        FilePath NVARCHAR(1000) NOT NULL,
        FileSize BIGINT NOT NULL DEFAULT (0),
        ContentType NVARCHAR(200) NULL,
        UploadedAt DATETIME2(7) NOT NULL DEFAULT (GETUTCDATE()),
        CONSTRAINT FK_TaskAttachments_TaskItems FOREIGN KEY (TaskId) REFERENCES dbo.TaskItems (Id) ON DELETE CASCADE
    );
    CREATE NONCLUSTERED INDEX IX_TaskAttachments_TaskId ON dbo.TaskAttachments (TaskId ASC);
END
GO

-- ============================================================================
-- MonthlySalaries: Index for ultra-fast finalized salary month-locking checks
-- ============================================================================
IF EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MonthlySalaries')
BEGIN
    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_MonthlySalaries_DT' AND object_id = OBJECT_ID('dbo.MonthlySalaries'))
    BEGIN
        CREATE NONCLUSTERED INDEX IX_MonthlySalaries_DT ON dbo.MonthlySalaries (DT);
    END
END
GO

-- ============================================================================
-- Workflow Configurations & Governance Framework
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'WorkflowConfigurations')
BEGIN
    CREATE TABLE [dbo].[WorkflowConfigurations] (
        [WorkflowCode]   VARCHAR(50)   NOT NULL,
        [WorkflowName]   VARCHAR(100)  NOT NULL,
        [Module]         VARCHAR(50)   NOT NULL,
        [Description]    VARCHAR(255)  NULL,
        [IsEnabled]      BIT           NOT NULL CONSTRAINT [DF_WFConfig_IsEnabled] DEFAULT (1),
        [ApproverRole]   VARCHAR(50)   NOT NULL CONSTRAINT [DF_WFConfig_ApproverRole] DEFAULT ('Director'),
        [UpdatedDate]    DATETIME      NOT NULL CONSTRAINT [DF_WFConfig_UpdatedDate] DEFAULT (GETDATE()),
        [UpdatedBy]      VARCHAR(50)   NULL,

        CONSTRAINT [PK_WorkflowConfigurations] PRIMARY KEY CLUSTERED ([WorkflowCode] ASC)
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'WorkflowExemptRoles')
BEGIN
    CREATE TABLE [dbo].[WorkflowExemptRoles] (
        [ID]           INT          IDENTITY(1,1) NOT NULL,
        [WorkflowCode] VARCHAR(50)  NOT NULL,
        [RoleName]     VARCHAR(50)  NOT NULL,

        CONSTRAINT [PK_WorkflowExemptRoles] PRIMARY KEY CLUSTERED ([ID] ASC),
        CONSTRAINT [FK_WorkflowExemptRoles_Config] FOREIGN KEY ([WorkflowCode]) 
            REFERENCES [dbo].[WorkflowConfigurations] ([WorkflowCode]) ON DELETE CASCADE,
        CONSTRAINT [UQ_WorkflowExemptRoles_Code_Role] UNIQUE ([WorkflowCode], [RoleName])
    );
END
GO

-- Seed Master Workflow Configurations
IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = 'AttendanceApproval')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole])
    VALUES ('AttendanceApproval', 'Attendance Edit / Delete Approval', 'Payroll', 'Requires Director approval when non-exempt users modify or delete attendance records.', 1, 'Director');

IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = 'MakerRateChange')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole])
    VALUES ('MakerRateChange', 'Maker Item Rate Change Approval', 'Production', 'Requires Director approval when non-exempt users edit maker assignment rates.', 1, 'Director');

IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = 'DeleteLotAuthorization')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole])
    VALUES ('DeleteLotAuthorization', 'Delete Lot Authorization Approval', 'Production', 'Requires Director approval when non-exempt users request to un-authorize or delete a lot authorization.', 1, 'Director');

IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = 'DeleteProductionIssuance')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole])
    VALUES ('DeleteProductionIssuance', 'Delete Production Issuance Approval', 'Production', 'Requires Director approval when non-exempt users request deletion of an issued Lot or Master PO.', 1, 'Director');

IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = 'SkipProcess')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole])
    VALUES ('SkipProcess', 'Skip Production Process Approval', 'Production', 'Requires Director approval when non-exempt users request to skip a sequential production process on a lot item.', 1, 'Director');

IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = 'VoucherDeletion')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole])
    VALUES ('VoucherDeletion', 'Voucher Deletion Approval', 'Accounts', 'Requires approval when non-exempt users request deletion of an accounting voucher.', 1, 'Director');
GO

-- Seed Default Exempt Roles (Direct-Save without approval)
DECLARE @ExemptList TABLE (Code VARCHAR(50), RoleName VARCHAR(50));
INSERT INTO @ExemptList (Code, RoleName) VALUES
    ('AttendanceApproval', 'Director'),
    ('AttendanceApproval', 'Admin'),
    ('AttendanceApproval', 'Administrator'),

    ('MakerRateChange', 'Director'),
    ('MakerRateChange', 'Admin'),
    ('MakerRateChange', 'Administrator'),

    ('DeleteLotAuthorization', 'Director'),
    ('DeleteLotAuthorization', 'Admin'),
    ('DeleteLotAuthorization', 'Administrator'),

    ('DeleteProductionIssuance', 'Director'),
    ('DeleteProductionIssuance', 'Admin'),
    ('DeleteProductionIssuance', 'Administrator'),

    ('SkipProcess', 'Director'),
    ('SkipProcess', 'Admin'),
    ('SkipProcess', 'Administrator'),

    ('VoucherDeletion', 'Director'),
    ('VoucherDeletion', 'Admin'),
    ('VoucherDeletion', 'Administrator');

INSERT INTO [dbo].[WorkflowExemptRoles] ([WorkflowCode], [RoleName])
SELECT e.Code, e.RoleName
FROM @ExemptList e
WHERE NOT EXISTS (
    SELECT 1 FROM [dbo].[WorkflowExemptRoles] r 
    WHERE r.WorkflowCode = e.Code AND r.RoleName = e.RoleName
);
GO

-- ====================================================================================================
-- SCRIPT: Production Deletion Requests Table & Lock Check Function
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'ProductionDeletionRequests')
BEGIN
    CREATE TABLE [dbo].[ProductionDeletionRequests] (
        [Id] INT IDENTITY(1,1) PRIMARY KEY,
        [RequestType] VARCHAR(50) NOT NULL, -- 'LotReceiving', 'LotIssuance', 'MasterPOIssuance', 'SkipProcess'
        [EntityRefID] BIGINT NOT NULL,       -- VRD_EntryID, Issuance EntryID, etc.
        [LotNo] VARCHAR(50) NOT NULL,
        [OrderNo] VARCHAR(50) NULL,
        [ItemCode] VARCHAR(50) NULL,
        [ItemName] NVARCHAR(200) NULL,
        [ProcessID] INT NULL,
        [ProcessName] NVARCHAR(100) NULL,
        [MakerID] BIGINT NULL,
        [MakerName] NVARCHAR(150) NULL,
        [Qty] NUMERIC(18,2) NOT NULL DEFAULT 0,
        [RequestedBy] VARCHAR(50) NOT NULL,
        [RequestedDT] DATETIME NOT NULL DEFAULT GETDATE(),
        [Reason] NVARCHAR(500) NOT NULL,
        [MachineName] VARCHAR(100) NULL,
        [Status] VARCHAR(20) NOT NULL DEFAULT 'Pending', -- 'Pending', 'Approved', 'Rejected', 'Cancelled'
        [ReviewedBy] VARCHAR(50) NULL,
        [ReviewedDT] DATETIME NULL,
        [DirectorRemarks] NVARCHAR(500) NULL,
        [TaskId] INT NULL
    );

    CREATE INDEX IX_ProdDelReq_Active ON [dbo].[ProductionDeletionRequests] ([EntityRefID], [Status]);
    CREATE INDEX IX_ProdDelReq_LotNo ON [dbo].[ProductionDeletionRequests] ([LotNo], [Status]);
    CREATE INDEX IX_ProdDelReq_TypeStatus ON [dbo].[ProductionDeletionRequests] ([RequestType], [Status]);
END
GO

CREATE OR ALTER FUNCTION [dbo].[fn_IsLotPendingDeletion] (@LotNo VARCHAR(50), @VRD_EntryID BIGINT = 0)
RETURNS BIT
AS
BEGIN
    IF EXISTS (
        SELECT 1 FROM dbo.ProductionDeletionRequests WITH (NOLOCK)
        WHERE Status = 'Pending'
          AND (
              (@VRD_EntryID > 0 AND EntityRefID = @VRD_EntryID)
              OR (@VRD_EntryID = 0 AND LotNo = @LotNo)
          )
    )
        RETURN 1;
    RETURN 0;
END
GO

-- ----------------------------------------------------------------------------------------------------
-- RM_PO_Payment_Terms: Table for Raw Material PO payment terms lookup
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[RM_PO_Payment_Terms]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[RM_PO_Payment_Terms](
        [EntryID] [int] IDENTITY(1,1) NOT NULL,
        [PaymentTerms] [varchar](50) NOT NULL,
        CONSTRAINT [PK_RM_PO_Payment_Terms] PRIMARY KEY CLUSTERED ([PaymentTerms] ASC)
    );

    INSERT INTO [dbo].[RM_PO_Payment_Terms] ([PaymentTerms])
    VALUES ('Cash'), ('Credit');
END
GO

-- ----------------------------------------------------------------------------------------------------
-- Security Setting: RM_PO_Handling
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'RM_PO_Handling')
BEGIN
    INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
    VALUES ('RM_PO_Handling', '', 0);
END
GO

-- ----------------------------------------------------------------------------------------------------
-- Security Setting: Delete_RM_Receiving
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'Delete_RM_Receiving')
BEGIN
    INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
    VALUES ('Delete_RM_Receiving', '', 0);
END
GO

-- ----------------------------------------------------------------------------------------------------
-- Security Setting: Delete_RM_Issuance
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'Delete_RM_Issuance')
BEGIN
    IF EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'DeleteRMIssuance')
    BEGIN
        INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
        SELECT 'Delete_RM_Issuance', Password, PasswordEncrypted FROM dbo.Security WHERE SettingName = 'DeleteRMIssuance';
    END
    ELSE
    BEGIN
        INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
        VALUES ('Delete_RM_Issuance', '', 0);
    END
END
GO

-- ----------------------------------------------------------------------------------------------------
-- Security Setting: Delete_Semi_Finish_Opening
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'Delete_Semi_Finish_Opening')
BEGIN
    INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
    VALUES ('Delete_Semi_Finish_Opening', '', 0);
END
GO

-- ----------------------------------------------------------------------------------------------------
-- Table: RawMaterialIssuance - Add Entry_Type, Vendor_AccNo, Vendor_PO_No, FCO_OrderNo, Vendor_VchrNo
-- ----------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'RawMaterialIssuance' AND COLUMN_NAME = 'Entry_Type')
BEGIN
    ALTER TABLE dbo.RawMaterialIssuance ADD Entry_Type INT NULL DEFAULT 0;
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'RawMaterialIssuance' AND COLUMN_NAME = 'Vendor_AccNo')
BEGIN
    ALTER TABLE dbo.RawMaterialIssuance ADD Vendor_AccNo VARCHAR(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'RawMaterialIssuance' AND COLUMN_NAME = 'Vendor_PO_No')
BEGIN
    ALTER TABLE dbo.RawMaterialIssuance ADD Vendor_PO_No VARCHAR(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'RawMaterialIssuance' AND COLUMN_NAME = 'FCO_OrderNo')
BEGIN
    ALTER TABLE dbo.RawMaterialIssuance ADD FCO_OrderNo VARCHAR(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'RawMaterialIssuance' AND COLUMN_NAME = 'Vendor_VchrNo')
BEGIN
    ALTER TABLE dbo.RawMaterialIssuance ADD Vendor_VchrNo VARCHAR(50) NULL;
END
GO

-- ----------------------------------------------------------------------------------------------------
-- View: VRawMaterialIssuanceList - ensure Total_Issued_Qty and TEmpID are included
-- ----------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[VRawMaterialIssuanceList]
AS
SELECT        dbo.RawMaterialIssuance.IssNo, dbo.RawMaterialIssuance.DT, dbo.RawMaterialIssuance.EntryDT, dbo.RawMaterialIssuance.UserName, dbo.RawMaterialIssuance.ComputerName, dbo.RawMaterialIssuance.VI_RefID, 
                         dbo.RawMaterialIssuance.IssdToEmpID, dbo.RawMaterialIssuance.VchrNo, dbo.RawMaterialIssuance.VO_OrderNo, dbo.RawMaterialIssuance.AuthorizedByEmpID, dbo.RawMaterialIssuance.EntryID, 
                         dbo.VEmp.name AS IssdToEmpName, 
                         ISNULL(dbo.Makers.VenderName, VVendersAndMakers.AccTitle) AS VenderName, 
                         TInner1.RM, dbo.VEmp.deptid, 
                         ISNULL(dbo.VendIssued.VendID, VVendersAndMakers.VendID) AS VendID, 
                         dbo.RawMaterialIssuance.Remarks, dbo.RawMaterialIssuance.Entry_Type, 
                         dbo.RawMaterialIssuance.Vendor_AccNo, dbo.RawMaterialIssuance.Vendor_PO_No, dbo.RawMaterialIssuance.Vendor_VchrNo, dbo.RawMaterialIssuance.FCO_OrderNo,
                         VVendersAndMakers.AccTitle AS Debit_Note_Vendor,
                         TInner1.Total_Issued_Qty,
                         TEmpID.IssdToEmpIDOnly
FROM            dbo.Makers RIGHT OUTER JOIN
                         dbo.VendIssued ON dbo.Makers.VendID = dbo.VendIssued.VendID RIGHT OUTER JOIN
                         dbo.RawMaterialIssuance ON dbo.VendIssued.EntryID = dbo.RawMaterialIssuance.VI_RefID
                         OUTER APPLY (SELECT CASE WHEN CHARINDEX('}', dbo.RawMaterialIssuance.IssdToEmpID) > 2 
                                                  THEN SUBSTRING(dbo.RawMaterialIssuance.IssdToEmpID, 2, CHARINDEX('}', dbo.RawMaterialIssuance.IssdToEmpID) - 2)
                                                  ELSE dbo.RawMaterialIssuance.IssdToEmpID END AS IssdToEmpIDOnly) TEmpID
                         LEFT OUTER JOIN
                         dbo.VEmp ON TEmpID.IssdToEmpIDOnly = dbo.VEmp.empid LEFT OUTER JOIN
                             (SELECT        IssNo, MAX('{' + RMID1 + '} ' + RMName) AS RM, SUM(Qty) AS Total_Issued_Qty
                               FROM            dbo.VRawMaterialIssuance
                               GROUP BY IssNo) AS TInner1 ON dbo.RawMaterialIssuance.IssNo = TInner1.IssNo
LEFT JOIN VVendersAndMakers ON dbo.RawMaterialIssuance.Vendor_AccNo = VVendersAndMakers.AccNo
GO

-- ----------------------------------------------------------------------------------------------------
-- View: VVendReceivingList - includes DispatchQty, StoreTransferQty, IsLotClosed for Reporting and UI
-- ----------------------------------------------------------------------------------------------------
CREATE OR ALTER VIEW [dbo].[VVendReceivingList]
AS
SELECT     dbo.VendReceived.EntryID, dbo.VendReceived.VendID, dbo.VendReceived.DT, dbo.VendReceived.UserID, dbo.VendReceived.ProcessID, dbo.vendRcvdDetail.RecieptID, dbo.vendRcvdDetail.ItemCode, dbo.vendRcvdDetail.RcvdQty, dbo.vendRcvdDetail.Wastage, 
                  dbo.vendRcvdDetail.LostQty, dbo.Makers.VenderName, dbo.Makers.VendID1, CAST(CONVERT(Varchar(10), dbo.VendReceived.DT, 1) AS DATETIME) AS OnlyDT, dbo.vendRcvdDetail.ReqAuth, dbo.VendReceived.Issuance_RefID, dbo.Processes.Description, 
                  dbo.ItemProcesses.Scanning, dbo.vendRcvdDetail.LotNo, dbo.vendRcvdDetail.NextProcessID, dbo.vendRcvdDetail.IssQty, dbo.vendRcvdDetail.EntryID AS VRD_EntryID, dbo.vendRcvdDetail.Opening_RefID, dbo.Items.CatID, dbo.vendRcvdDetail.OrderNo, 
                  dbo.VendIssued.MasterPONo, dbo.vendRcvdDetail.ReWorkLot, FOrderItems.CompItemCode, dbo.vendRcvdDetail.ReWorkQty, dbo.FCustomerOrders.CustCode, dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.Items.GroupID, 
                  dbo.ItemGroups.Description AS ItemGroup, dbo.VendReceived.EmpID, T1.VRD_From_RefID, dbo.VendIssued.DT AS IssDT, dbo.VendIssdDetail.IssQty AS Issuance_IssQty, dbo.VendIssdDetail.RcvdQty AS Issuance_RcvdQty, 
                  dbo.VendReceived_Employees_F(dbo.VendReceived.EntryID) AS Empoloyees, TDL.VRD_RefID, dbo.VendIssdDetail.ReturnDT, dbo.MakerPostedBillsDetail_Receivings.EntryID AS MPB_D_EntryID, dbo.MakerPostedBills.BillNo, dbo.FCustomerOrders.InternalRefNo, 
                  FOrderItems.OrderQty, dbo.VendIssued.Closed, dbo.VItems_Complaints.ItemID AS ComplaintItemID, dbo.Lots_List.Batch_No, dbo.Lots_List.Mill_Certificate_No, dbo.Items.TipSize, dbo.VendReceived.EntryDT, dbo.Employees.Phone1, 
                  VHubSupervisors.Hub_Name, VHubSupervisors.Supervisors,
                  ISNULL(TDL.DispatchQty, 0) AS DispatchQty,
                  ISNULL(TTRF.StoreTransferQty, 0) AS StoreTransferQty,
                  CASE WHEN TLC.ClosedLotNo IS NOT NULL THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsLotClosed
FROM        dbo.Employees RIGHT OUTER JOIN
                  dbo.VendReceived INNER JOIN
                  dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID INNER JOIN
                  dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID INNER JOIN
                  dbo.Processes ON dbo.VendReceived.ProcessID = dbo.Processes.ProcessID INNER JOIN
                  dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID LEFT OUTER JOIN
                  dbo.Lots_List ON dbo.vendRcvdDetail.LotNo = dbo.Lots_List.LotNo LEFT OUTER JOIN
                  dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                  dbo.VItems_Complaints ON dbo.Items.ItemID = dbo.VItems_Complaints.ItemID LEFT OUTER JOIN
                  dbo.MakerPostedBillsDetail_Receivings INNER JOIN
                  dbo.MakerPostedBills ON dbo.MakerPostedBillsDetail_Receivings.MPB_RefID = dbo.MakerPostedBills.EntryID ON dbo.vendRcvdDetail.EntryID = dbo.MakerPostedBillsDetail_Receivings.VRD_RefID LEFT OUTER JOIN
                  dbo.VendIssued INNER JOIN
                  dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID ON dbo.vendRcvdDetail.Issue_RefID = dbo.VendIssdDetail.EntryID LEFT OUTER JOIN
                  dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID ON dbo.Employees.empid = dbo.VendReceived.EmpID LEFT OUTER JOIN
                  dbo.VFOrderItems_Grouped AS FOrderItems ON dbo.vendRcvdDetail.OrderNo = FOrderItems.OrderNo AND dbo.vendRcvdDetail.ItemCode = FOrderItems.CompItemCode LEFT OUTER JOIN
                  dbo.ItemProcesses ON dbo.Processes.ProcessID = dbo.ItemProcesses.ProcessID AND dbo.vendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID AND dbo.VendReceived.ProcessID = dbo.ItemProcesses.ProcessID LEFT OUTER JOIN
                      (SELECT     VRD_From_RefID
                       FROM        dbo.LotTransferDetails
                       WHERE     (Type = 1)
                       GROUP BY VRD_From_RefID) AS T1 ON dbo.vendRcvdDetail.EntryID = T1.VRD_From_RefID LEFT OUTER JOIN
                      (SELECT     VRD_RefID, SUM(Qty) AS DispatchQty
                       FROM        dbo.DispatchListDetail_VRD
                       GROUP BY VRD_RefID) AS TDL ON dbo.vendRcvdDetail.EntryID = TDL.VRD_RefID LEFT OUTER JOIN
                      (SELECT     VRD_RefID, SUM(Qty) AS StoreTransferQty
                       FROM        dbo.TransferredToReadyFinishLotsDetail
                       GROUP BY VRD_RefID) AS TTRF ON dbo.vendRcvdDetail.EntryID = TTRF.VRD_RefID LEFT OUTER JOIN
                      (SELECT     LotNo AS ClosedLotNo
                       FROM        dbo.Lots_Closed
                       GROUP BY LotNo) AS TLC ON dbo.vendRcvdDetail.LotNo = TLC.ClosedLotNo
                LEFT OUTER JOIN dbo.ItemProcessGroups ON dbo.vendRcvdDetail.ItemCode = dbo.ItemProcessGroups.ItemID 
                LEFT OUTER JOIN dbo.ProcessGroupsProcesses ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID 
                                                          AND dbo.VendReceived.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID 
                LEFT OUTER JOIN dbo.VHubSupervisors ON dbo.ProcessGroupsProcesses.Group_RefID = dbo.VHubSupervisors.GroupID 
                                                  AND dbo.ProcessGroupsProcesses.Hub_Name = dbo.VHubSupervisors.Hub_Name
GO

-- ==============================================================================
-- VENDASSITEMS: HARMONIZE CUSTCODE & SP_VENDASSITEM FOR ALL CLIENTS
-- ==============================================================================

-- 1. Ensure CustCode column exists on VendAssItems (Nullable for backward compatibility)
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('VendAssItems') AND name = 'CustCode')
BEGIN
    ALTER TABLE [dbo].[VendAssItems] ADD [CustCode] VARCHAR(50) NULL;
END
GO

-- 1b. Ensure default constraint exists for CustCode so omitted inserts never fail
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('VendAssItems') AND name = 'CustCode')
   AND NOT EXISTS (SELECT 1 FROM sys.default_constraints WHERE parent_object_id = OBJECT_ID('VendAssItems') AND col_name(parent_object_id, parent_column_id) = 'CustCode')
BEGIN
    ALTER TABLE [dbo].[VendAssItems] ADD CONSTRAINT [DF_VendAssItems_CustCode] DEFAULT ('Stock') FOR [CustCode];
END
GO

-- 2. Update SP_VendAssItem to make @CustCode optional (default NULL -> 'Stock') and inline bulk assignment
CREATE OR ALTER PROCEDURE [dbo].[SP_VendAssItem] 
    @VendID AS INT,
    @ItemID AS VARCHAR(50) = '0',
    @ProcessID AS INT,
    @Rate AS REAL = 0,
    @CustCode AS VARCHAR(50) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @PlantRate AS FLOAT;
    DECLARE @StampRate AS FLOAT;
    DECLARE @SnaffRate AS FLOAT;
    DECLARE @Unit AS VARCHAR(50);
    DECLARE @EffectiveCustCode AS VARCHAR(50) = ISNULL(NULLIF(@CustCode, ''), 'Stock');

    IF @ItemID <> '0' 
    BEGIN
        SELECT @PlantRate = PlantRate, @StampRate = StampRate, @SnaffRate = SnaffRate, @Unit = Unit 
        FROM Items 
        WHERE ItemID = @ItemID;

        INSERT INTO VendAssItems(VendID, ProcessID, ItemID, Rate, PlantRate, StampRate, SnaffRate, Unit, CustCode)
        VALUES(@VendID, @ProcessID, @ItemID, @Rate, @PlantRate, @StampRate, @SnaffRate, @Unit, @EffectiveCustCode);
    END
    ELSE
    BEGIN
        -- Bulk assign unassigned items for this maker, process & customer
        INSERT INTO VendAssItems(VendID, ProcessID, ItemID, Rate, PlantRate, StampRate, SnaffRate, Unit, CustCode)
        SELECT @VendID, @ProcessID, ItemID, @Rate, PlantRate, StampRate, SnaffRate, Unit, @EffectiveCustCode
        FROM Items 
        WHERE ItemID IN (SELECT ItemID FROM ItemProcesses WHERE ProcessID = @ProcessID) 
          AND ItemID NOT IN (
              SELECT ItemID 
              FROM VendAssItems 
              WHERE VendID = @VendID 
                AND ProcessID = @ProcessID
                AND (CustCode = @EffectiveCustCode OR (@EffectiveCustCode = 'Stock' AND (CustCode IS NULL OR CustCode = '' OR CustCode = 'Stock')))
          );
    END
END
GO

-- 3. Harmonize VMakerAssItems view so CustCode is always exposed
CREATE OR ALTER VIEW [dbo].[VMakerAssItems]
AS
SELECT  dbo.ItemGroups.Description, dbo.Makers.VenderName, dbo.Makers.PhaseID, dbo.Makers.VendType, dbo.Makers.RepairDedRate, 
        dbo.VItems1.ItemName, dbo.VItems1.Unit, dbo.VItems1.Type, dbo.Makers.Active, 
        dbo.Makers.VendID1, dbo.VendAssItems.EntryID, dbo.VendAssItems.VendID, dbo.VendAssItems.ProcessID, dbo.VendAssItems.ItemID, 
        dbo.VendAssItems.Rate, dbo.VendAssItems.PlantRate, dbo.VendAssItems.StampRate, 
        dbo.VendAssItems.SnaffRate, dbo.VendAssItems.Unit AS AssignedUnit, dbo.VendAssItems.Remarks, 
        dbo.VItems1.ItemSize, dbo.VItems1.SizeUnit, dbo.VendAssItems.CustCode
FROM    dbo.VendAssItems INNER JOIN
        dbo.Makers ON dbo.VendAssItems.VendID = dbo.Makers.VendID INNER JOIN
        dbo.VItems1 ON dbo.VendAssItems.ItemID = dbo.VItems1.ItemID LEFT OUTER JOIN
        dbo.ItemGroups ON dbo.VItems1.GroupID = dbo.ItemGroups.ID;
GO

-- ====================================================================================================
-- Universal Entity Attachments & Notes System (Customers, Orders, Invoices, Employees)
-- ====================================================================================================

-- 1. EntityAttachments Table
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'EntityAttachments')
BEGIN
    CREATE TABLE [dbo].[EntityAttachments] (
        [Id]                BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [EntityType]        VARCHAR(50) NOT NULL,          -- 'Customer', 'Order', 'Invoice', 'Employee'
        [EntityId]          VARCHAR(100) NOT NULL,         -- e.g. CustCode, OrderNo, InvoiceNo, EmpID
        [EntitySecondaryId] VARCHAR(100) NULL,             -- e.g. Country (for ForeignCustomers composite key)
        [OriginalFileName]  NVARCHAR(500) NOT NULL,        -- e.g. "Tax_Exemption_Certificate_2026.pdf"
        [StoredFileName]    NVARCHAR(500) NOT NULL,        -- e.g. "guid_Tax_Exemption_Certificate_2026.pdf"
        [FilePath]          NVARCHAR(1000) NOT NULL,       -- e.g. "/uploads/attachments/customer/..."
        [FileSize]          BIGINT NOT NULL DEFAULT 0,     -- Size in bytes
        [FileExtension]     VARCHAR(20) NOT NULL,          -- e.g. ".pdf", ".xlsx", ".dwg"
        [ContentType]       VARCHAR(150) NULL,             -- MIME type
        [Remarks]           NVARCHAR(500) NULL,            -- Optional user description / tag
        [UploadedBy]        NVARCHAR(100) NOT NULL,        -- Current user name
        [UploadedAt]        DATETIME2 NOT NULL DEFAULT GETDATE(),
        [IsDeleted]         BIT NOT NULL DEFAULT 0,
        [DeletedBy]         NVARCHAR(100) NULL,
        [DeletedAt]         DATETIME2 NULL
    );

    CREATE NONCLUSTERED INDEX [IX_EntityAttachments_Lookup] 
        ON [dbo].[EntityAttachments]([EntityType], [EntityId], [EntitySecondaryId], [IsDeleted])
        INCLUDE ([OriginalFileName], [FileSize], [FileExtension], [UploadedAt], [UploadedBy]);
        
    PRINT 'Created table: EntityAttachments';
END
GO

-- 2. EntityNotes Table
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'EntityNotes')
BEGIN
    CREATE TABLE [dbo].[EntityNotes] (
        [Id]                BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [EntityType]        VARCHAR(50) NOT NULL,          -- 'Customer', 'Order', 'Invoice', 'Employee'
        [EntityId]          VARCHAR(100) NOT NULL,         -- e.g. CustCode, OrderNo, InvoiceNo, EmpID
        [EntitySecondaryId] VARCHAR(100) NULL,             -- e.g. Country (for ForeignCustomers composite key)
        [NoteText]          NVARCHAR(MAX) NOT NULL DEFAULT '',
        [LastModifiedBy]    NVARCHAR(100) NOT NULL,
        [LastModifiedAt]    DATETIME2 NOT NULL DEFAULT GETDATE()
    );

    CREATE NONCLUSTERED INDEX [IX_EntityNotes_Lookup] 
        ON [dbo].[EntityNotes]([EntityType], [EntityId], [EntitySecondaryId]);
        
    PRINT 'Created table: EntityNotes';
END
GO

-- ====================================================================================================
-- SCRIPT: Production Approval Options in MenuOptions Catalog
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdIssuanceDeletionApproval')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdIssuanceDeletionApproval', 'Issuance Deletion Approvals', 'Production', 'IssuanceDeletionApproval');
END
ELSE
BEGIN
    UPDATE MenuOptions SET OptionName = 'Issuance Deletion Approvals', ModuleName = 'Production', FormName = 'IssuanceDeletionApproval' WHERE OptionID = 'PrdIssuanceDeletionApproval';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdSkipProcessApproval')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdSkipProcessApproval', 'Skip Process Approvals', 'Production', 'SkipProcessApproval');
END
ELSE
BEGIN
    UPDATE MenuOptions SET OptionName = 'Skip Process Approvals', ModuleName = 'Production', FormName = 'SkipProcessApproval' WHERE OptionID = 'PrdSkipProcessApproval';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdLotDeletionApproval')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdLotDeletionApproval', 'Lot Deletion Approvals', 'Production', 'LotDeletionApproval');
END
ELSE
BEGIN
    UPDATE MenuOptions SET OptionName = 'Lot Deletion Approvals', ModuleName = 'Production', FormName = 'LotDeletionApproval' WHERE OptionID = 'PrdLotDeletionApproval';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdApprovalHistory')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdApprovalHistory', 'Approval History', 'Production', 'ApprovalHistory');
END
ELSE
BEGIN
    UPDATE MenuOptions SET OptionName = 'Approval History', ModuleName = 'Production', FormName = 'ApprovalHistory' WHERE OptionID = 'PrdApprovalHistory';
END
GO

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdMakerRateApproval')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdMakerRateApproval', 'Maker Rate Approvals', 'Production', 'MakerRateApproval');
END
ELSE
BEGIN
    UPDATE MenuOptions SET OptionName = 'Maker Rate Approvals', ModuleName = 'Production', FormName = 'MakerRateApproval' WHERE OptionID = 'PrdMakerRateApproval';
END
GO

-- Harmonize Production Issuance List: rename PrdMakerPOList -> 'Issuance List' and migrate legacy PrdIssuanceList
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdMakerPOList')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdMakerPOList', 'Issuance List', 'Production', 'MakerPOList');
END
ELSE
BEGIN
    UPDATE MenuOptions SET OptionName = 'Issuance List', ModuleName = 'Production' WHERE OptionID = 'PrdMakerPOList';
END
GO

INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT umo.UserID, 'PrdMakerPOList'
FROM UserMenuOptions umo
WHERE umo.OptionID = 'PrdIssuanceList'
  AND NOT EXISTS (SELECT 1 FROM UserMenuOptions e WHERE e.UserID = umo.UserID AND e.OptionID = 'PrdMakerPOList');

DELETE FROM UserMenuOptions WHERE OptionID = 'PrdIssuanceList';
DELETE FROM MenuOptions WHERE OptionID = 'PrdIssuanceList';
GO

-- Add dedicated MenuOptions entry for Payroll -> Attendance Approvals
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrlAttendanceApproval')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrlAttendanceApproval', 'Attendance Approvals', 'Payroll', 'AttendanceApproval');
END
ELSE
BEGIN
    UPDATE MenuOptions
    SET OptionName = 'Attendance Approvals',
        ModuleName = 'Payroll',
        FormName = 'AttendanceApproval'
    WHERE OptionID = 'PrlAttendanceApproval';
END
GO

-- Add dedicated MenuOptions entry for Production -> Auth. Rejection
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'PrdAuthRejection')
BEGIN
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName)
    VALUES ('PrdAuthRejection', 'Auth. Rejection', 'Production', 'RejectionAuthorization');
END
ELSE
BEGIN
    UPDATE MenuOptions
    SET OptionName = 'Auth. Rejection',
        ModuleName = 'Production',
        FormName = 'RejectionAuthorization'
    WHERE OptionID = 'PrdAuthRejection';
END
GO

-- ====================================================================================================
-- SCRIPT: Consolidated Workflow Approval History View
-- ====================================================================================================
CREATE OR ALTER VIEW [dbo].[vw_WorkflowApprovalHistory]
AS
SELECT 
    'ProductionDeletionRequests' AS SourceTable,
    p.[Id] AS RecordId,
    p.[TaskId],
    CASE 
        WHEN p.[RequestType] = 'LotReceiving' THEN 'DeleteLotAuthorization'
        WHEN p.[RequestType] IN ('LotIssuance', 'MasterPOIssuance') THEN 'DeleteProductionIssuance'
        WHEN p.[RequestType] = 'SkipProcess' THEN 'SkipProcess'
        ELSE p.[RequestType]
    END AS WorkflowCode,
    ISNULL(wc.[WorkflowName], p.[RequestType]) AS WorkflowName,
    ISNULL(wc.[Module], 'Production') AS Module,
    p.[LotNo],
    p.[OrderNo],
    p.[ItemCode],
    p.[ItemName],
    p.[ProcessName],
    CASE 
        WHEN p.[RequestType] = 'SkipProcess' THEN NULL 
        ELSE p.[MakerName] 
    END AS MakerName,
    CASE 
        WHEN p.[RequestType] = 'SkipProcess' THEN p.[MakerName] 
        ELSE NULL 
    END AS TargetProcessName,
    p.[Qty],
    p.[Reason] AS RequestReason,
    p.[RequestedBy],
    p.[RequestedDT],
    p.[MachineName],
    p.[Status],
    p.[ReviewedBy] AS ActionBy,
    p.[ReviewedDT] AS ActionDT,
    p.[DirectorRemarks] AS ActionRemarks
FROM [dbo].[ProductionDeletionRequests] p WITH (NOLOCK)
LEFT JOIN [dbo].[WorkflowConfigurations] wc WITH (NOLOCK) ON wc.[WorkflowCode] = (
    CASE 
        WHEN p.[RequestType] = 'LotReceiving' THEN 'DeleteLotAuthorization'
        WHEN p.[RequestType] IN ('LotIssuance', 'MasterPOIssuance') THEN 'DeleteProductionIssuance'
        WHEN p.[RequestType] = 'SkipProcess' THEN 'SkipProcess'
        ELSE p.[RequestType]
    END
)

UNION ALL

SELECT 
    'TaskItems' AS SourceTable,
    t.[Id] AS RecordId,
    t.[Id] AS TaskId,
    CASE 
        WHEN t.[SourceEntityType] IN ('AttendanceWorkflow', 'AttendanceApproval') THEN 'AttendanceApproval'
        WHEN t.[SourceEntityType] IN ('MakerItemRateWorkflow', 'MakerRateChange') THEN 'MakerRateChange'
        ELSE t.[SourceEntityType]
    END AS WorkflowCode,
    ISNULL(wc.[WorkflowName], t.[SourceEntityType]) AS WorkflowName,
    ISNULL(wc.[Module], 'General') AS Module,
    NULL AS LotNo,
    NULL AS OrderNo,
    NULL AS ItemCode,
    t.[Title] AS ItemName,
    NULL AS ProcessName,
    NULL AS MakerName,
    NULL AS TargetProcessName,
    NULL AS Qty,
    t.[Description] AS RequestReason,
    t.[AssignedBy] AS RequestedBy,
    t.[CreatedAt] AS RequestedDT,
    NULL AS MachineName,
    CASE t.[Status]
        WHEN 2 THEN 'Approved'
        WHEN 3 THEN 'Rejected'
        WHEN 0 THEN 'Pending'
        WHEN 1 THEN 'Pending'
        ELSE 'Pending'
    END AS Status,
    t.[CompletedBy] AS ActionBy,
    t.[CompletedAt] AS ActionDT,
    (SELECT TOP 1 tc.[Content] FROM [dbo].[TaskComments] tc WITH (NOLOCK) WHERE tc.[TaskId] = t.[Id] ORDER BY tc.[Id] DESC) AS ActionRemarks
FROM [dbo].[TaskItems] t WITH (NOLOCK)
INNER JOIN [dbo].[WorkflowConfigurations] wc WITH (NOLOCK) ON wc.[WorkflowCode] = (
    CASE 
        WHEN t.[SourceEntityType] IN ('AttendanceWorkflow', 'AttendanceApproval') THEN 'AttendanceApproval'
        WHEN t.[SourceEntityType] IN ('MakerItemRateWorkflow', 'MakerRateChange') THEN 'MakerRateChange'
        ELSE t.[SourceEntityType]
    END
)
WHERE t.[SourceEntityType] NOT IN ('DeleteLotAuthorization', 'DeleteProductionIssuance', 'SkipProcess');
GO


-- ==============================================================================
-- PPC Order Planning: Semi-Finished (SF) Stock Support
-- ==============================================================================

IF NOT EXISTS (
    SELECT 1 FROM sys.columns 
    WHERE object_id = OBJECT_ID('PPC_Order_Item_Planning') AND name = 'SFStockQty'
)
BEGIN
    ALTER TABLE PPC_Order_Item_Planning ADD SFStockQty INT NOT NULL CONSTRAINT DF_PPC_SFStockQty DEFAULT 0;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'PPC_Order_Item_SF_Allocations')
BEGIN
    CREATE TABLE PPC_Order_Item_SF_Allocations (
        EntryID INT IDENTITY(1,1) PRIMARY KEY,
        OrderNo VARCHAR(100) NOT NULL,
        ItemID VARCHAR(50) NOT NULL,
        SOO_RefID INT NOT NULL,
        ProcessID INT NOT NULL,
        ProcessName NVARCHAR(100) NULL,
        LotNo VARCHAR(100) NULL,
        BatchNo VARCHAR(100) NULL,
        Shelf_RefID INT NULL,
        StoreLocation NVARCHAR(200) NULL,
        AllocatedQty INT NOT NULL,
        CreatedAt DATETIME2 NOT NULL DEFAULT GETUTCDATE(),
        CreatedBy NVARCHAR(100) NULL
    );

    CREATE INDEX IX_PPC_SF_Alloc_Order_Item ON PPC_Order_Item_SF_Allocations(OrderNo, ItemID);
END
GO

-- ============================================================================
-- Fix VSFStockTransaction View: Ensure LotNo is populated for manual SF open receiving
-- Fallback to StockOrderOpening.LotNo_Manual when VendRcvdDetail.LotNo is null
-- ============================================================================
CREATE OR ALTER VIEW [dbo].[VSFStockTransaction]
AS
SELECT        dbo.StockOrderOpening.EntryID, dbo.VendIssued.UserName, dbo.VendIssued.DT, dbo.VendIssdDetail.ItemCode, dbo.Items.ItemName, dbo.StockOrderOpening.ProcessID, dbo.Processes.Description, dbo.StockOrderOpening_Issuance.QtyIssd, 1 AS Issuance, 
                         Location, StoreName, Store_RefID, ISNULL(NULLIF(VendIssdDetail.LotNo, ''), StockOrderOpening.LotNo_Manual) AS LotNo
FROM            dbo.StockOrderOpening_Issuance INNER JOIN
                         dbo.StockOrderOpening ON dbo.StockOrderOpening_Issuance.SOO_RefID = dbo.StockOrderOpening.EntryID INNER JOIN
                         dbo.VendIssdDetail ON dbo.VendIssdDetail.EntryID = dbo.StockOrderOpening_Issuance.VID_RefID INNER JOIN
                         dbo.VendIssued ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
                         dbo.Items ON dbo.VendIssdDetail.ItemCode = dbo.Items.ItemID INNER JOIN
                         dbo.Processes ON dbo.StockOrderOpening.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         VStoreShelfs ON VStoreShelfs.EntryID = StockOrderOpening.Shelf_RefID
UNION
SELECT        StockOrderOpening.EntryID, UserName, CAST(CONVERT(VARCHAR(50), DTEntry, 6) AS DATETIME), Items.ItemID, ItemName, StockOrderOpening.ProcessID, Processes.Description, StockOrderOpening.Qty, 0 AS Issuance, Location, StoreName, Store_RefID, 
                         ISNULL(NULLIF(VendRcvdDetail.LotNo, ''), StockOrderOpening.LotNo_Manual) AS LotNo
FROM            StockOrderOpening INNER JOIN
                         Items ON StockOrderOpening.ItemID = Items.ItemID INNER JOIN
                         Processes ON StockOrderOpening.ProcessID = Processes.ProcessID INNER JOIN
                         VStoreShelfs ON VStoreShelfs.EntryID = StockOrderOpening.Shelf_RefID LEFT OUTER JOIN
                         LotTransferDetails ON StockOrderOpening.EntryID = LotTransferDetails.SOO_RefID LEFT OUTER JOIN
                         VendRcvdDetail ON LotTransferDetails.VRD_From_RefID = VendRcvdDetail.EntryID
GO


-- ==============================================================================
-- SystemFieldConfigurations Table & Initial Seed
-- Universal configurable form field rules (e.g. Mandatory / Optional / Visible)
-- ==============================================================================
IF NOT EXISTS (SELECT * FROM sys.tables WHERE name = 'SystemFieldConfigurations')
BEGIN
    CREATE TABLE [dbo].[SystemFieldConfigurations] (
        [SettingID] INT IDENTITY(1,1) PRIMARY KEY,
        [Module] VARCHAR(50) NOT NULL,
        [FormKey] VARCHAR(50) NOT NULL,
        [FieldKey] VARCHAR(50) NOT NULL,
        [IsRequired] BIT NOT NULL DEFAULT 1,
        [IsVisible] BIT NOT NULL DEFAULT 1,
        [Description] VARCHAR(255) NULL,
        CONSTRAINT UQ_SystemFieldConfigurations UNIQUE ([Module], [FormKey], [FieldKey])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM [dbo].[SystemFieldConfigurations] WHERE [Module] = 'Production' AND [FormKey] = 'LotIssuance' AND [FieldKey] = 'FactoryWorker')
BEGIN
    INSERT INTO [dbo].[SystemFieldConfigurations] ([Module], [FormKey], [FieldKey], [IsRequired], [IsVisible], [Description])
    VALUES ('Production', 'LotIssuance', 'FactoryWorker', 1, 1, 'Factory Worker selection on Lot Issuance');
END
GO

IF NOT EXISTS (SELECT 1 FROM [dbo].[SystemFieldConfigurations] WHERE [Module] = 'Production' AND [FormKey] = 'LotIssuance' AND [FieldKey] = 'CountedBy')
BEGIN
    INSERT INTO [dbo].[SystemFieldConfigurations] ([Module], [FormKey], [FieldKey], [IsRequired], [IsVisible], [Description])
    VALUES ('Production', 'LotIssuance', 'CountedBy', 0, 1, 'Counted By selection on Lot Issuance');
END
GO

IF NOT EXISTS (SELECT 1 FROM [dbo].[SystemFieldConfigurations] WHERE [Module] = 'Production' AND [FormKey] = 'LotReceiving' AND [FieldKey] = 'FactoryWorker')
BEGIN
    INSERT INTO [dbo].[SystemFieldConfigurations] ([Module], [FormKey], [FieldKey], [IsRequired], [IsVisible], [Description])
    VALUES ('Production', 'LotReceiving', 'FactoryWorker', 1, 1, 'Factory Worker selection on Lot Receiving');
END
GO

IF NOT EXISTS (SELECT 1 FROM [dbo].[SystemFieldConfigurations] WHERE [Module] = 'Production' AND [FormKey] = 'LotReceiving' AND [FieldKey] = 'CheckedBy')
BEGIN
    INSERT INTO [dbo].[SystemFieldConfigurations] ([Module], [FormKey], [FieldKey], [IsRequired], [IsVisible], [Description])
    VALUES ('Production', 'LotReceiving', 'CheckedBy', 1, 1, 'Checked By selection on Lot Receiving');
END
GO

IF NOT EXISTS (SELECT 1 FROM [dbo].[SystemFieldConfigurations] WHERE [Module] = 'Production' AND [FormKey] = 'LotReceiving' AND [FieldKey] = 'CountedBy')
BEGIN
    INSERT INTO [dbo].[SystemFieldConfigurations] ([Module], [FormKey], [FieldKey], [IsRequired], [IsVisible], [Description])
    VALUES ('Production', 'LotReceiving', 'CountedBy', 1, 1, 'Line Counted By selection on Lot Receiving');
END
GO

-- PPC_Order_Item_Purchases: Clean up any erroneous M-ISU / ISU receipt references from MasterPONo
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'MasterPONo')
BEGIN
    UPDATE PPC_Order_Item_Purchases 
    SET VendIssued_RefID = NULL, MasterPONo = NULL, IssuedAt = NULL, IssuedBy = NULL 
    WHERE MasterPONo LIKE 'M-ISU%' OR MasterPONo LIKE 'ISU%';
END
GO


-- ==============================================================================
-- MIGRATION: ADD BUDGETING, FIXED ASSETS, AND GATE MANAGEMENT MODULES
-- Generated for seamless multi-module integration without breaking existing schema
-- ==============================================================================

-- ==============================================================================
-- PHASE 1: BUDGETING, FIXED ASSETS, AND GATE MANAGEMENT MIGRATION SCRIPT
-- Strictly Idempotent, Safe, and Database-Independent (No DROP, No destructive ALTER)
-- ==============================================================================

-- 1. COLUMNS ADDITIONS TO EXISTING TABLES
-- ------------------------------------------------------------------------------

-- Table: dbo.Accounts
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Accounts') AND name = 'BudgetAccount')
    ALTER TABLE dbo.Accounts ADD [BudgetAccount] bit NOT NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Accounts') AND name = 'BudgetAccount_Glance')
    ALTER TABLE dbo.Accounts ADD [BudgetAccount_Glance] bit NOT NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Accounts') AND name = 'IsNonTransaction')
    ALTER TABLE dbo.Accounts ADD [IsNonTransaction] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Accounts') AND name = 'ShowInExpenseReport')
    ALTER TABLE dbo.Accounts ADD [ShowInExpenseReport] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Accounts') AND name = 'ShowInBalanceSheet')
    ALTER TABLE dbo.Accounts ADD [ShowInBalanceSheet] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Accounts') AND name = 'SpecialAccount')
    ALTER TABLE dbo.Accounts ADD [SpecialAccount] bit NULL DEFAULT ((0));
GO

-- Table: dbo.Heads
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Heads') AND name = 'BudgetAccount_Glance')
    ALTER TABLE dbo.Heads ADD [BudgetAccount_Glance] bit NOT NULL DEFAULT ((0));
GO

-- Table: dbo.FixedAssets
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'AcumulatedDepriciation')
    ALTER TABLE dbo.FixedAssets ADD [AcumulatedDepriciation] real NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'DepriciationRate')
    ALTER TABLE dbo.FixedAssets ADD [DepriciationRate] real NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'VRDPO_RefID')
    ALTER TABLE dbo.FixedAssets ADD [VRDPO_RefID] int NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'OldCode')
    ALTER TABLE dbo.FixedAssets ADD [OldCode] varchar(255) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'Disposed')
    ALTER TABLE dbo.FixedAssets ADD [Disposed] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'DTDisposal')
    ALTER TABLE dbo.FixedAssets ADD [DTDisposal] datetime NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'SalePrice')
    ALTER TABLE dbo.FixedAssets ADD [SalePrice] real NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'WDV')
    ALTER TABLE dbo.FixedAssets ADD [WDV] real NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'Remarks')
    ALTER TABLE dbo.FixedAssets ADD [Remarks] varchar(1000) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'From_JV')
    ALTER TABLE dbo.FixedAssets ADD [From_JV] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'VchrNo')
    ALTER TABLE dbo.FixedAssets ADD [VchrNo] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'Disposed_Type')
    ALTER TABLE dbo.FixedAssets ADD [Disposed_Type] tinyint NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'EmpID')
    ALTER TABLE dbo.FixedAssets ADD [EmpID] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'Approved')
    ALTER TABLE dbo.FixedAssets ADD [Approved] tinyint NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'RcvProcessDT')
    ALTER TABLE dbo.FixedAssets ADD [RcvProcessDT] datetime NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'UserName')
    ALTER TABLE dbo.FixedAssets ADD [UserName] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'MachineName')
    ALTER TABLE dbo.FixedAssets ADD [MachineName] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'CaseClosed')
    ALTER TABLE dbo.FixedAssets ADD [CaseClosed] tinyint NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'CC_UserName')
    ALTER TABLE dbo.FixedAssets ADD [CC_UserName] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'CC_MachineName')
    ALTER TABLE dbo.FixedAssets ADD [CC_MachineName] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'CC_EntryDT')
    ALTER TABLE dbo.FixedAssets ADD [CC_EntryDT] datetime NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'EntryDT')
    ALTER TABLE dbo.FixedAssets ADD [EntryDT] datetime NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets') AND name = 'InActiveDT')
    ALTER TABLE dbo.FixedAssets ADD [InActiveDT] datetime NULL;
GO

-- Table: dbo.FixedAssets_Master
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'PercentRate')
    ALTER TABLE dbo.FixedAssets_Master ADD [PercentRate] real NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'AccumAccNo')
    ALTER TABLE dbo.FixedAssets_Master ADD [AccumAccNo] nvarchar(510) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'DepriciationAccNo')
    ALTER TABLE dbo.FixedAssets_Master ADD [DepriciationAccNo] nvarchar(510) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'DepriciationMethodID')
    ALTER TABLE dbo.FixedAssets_Master ADD [DepriciationMethodID] tinyint NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'Tag')
    ALTER TABLE dbo.FixedAssets_Master ADD [Tag] tinyint NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'COA_AccNo')
    ALTER TABLE dbo.FixedAssets_Master ADD [COA_AccNo] varchar(50) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'DepAccNo_Dr')
    ALTER TABLE dbo.FixedAssets_Master ADD [DepAccNo_Dr] nvarchar(100) NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FixedAssets_Master') AND name = 'DepAccNo_Cr')
    ALTER TABLE dbo.FixedAssets_Master ADD [DepAccNo_Cr] nvarchar(100) NULL;
GO

-- Table: dbo.Users (Module Access & Gate Rights)
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'BudgetingMainLink')
    ALTER TABLE dbo.Users ADD [BudgetingMainLink] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'FixedAssetsMainLink')
    ALTER TABLE dbo.Users ADD [FixedAssetsMainLink] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'GateMainLink')
    ALTER TABLE dbo.Users ADD [GateMainLink] bit NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMGateDashboard')
    ALTER TABLE dbo.Users ADD [AWMGateDashboard] bit NOT NULL DEFAULT ((1));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMGateIn')
    ALTER TABLE dbo.Users ADD [AWMGateIn] bit NOT NULL DEFAULT ((1));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMGatePassTypes')
    ALTER TABLE dbo.Users ADD [AWMGatePassTypes] bit NOT NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMVisitors')
    ALTER TABLE dbo.Users ADD [AWMVisitors] bit NOT NULL DEFAULT ((1));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMUserRights')
    ALTER TABLE dbo.Users ADD [AWMUserRights] bit NOT NULL DEFAULT ((0));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMVehicleManagement')
    ALTER TABLE dbo.Users ADD [AWMVehicleManagement] bit NOT NULL DEFAULT ((1));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMMaterialInward')
    ALTER TABLE dbo.Users ADD [AWMMaterialInward] bit NOT NULL DEFAULT ((1));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'AWMMaterialOutward')
    ALTER TABLE dbo.Users ADD [AWMMaterialOutward] bit NOT NULL DEFAULT ((1));
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'GateLastLoginAt')
    ALTER TABLE dbo.Users ADD [GateLastLoginAt] datetime NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'GateLastLogoutAt')
    ALTER TABLE dbo.Users ADD [GateLastLogoutAt] datetime NULL;
GO
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.Users') AND name = 'GateLastSeenAt')
    ALTER TABLE dbo.Users ADD [GateLastSeenAt] datetime NULL;
GO

-- Table: dbo.AttendanceMachine
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.AttendanceMachine') AND name = 'Clientkey')
    ALTER TABLE dbo.AttendanceMachine ADD [Clientkey] varchar(50) NULL DEFAULT ('Default');
GO

-- ------------------------------------------------------------------------------
-- 2. NEW TABLES
-- ------------------------------------------------------------------------------

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'BudgetingAccounts')
BEGIN
    CREATE TABLE [dbo].[BudgetingAccounts] (
    [AccNo] nvarchar(255) NOT NULL,
    [AccTitle] nvarchar(255) NULL,
    [SubAccOf] nvarchar(50) NULL,
    [Type] nvarchar(50) NULL,
    [opendate] nvarchar(50) NULL,
    [openbal] money NULL,
    [Balance] money NULL,
    [Parent] bit NULL DEFAULT ((0)),
    [Active] bit NULL DEFAULT ((0)),
    [CreateDT] datetime NULL DEFAULT (getdate()),
    [UserName] varchar(50) NULL,
    [ComputerName] varchar(50) NULL,
    [Revision] real NULL,
    CONSTRAINT [PK_BudgetingAccounts] PRIMARY KEY CLUSTERED ([AccNo])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FinancialBudgeting')
BEGIN
    CREATE TABLE [dbo].[FinancialBudgeting] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [FinancialYear] varchar(50) NOT NULL,
    [AccNo] nvarchar(255) NOT NULL,
    [Month_July] bigint NULL,
    [Month_August] bigint NULL,
    [Month_September] bigint NULL,
    [Month_October] bigint NULL,
    [Month_November] bigint NULL,
    [Month_December] bigint NULL,
    [Month_January] bigint NULL,
    [Month_February] bigint NULL,
    [Month_March] bigint NULL,
    [Month_April] bigint NULL,
    [Month_May] bigint NULL,
    [Month_June] bigint NULL,
    [Jul_Sep] bigint NULL,
    [Jul_Sep_Revision] bigint NULL,
    [Oct_Dec] bigint NULL,
    [Oct_Dec_Revision] bigint NULL,
    [Jan_Mar] bigint NULL,
    [Jan_Mar_Revision] bigint NULL,
    [Apr_Jun] bigint NULL,
    [Apr_Jun_Revision] bigint NULL,
    [Month_July_R] bigint NULL,
    [Month_August_R] bigint NULL,
    [Month_September_R] bigint NULL,
    [Month_October_R] bigint NULL,
    [Month_November_R] bigint NULL,
    [Month_December_R] bigint NULL,
    [Month_January_R] bigint NULL,
    [Month_February_R] bigint NULL,
    [Month_March_R] bigint NULL,
    [Month_April_R] bigint NULL,
    [Month_May_R] bigint NULL,
    [Month_June_R] bigint NULL,
    CONSTRAINT [PK_FinancialBudgeting] PRIMARY KEY CLUSTERED ([FinancialYear], [AccNo])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FinancialBudgeting_Expenses')
BEGIN
    CREATE TABLE [dbo].[FinancialBudgeting_Expenses] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [FinancialYear] varchar(50) NOT NULL,
    [AccNo] nvarchar(255) NOT NULL,
    [Proposed] bigint NULL,
    [Revised] bigint NULL,
    CONSTRAINT [PK_FinancialBudgeting_Expenses] PRIMARY KEY CLUSTERED ([FinancialYear], [AccNo])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Adjustment')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Adjustment] (
    [EntryID] int NOT NULL,
    [AssetID] varchar(50) NULL,
    [DT] datetime NULL,
    [Remarks] varchar(500) NULL,
    [Cost] float NULL,
    [Adjustment] float NULL,
    [Attachment_Type] varchar(50) NULL,
    [PDFAttachments] varchar(255) NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Approval')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Approval] (
    [EntryID] int NOT NULL,
    [AssetID] varchar(50) NULL,
    [ForwardBy] varchar(50) NULL,
    [DTEntry] datetime NULL,
    [MachineName] varchar(50) NULL,
    [ForwardTo] varchar(50) NULL,
    [DTEntry_Done] datetime NULL,
    [MachineName_Done] varchar(50) NULL,
    [Remarks] varchar(5000) NULL,
    [Approval] int NULL,
    [ForwardBy_Designation] varchar(255) NULL,
    [ForwardTo_Designation] varchar(255) NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Depreciation_Detail')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Detail] (
    [EntryID] int NOT NULL,
    [FA_D_M_RefID] int NULL,
    [AssetID] varchar(50) NULL,
    [Cost] float NULL,
    [BookValue] float NULL,
    [DisposedValue] real NULL,
    [OpeningBalance] float NULL,
    [AccountingYear] float NULL,
    [AccumulatedBalance] float NULL,
    [WrittenDownValue] float NULL,
    [Rate] real NULL,
    [Cost_Last] real NULL,
    [DisposedValue_Last] real NULL,
    [AcquisitionCost_Last] real NULL,
    [Adjustment_Opening] real NULL,
    [AdjustedValue] real NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Depreciation_Detail_Monthwise')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Detail_Monthwise] (
    [EntryID] int NOT NULL,
    [FA_D_M_RefID] int NULL,
    [AssetID] varchar(50) NULL,
    [Cost] real NULL,
    [BookValue] real NULL,
    [DisposedValue] real NULL,
    [OpeningBalance] real NULL,
    [AccountingYear] real NULL,
    [AccumulatedBalance] real NULL,
    [WrittenDownValue] real NULL,
    [Rate] real NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Depreciation_Main')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Main] (
    [EntryID] int NOT NULL,
    [DTFrom] datetime NULL,
    [DTTo] datetime NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Depreciation_Main_Monthwise')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Main_Monthwise] (
    [EntryID] int NOT NULL,
    [DTFrom] datetime NULL,
    [DTTo] datetime NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Disposals')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Disposals] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [AssetID] varchar(50) NOT NULL,
    [DisposalDate] datetime NOT NULL,
    [DisposalType] varchar(50) NULL,
    [DisposalAmount] decimal(18,2) NOT NULL DEFAULT ((0)),
    [Buyer] varchar(255) NULL,
    [Remarks] varchar(MAX) NULL,
    [UserName] varchar(100) NULL,
    [MachineName] varchar(100) NULL,
    [DTEntry] datetime NOT NULL DEFAULT (getdate()),
    CONSTRAINT [PK_FixedAssets_Disposals] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Head_Changes')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Head_Changes] (
    [EntryID] int NOT NULL,
    [AssetID] varchar(50) NULL,
    [FA_M_RefID_Old] int NULL,
    [FA_M_RefID_New] int NULL,
    [Remarks] varchar(255) NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Master_DepreciationRate')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Master_DepreciationRate] (
    [EntryID] int NOT NULL,
    [FA_M_RefID] int NULL,
    [DTFrom] datetime NULL,
    [DTTo] datetime NULL,
    [PercentRate] real NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'FixedAssets_Master_Groups')
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Master_Groups] (
    [Group_Name] varchar(255) NOT NULL,
    [FA_M_RefID] int NOT NULL,
    [Group_Name_Main] varchar(50) NOT NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GateConcernedContacts')
BEGIN
    CREATE TABLE [dbo].[GateConcernedContacts] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [EmpID] varchar(50) NOT NULL,
    [ContactName] varchar(150) NULL,
    [EmailAddress] varchar(150) NULL,
    [WhatsAppNo] varchar(50) NULL,
    [Active] bit NOT NULL DEFAULT ((1)),
    [LastUpdatedBy] varchar(50) NULL,
    [LastUpdatedAt] datetime NOT NULL DEFAULT (getdate()),
    CONSTRAINT [PK_GateConcernedContacts] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GateNotificationLog')
BEGIN
    CREATE TABLE [dbo].[GateNotificationLog] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [SourceModule] varchar(50) NOT NULL,
    [SourceEntryId] int NOT NULL,
    [ChannelName] varchar(20) NOT NULL,
    [RecipientName] varchar(150) NULL,
    [RecipientAddress] varchar(150) NULL,
    [MessageBody] varchar(MAX) NULL,
    [DeliveryStatus] varchar(30) NOT NULL DEFAULT ('Queued'),
    [DeliveryResponse] varchar(500) NULL,
    [CreatedAt] datetime NOT NULL DEFAULT (getdate()),
    [SentAt] datetime NULL,
    [CreatedBy] varchar(50) NULL,
    CONSTRAINT [PK_GateNotificationLog] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GatePassTypes')
BEGIN
    CREATE TABLE [dbo].[GatePassTypes] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [GatePassType] varchar(50) NOT NULL,
    [Active] bit NOT NULL DEFAULT ((1)),
    CONSTRAINT [PK_GatePassTypes] PRIMARY KEY CLUSTERED ([GatePassType])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GatePass_Return')
BEGIN
    CREATE TABLE [dbo].[GatePass_Return] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [GatePassNo] varchar(50) NULL,
    [DT] datetime NULL,
    [SenderName] varchar(255) NULL,
    [PersonName] varchar(255) NULL,
    [VehicleNo] varchar(50) NULL,
    [Description] varchar(255) NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL DEFAULT (getdate()),
    [Returnable] bit NULL DEFAULT ((0)),
    [IssdTo] varchar(255) NULL,
    [GatePassType] varchar(50) NULL,
    [ReturnDT] datetime NULL,
    [DeptID_From] varchar(50) NULL,
    [DeptID_To] varchar(50) NULL,
    [ApprovedBy_Name] varchar(50) NULL,
    [ApprovedBy_Designation] varchar(50) NULL,
    [VendID] int NULL,
    CONSTRAINT [PK_GatePass_Return] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GatePass_Return_Details')
BEGIN
    CREATE TABLE [dbo].[GatePass_Return_Details] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [MEGO_RefID] int NULL,
    [Detail] varchar(255) NULL,
    [Unit] varchar(50) NULL,
    [Packing] varchar(255) NULL,
    [Qty] int NULL,
    CONSTRAINT [PK_GatePass_Return_Details] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GatePass_Return_Receiving')
BEGIN
    CREATE TABLE [dbo].[GatePass_Return_Receiving] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL DEFAULT (getdate()),
    [ME_GO_RefID] int NULL,
    [RcvDT] datetime NULL,
    CONSTRAINT [PK_GatePass_Return_Receiving] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'GatePass_Return_Receiving_Detail')
BEGIN
    CREATE TABLE [dbo].[GatePass_Return_Receiving_Detail] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [ME_GO_Rcv_RefID] int NULL,
    [ME_GO_D_RefID] int NULL,
    [QtyRcvd] int NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'EmpGatePass')
BEGIN
    CREATE TABLE [dbo].[EmpGatePass] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [EmpID] varchar(50) NULL,
    [DT] datetime NULL,
    [TimeOut] char(5) NULL,
    [TimeIn] char(5) NULL,
    [EmpID_Recommendation] varchar(50) NULL,
    [EmpID_Approval] varchar(50) NULL,
    [Purpose] varchar(1000) NULL,
    [GPType] tinyint NULL,
    [TimeTotal] char(5) NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL DEFAULT (getdate()),
    [EmpTimes_RefID] int NULL,
    [HP_TimeOut] char(5) NULL,
    [HP_TimeIn] char(5) NULL,
    [EmpTimes_In_RefID] int NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'EmpGatePass_ApprovalAuthorities')
BEGIN
    CREATE TABLE [dbo].[EmpGatePass_ApprovalAuthorities] (
    [EmpID] varchar(50) NOT NULL,
    CONSTRAINT [PK_EmpGatePass_ApprovalAuthorities] PRIMARY KEY CLUSTERED ([EmpID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MaterialInward')
BEGIN
    CREATE TABLE [dbo].[MaterialInward] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [PoNumber] varchar(50) NULL,
    [SupplierName] varchar(150) NULL,
    [VehicleEntryId] int NULL,
    [VehicleNumber] varchar(50) NULL,
    [DriverName] varchar(100) NULL,
    [DeliveryChallanNo] varchar(50) NULL,
    [InvoiceNo] varchar(50) NULL,
    [Weighment] decimal(18,3) NULL,
    [EntryTime] datetime NOT NULL DEFAULT (getdate()),
    [Status] varchar(20) NOT NULL DEFAULT ('Open'),
    [CreatedBy] varchar(50) NULL,
    [UpdatedBy] varchar(50) NULL,
    [CreatedAt] datetime NOT NULL DEFAULT (getdate()),
    [UpdatedAt] datetime NULL,
    [Remarks] varchar(255) NULL,
    CONSTRAINT [PK_MaterialInward] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MaterialInwardLines')
BEGIN
    CREATE TABLE [dbo].[MaterialInwardLines] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [MaterialInwardId] int NOT NULL,
    [MaterialName] varchar(150) NOT NULL,
    [Quantity] decimal(18,3) NOT NULL DEFAULT ((0)),
    [Uom] varchar(25) NULL,
    CONSTRAINT [PK_MaterialInwardLines] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MaterialOutward')
BEGIN
    CREATE TABLE [dbo].[MaterialOutward] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [SalesOrderNo] varchar(50) NULL,
    [DeliveryOrderNo] varchar(50) NULL,
    [CustomerName] varchar(150) NULL,
    [VehicleEntryId] int NULL,
    [VehicleNumber] varchar(50) NULL,
    [DriverName] varchar(100) NULL,
    [Weighment] decimal(18,3) NULL,
    [EntryTime] datetime NOT NULL DEFAULT (getdate()),
    [Status] varchar(20) NOT NULL DEFAULT ('Dispatched'),
    [CreatedBy] varchar(50) NULL,
    [UpdatedBy] varchar(50) NULL,
    [CreatedAt] datetime NOT NULL DEFAULT (getdate()),
    [UpdatedAt] datetime NULL,
    [Remarks] varchar(255) NULL,
    CONSTRAINT [PK_MaterialOutward] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MaterialOutwardLines')
BEGIN
    CREATE TABLE [dbo].[MaterialOutwardLines] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [MaterialOutwardId] int NOT NULL,
    [MaterialName] varchar(150) NOT NULL,
    [Quantity] decimal(18,3) NOT NULL DEFAULT ((0)),
    [Uom] varchar(25) NULL,
    CONSTRAINT [PK_MaterialOutwardLines] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MiscEntries_GateInTemp')
BEGIN
    CREATE TABLE [dbo].[MiscEntries_GateInTemp] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [GatePassNo] varchar(50) NULL,
    [DT] datetime NULL,
    [PersonName] varchar(255) NULL,
    [VehicleNo] varchar(50) NULL,
    [Description] varchar(255) NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL DEFAULT (getdate()),
    [EmpID] varchar(50) NULL,
    [GatePassType] int NULL DEFAULT ((0)),
    [DeptID] varchar(50) NULL,
    [Approved_HOD] bit NULL DEFAULT ((0)),
    [Approved] bit NULL DEFAULT ((0)),
    [Approved_Finance] bit NULL DEFAULT ((0)),
    [GatePassType2] int NULL DEFAULT ((0)),
    [VendID] int NULL,
    [VendNameManual] varchar(500) NULL,
    [EmpNameManual] varchar(50) NULL,
    [GatePassTypeName] varchar(50) NULL,
    CONSTRAINT [PK_MiscEntries_GateInTemp] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MiscEntries_GateInTemp_Details')
BEGIN
    CREATE TABLE [dbo].[MiscEntries_GateInTemp_Details] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [MEGO_RefID] int NULL,
    [Detail] varchar(255) NULL,
    [Unit] varchar(50) NULL,
    [Rate] real NULL,
    [Qty] real NULL,
    [ReturnType] varchar(20) NULL,
    [ReturnDT] datetime NULL,
    [QtyRcvd] real NULL,
    [RcvdDT] datetime NULL,
    [RcvdBy] varchar(50) NULL,
    [RcvdRemarks] varchar(255) NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VehicleCategories')
BEGIN
    CREATE TABLE [dbo].[VehicleCategories] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [CategoryName] varchar(50) NOT NULL,
    [SortOrder] int NOT NULL DEFAULT ((0)),
    [Active] bit NOT NULL DEFAULT ((1)),
    CONSTRAINT [PK_VehicleCategories] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'VehicleEntries')
BEGIN
    CREATE TABLE [dbo].[VehicleEntries] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [VehicleNumber] varchar(50) NOT NULL,
    [VehicleType] varchar(50) NULL,
    [DriverName] varchar(100) NULL,
    [DriverCNIC] varchar(50) NULL,
    [DriverMobile] varchar(50) NULL,
    [SupplierCompany] varchar(150) NULL,
    [Transporter] varchar(150) NULL,
    [Purpose] varchar(255) NULL,
    [CategoryId] int NULL,
    [EntryTime] datetime NOT NULL DEFAULT (getdate()),
    [ExitTime] datetime NULL,
    [VehiclePhotoBase64] varchar(MAX) NULL,
    [Status] varchar(20) NOT NULL DEFAULT ('Inside'),
    [CreatedBy] varchar(50) NULL,
    [UpdatedBy] varchar(50) NULL,
    [CreatedAt] datetime NOT NULL DEFAULT (getdate()),
    [UpdatedAt] datetime NULL,
    [Remarks] varchar(255) NULL,
    CONSTRAINT [PK_VehicleEntries] PRIMARY KEY CLUSTERED ([EntryID])
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Visitors')
BEGIN
    CREATE TABLE [dbo].[Visitors] (
    [EntryID] int IDENTITY(1,1) NOT NULL,
    [VisitorName] varchar(50) NULL,
    [CompanyName] varchar(50) NULL,
    [NICNumber] varchar(50) NULL,
    [EmpID] varchar(50) NULL,
    [DT] datetime NULL,
    [Purpose] varchar(255) NULL,
    [Remarks] varchar(255) NULL,
    [UserName] varchar(50) NULL,
    [MachineName] varchar(50) NULL,
    [DTEntry] datetime NULL DEFAULT (getdate()),
    [TimeOut] datetime NULL,
    [ConcernedPerson] varchar(50) NULL,
    [MobileNo] varchar(50) NULL,
    [CardNo] varchar(50) NULL,
    [VendID] int NULL,
    [EmpNameManual] varchar(50) NULL,
    [VendNameManual] varchar(50) NULL,
    [ConcernedPersonEmail] varchar(150) NULL,
    [ConcernedPersonWhatsApp] varchar(50) NULL,
    [NotifyByEmail] bit NOT NULL DEFAULT ((0)),
    [NotifyByWhatsApp] bit NOT NULL DEFAULT ((0)),
    [VisitCode] varchar(50) NULL,
    [QrPayload] varchar(255) NULL,
    [LastNotificationAt] datetime NULL,
    [NotificationStatus] varchar(50) NULL,
    [OutVerifiedBy] varchar(50) NULL,
    [OutVerifiedAt] datetime NULL,
    [OutVerificationInput] varchar(100) NULL
    );
END
GO

-- ------------------------------------------------------------------------------
-- 2. SCALAR FUNCTIONS
-- ------------------------------------------------------------------------------

CREATE OR ALTER FUNCTION [dbo].[GetTransactionValue] (@AccNo AS VARCHAR(50),@DTFrom DATETIME,@DTTo DATETIME)  
RETURNS INT AS
BEGIN
    DECLARE @Balance INT;
    SELECT @Balance = SUM(Debit-Credit) 
    FROM Vouchers 
    WHERE VDate BETWEEN @DTFrom AND @DTTo
      AND LEFT(AccNo, LEN(@AccNo)) = @AccNo;
    RETURN ISNULL(@Balance, 0);
END
GO

-- ------------------------------------------------------------------------------
-- 3. VIEWS DEFINITIONS (CREATE OR ALTER)
-- ------------------------------------------------------------------------------

CREATE OR ALTER VIEW [dbo].[VAccounts]
AS
SELECT  dbo.Heads.Head AS MainHead
        ,dbo.Accounts.AccNo,dbo.Accounts.AccTitle,dbo.Accounts.Active,dbo.Accounts.Balance,dbo.Accounts.ComputerName,dbo.Accounts.CreateDT
        ,dbo.Accounts.openbal,dbo.Accounts.opendate,dbo.Accounts.Parent,dbo.Accounts.SubAccOf,dbo.Accounts.Type,dbo.Accounts.UserName
        ,dbo.Accounts.BudgetAccount,dbo.Accounts.BudgetAccount_Glance
        ,mainAccounts.AccTitle AS ParentAccTitle
        ,dbo.VAccountGroupsForExpenseReport.GroupName,dbo.VAccountGroupsForExpenseReport.EntryID AS GFER_EntryID
FROM dbo.Accounts 
INNER JOIN dbo.Heads ON dbo.Accounts.Type = dbo.Heads.code 
LEFT OUTER JOIN dbo.Accounts mainAccounts ON dbo.Accounts.SubAccOf = mainAccounts.AccNo
LEFT OUTER JOIN dbo.VAccountGroupsForExpenseReport ON dbo.Accounts.AccNo = dbo.VAccountGroupsForExpenseReport.AccNo;
GO

CREATE OR ALTER VIEW [dbo].[VVisitors]
AS
SELECT
    v.EntryID,
    v.VisitorName,
    v.CompanyName,
    v.NICNumber,
    v.EmpID,
    v.DT,
    v.Purpose,
    v.Remarks,
    v.UserName,
    v.MachineName,
    v.DTEntry,
    d.DeptID AS deptid,
    d.Name AS DeptName,
    ISNULL(e.Name, v.EmpNameManual) AS Name,
    CAST(NULL AS varchar(100)) AS FName,
    CAST(NULL AS varchar(100)) AS Designation,
    CAST(CONVERT(date, v.DT) AS datetime) AS OnlyDT,
    v.TimeOut,
    v.ConcernedPerson,
    v.MobileNo,
    v.CardNo,
    v.VendID,
    CAST('' AS varchar(50)) AS VendCountry,
    ISNULL(vac.AccTitle, v.VendNameManual) AS VendName,
    v.EmpNameManual,
    v.VendNameManual,
    v.ConcernedPersonEmail,
    v.ConcernedPersonWhatsApp,
    v.NotifyByEmail,
    v.NotifyByWhatsApp,
    v.VisitCode,
    v.QrPayload,
    v.LastNotificationAt,
    v.NotificationStatus,
    v.OutVerifiedBy,
    v.OutVerifiedAt,
    v.OutVerificationInput
FROM dbo.Visitors v
LEFT JOIN dbo.Employees e ON e.empid COLLATE DATABASE_DEFAULT = v.EmpID COLLATE DATABASE_DEFAULT
LEFT JOIN dbo.Departments d ON d.deptid COLLATE DATABASE_DEFAULT = e.deptid COLLATE DATABASE_DEFAULT
LEFT JOIN dbo.Venders vv ON vv.VendID = v.VendID
LEFT JOIN dbo.Accounts vac ON vv.AccNo = vac.AccNo;
GO

CREATE OR ALTER VIEW dbo.VGateRcvdByPO
AS
SELECT PORefNo, WORef, MaterialID, SUM(ISNULL(QtyRcvd, 0) - ISNULL(QtyReturned, 0)) AS TotalGateRcvd
FROM dbo.VendRcvdDetailPO
WHERE (ISNULL(Checked, 0) = 0)
GROUP BY PORefNo, WORef, MaterialID;
GO

CREATE OR ALTER VIEW dbo.VGateRcvdByWO
AS
SELECT WORef, MaterialID, SUM(ISNULL(QtyRcvd, 0) - ISNULL(QtyReturned, 0)) AS TotalGateRcvd
FROM dbo.VendRcvdDetailPO
WHERE (ISNULL(Checked, 0) = 0)
GROUP BY WORef, MaterialID;
GO



CREATE OR ALTER VIEW [dbo].[VGatePass_Return]
AS
SELECT        dbo.GatePass_Return.EntryID, dbo.GatePass_Return.GatePassNo, dbo.GatePass_Return.DT, dbo.GatePass_Return.PersonName, dbo.GatePass_Return.VehicleNo, 
              dbo.GatePass_Return.Description, dbo.GatePass_Return.UserName, dbo.GatePass_Return.MachineName, dbo.GatePass_Return.DTEntry, 
              CAST(CONVERT(VARCHAR(50), dbo.GatePass_Return.DT, 6) AS DATETIME) AS OnlyDT, dbo.GatePass_Return.SenderName, dbo.GatePass_Return.Returnable, 
              dbo.GatePass_Return.IssdTo, dbo.GatePass_Return.GatePassType, dbo.GatePass_Return.ReturnDT, T1.TotalQty, T1.TotalQtyRcvd, 
              dbo.GatePass_Return.DeptID_From, dbo.GatePass_Return.DeptID_To, dbo.Departments.name AS DeptName_From, 
              CASE WHEN DeptID_To = '0' THEN 'Outdoor Issuance' ELSE Departments_1.name END AS DeptName_To, dbo.GatePass_Return.VendID, 
              ISNULL(vac.AccTitle, '') AS Name, 
              dbo.GatePass_Return.ApprovedBy_Name, dbo.GatePass_Return.ApprovedBy_Designation
FROM          dbo.Departments RIGHT OUTER JOIN
              dbo.GatePass_Return LEFT OUTER JOIN
              dbo.Venders ON dbo.GatePass_Return.VendID = dbo.Venders.VendID LEFT OUTER JOIN
              dbo.Accounts vac ON dbo.Venders.AccNo = vac.AccNo LEFT OUTER JOIN
              dbo.Departments AS Departments_1 ON dbo.GatePass_Return.DeptID_To = Departments_1.deptid ON 
              dbo.Departments.deptid = dbo.GatePass_Return.DeptID_From LEFT OUTER JOIN
              (SELECT MEGO_RefID, SUM(Qty) AS TotalQty, SUM(TotalQtyRcvd) AS TotalQtyRcvd
               FROM dbo.VGatePass_Return_Details
               GROUP BY MEGO_RefID) AS T1 ON dbo.GatePass_Return.EntryID = T1.MEGO_RefID;
GO


-- ------------------------------------------------------------------------------
-- 4. STORED PROCEDURES
-- ------------------------------------------------------------------------------

CREATE OR ALTER FUNCTION [dbo].[Get_FixedAssets_Adjustment] (@AssetID AS INT,@DT AS DATETIME)  
	RETURNS REAL AS
	BEGIN
		DECLARE @ReturnVal REAL
		DECLARE @Rate AS REAL

		SELECT @Rate=SUM(ISNULL(Adjustment,0)) FROM FixedAssets_Adjustment WHERE DT<=@DT AND AssetID=@AssetID GROUP BY AssetID
		SET @ReturnVal=@Rate

		RETURN @ReturnVal
	END
GO

CREATE OR ALTER PROCEDURE EmpGatePassSheet_SP @DTFrom DateTime,@DTTo DateTime
AS
	
BEGIN
	
	SELECT VEmp.EmpID,Name,Rel,FName,StartingSalary,DeptName,DeptID,Designation,Active,Tab2.TotalGPHrs FROM VEmp
		INNER JOIN (SELECT EmpID,SUM(GPHrs) AS TotalGPHrs FROM EmpGPHrs WHERE DT BETWEEN @DTFrom AND @DTTo GROUP BY EmpID) Tab2
	 ON VEmp.EmpID=Tab2.EmpID
	 ORDER BY VEmp.EmpID
END
GO

-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[Financial_Budgeting_Report_Glance] (@FinancialYear VARCHAR(50),@DTFrom AS DATETIME,@DTTo AS DATETIME)
AS
BEGIN
	-- SET NOCOUNT ON added to prevent extra result sets from
	-- interfering with SELECT statements.
	SET NOCOUNT ON;
CREATE TABLE #Accounts(AccNo VARCHAR(50),AccTitle VARCHAR(255),Proposed BIGINT,Revised BIGINT,AccType BIT)
INSERT INTO #Accounts(AccNo,AccTitle,Proposed,Revised,AccType)
	SELECT Accounts.AccNo,Accounts.AccTitle
			,ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)+ISNULL(Month_October,0)+ISNULL(Month_November,0)+ISNULL(Month_December,0)+ISNULL(Month_January,0)+ISNULL(Month_February,0)+ISNULL(Month_March,0)+ISNULL(Month_April,0)+ISNULL(Month_May,0)+ISNULL(Month_June,0) 
			,ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)+ISNULL(Month_October_R,0)+ISNULL(Month_November_R,0)+ISNULL(Month_December_R,0)+ISNULL(Month_January_R,0)+ISNULL(Month_February_R,0)+ISNULL(Month_March_R,0)+ISNULL(Month_April_R,0)+ISNULL(Month_May_R,0)+ISNULL(Month_June_R,0)
			,0
			FROM Accounts
		INNER JOIN FinancialBudgeting T1 ON Accounts.AccNo=T1.AccNo
		WHERE BudgetAccount_Glance=1
		AND T1.FinancialYear=@FinancialYear
	UNION ALL
	SELECT Accounts.AccNo,Accounts.AccTitle
			,Proposed
			,Revised
			,1
			FROM Accounts
		INNER JOIN FinancialBudgeting_Expenses T1 ON Accounts.AccNo=T1.AccNo
		WHERE BudgetAccount_Glance=1
		AND T1.FinancialYear=@FinancialYear
	UNION ALL
	SELECT Code,Head
		,SUM(ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)+ISNULL(Month_October,0)+ISNULL(Month_November,0)+ISNULL(Month_December,0)+ISNULL(Month_January,0)+ISNULL(Month_February,0)+ISNULL(Month_March,0)+ISNULL(Month_April,0)+ISNULL(Month_May,0)+ISNULL(Month_June,0))
		,SUM(ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)+ISNULL(Month_October_R,0)+ISNULL(Month_November_R,0)+ISNULL(Month_December_R,0)+ISNULL(Month_January_R,0)+ISNULL(Month_February_R,0)+ISNULL(Month_March_R,0)+ISNULL(Month_April_R,0)+ISNULL(Month_May_R,0)+ISNULL(Month_June_R,0))
		,0
		FROM Heads
		INNER JOIN FinancialBudgeting T1 ON LEFT(T1.AccNo,2)=Heads.Code
		WHERE BudgetAccount_Glance=1
		AND T1.FinancialYear=@FinancialYear
		GROUP BY Heads.Code,Heads.Head
	UNION ALL
	SELECT Code,Head
		,SUM(Proposed)
		,SUM(Revised)
		,1
		FROM Heads
		INNER JOIN FinancialBudgeting_Expenses T1 ON LEFT(T1.AccNo,2)=Heads.Code
		WHERE BudgetAccount_Glance=1
		AND T1.FinancialYear=@FinancialYear
		GROUP BY Heads.Code,Heads.Head


SELECT AccNo,#Accounts.AccTitle,Proposed,Revised
		,dbo.GetTransactionValue(AccNo,@DTFrom,@DTTo) AS Actual,AccType AS Expense
	FROM #Accounts	
	WHERE AccType=0
	
UNION ALL

SELECT AccNo,#Accounts.AccTitle,Proposed,Revised,dbo.GetTransactionValue(AccNo,@DTFrom,@DTTo) AS Actual,AccType AS Expense
	 FROM #Accounts
	WHERE AccType=1
	
END

DROP TABLE #Accounts
GO

CREATE OR ALTER PROCEDURE [dbo].[FinancialBudgeting_Expenses_Report_SP] 
	(@FinancialYear VARCHAR(50),@DTFrom AS DATETIME,@DTTo AS DATETIME,@QuarterNo AS INT,@Type AS VARCHAR(50)='0',@DateRangeWise AS BIT=0,@NoOfMonths INT=0) AS
BEGIN
	SET NOCOUNT ON;

	SET @DTFrom = CAST(@DTFrom AS DATE);
	SET @DTTo = CAST(@DTTo AS DATE);

	DECLARE @DTFrom1 AS DATETIME, @DTTo1 AS DATETIME;
	DECLARE @DTFrom2 AS DATETIME, @DTTo2 AS DATETIME;
	DECLARE @DTFrom3 AS DATETIME, @DTTo3 AS DATETIME;
	DECLARE @DTFrom4 AS DATETIME, @DTTo4 AS DATETIME;

	DECLARE @DTFrom_ToUse DATETIME, @DTTo_ToUse DATETIME;
	DECLARE @QuarterName VARCHAR(50);

	SET @DTFrom1 = @DTFrom;
	SET @DTFrom2 = DATEADD(month, 3, @DTFrom);
	SET @DTFrom3 = DATEADD(month, 6, @DTFrom);
	SET @DTFrom4 = DATEADD(month, 9, @DTFrom);

	SET @DTTo1 = DATEADD(day, -1, @DTFrom2);
	SET @DTTo2 = DATEADD(day, -1, @DTFrom3);
	SET @DTTo3 = DATEADD(day, -1, DATEADD(month, 1, @DTFrom4));
	SET @DTTo4 = @DTTo;

	IF @DateRangeWise = 1
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo;
		SET @QuarterName = LEFT(DATENAME(MONTH, @DTFrom), 3) + '-' + LEFT(DATENAME(MONTH, @DTTo), 3);
	END
	ELSE IF @QuarterNo = 1
	BEGIN
		SET @DTFrom_ToUse = @DTFrom1;
		SET @DTTo_ToUse = @DTTo1;
		SET @QuarterName = 'Jul-Sep';
	END
	ELSE IF @QuarterNo = 2
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo2;
		SET @QuarterName = 'Jul-Dec';
	END
	ELSE IF @QuarterNo = 3
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo3;
		SET @QuarterName = 'Jul-Mar';
	END
	ELSE IF @QuarterNo = 4
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo4;
		SET @QuarterName = 'Jul-Jun';
	END;

	SELECT 
		ISNULL(FinancialBudgeting_Expenses.EntryID, 0) AS EntryID,
		@FinancialYear AS FinancialYear,
		VAccounts.AccNo,
		VAccounts.AccTitle,
		ISNULL(FinancialBudgeting_Expenses.Proposed, 0) AS YearlyBudget,
		ISNULL(FinancialBudgeting_Expenses.Revised, 0) AS YearlyBudget_Revision,
		CASE WHEN @DateRangeWise = 1 THEN
			(ISNULL(FinancialBudgeting_Expenses.Proposed, 0) * @NoOfMonths) / 12
		ELSE
			CASE @QuarterNo
				WHEN 1 THEN (ISNULL(FinancialBudgeting_Expenses.Proposed, 0) * 3) / 12
				WHEN 2 THEN (ISNULL(FinancialBudgeting_Expenses.Proposed, 0) * 6) / 12
				WHEN 3 THEN (ISNULL(FinancialBudgeting_Expenses.Proposed, 0) * 9) / 12
				WHEN 4 THEN (ISNULL(FinancialBudgeting_Expenses.Proposed, 0) * 12) / 12
				ELSE 0
			END
		END AS Quarter_Budget,
		CASE WHEN @DateRangeWise = 1 THEN
			(ISNULL(FinancialBudgeting_Expenses.Revised, 0) * @NoOfMonths) / 12
		ELSE
			CASE @QuarterNo
				WHEN 1 THEN (ISNULL(FinancialBudgeting_Expenses.Revised, 0) * 3) / 12
				WHEN 2 THEN (ISNULL(FinancialBudgeting_Expenses.Revised, 0) * 6) / 12
				WHEN 3 THEN (ISNULL(FinancialBudgeting_Expenses.Revised, 0) * 9) / 12
				WHEN 4 THEN (ISNULL(FinancialBudgeting_Expenses.Revised, 0) * 12) / 12
				ELSE 0
			END
		END AS Quarter_Budget_Revision,
		ISNULL(dbo.GetTransactionValue(VAccounts.AccNo, @DTFrom_ToUse, @DTTo_ToUse), 0) AS Quarter_Actual,
		@QuarterName AS QuarterName
	FROM VAccounts
	LEFT JOIN FinancialBudgeting_Expenses ON VAccounts.AccNo = FinancialBudgeting_Expenses.AccNo AND FinancialBudgeting_Expenses.FinancialYear = @FinancialYear
	WHERE VAccounts.BudgetAccount = 1
	AND VAccounts.Active = 1
	AND (TRY_CAST(VAccounts.Type AS INT) >= 41 OR LEFT(VAccounts.AccNo, 6) = '12-001')
	AND (VAccounts.Type = @Type OR @Type = '0')
	ORDER BY VAccounts.AccNo;
END;
GO

CREATE OR ALTER PROCEDURE [dbo].[FinancialBudgeting_Expenses_SP] (@FinancialYear VARCHAR(50),@DTFrom As DateTime,@DTTo As DateTime,@Type AS VARCHAR(50)='0') AS

SET @DTFrom=Convert(varchar(8),@DTFrom,1);SET @DTTo=Convert(varchar(8),@DTTo,1)

/*DECLARE @DTFrom1 AS DATETIME,@DTTo1 AS DATETIME
DECLARE @DTFrom2 AS DATETIME,@DTTo2 AS DATETIME
DECLARE @DTFrom3 AS DATETIME,@DTTo3 AS DATETIME
DECLARE @DTFrom4 AS DATETIME,@DTTo4 AS DATETIME
DECLARE @DTFrom5 AS DATETIME,@DTTo5 AS DATETIME
DECLARE @DTFrom6 AS DATETIME,@DTTo6 AS DATETIME
DECLARE @DTFrom7 AS DATETIME,@DTTo7 AS DATETIME
DECLARE @DTFrom8 AS DATETIME,@DTTo8 AS DATETIME
DECLARE @DTFrom9 AS DATETIME,@DTTo9 AS DATETIME
DECLARE @DTFrom10 AS DATETIME,@DTTo10 AS DATETIME
DECLARE @DTFrom11 AS DATETIME,@DTTo11 AS DATETIME
DECLARE @DTFrom12 AS DATETIME,@DTTo12 AS DATETIME

SET @DTFrom1=@DTFrom;SET @DTFrom2=DateAdd(m,1,@DTFrom);SET @DTFrom3=DateAdd(m,2,@DTFrom);SET @DTFrom4=DateAdd(m,3,@DTFrom)
SET @DTFrom5=DateAdd(m,4,@DTFrom);SET @DTFrom6=DateAdd(m,5,@DTFrom);SET @DTFrom7=DateAdd(m,6,@DTFrom);SET @DTFrom8=DateAdd(m,7,@DTFrom)
SET @DTFrom9=DateAdd(m,8,@DTFrom);SET @DTFrom10=DateAdd(m,9,@DTFrom);SET @DTFrom11=DateAdd(m,10,@DTFrom);SET @DTFrom12=DateAdd(m,11,@DTFrom)

SET @DTTo1=DateAdd(d,-1,DateAdd(m,1,@DTFrom1));SET @DTTo2=DateAdd(d,-1,DateAdd(m,1,@DTFrom2));SET @DTTo3=DateAdd(d,-1,DateAdd(m,1,@DTFrom3))
SET @DTTo4=DateAdd(d,-1,DateAdd(m,1,@DTFrom4));SET @DTTo5=DateAdd(d,-1,DateAdd(m,1,@DTFrom5));SET @DTTo6=DateAdd(d,-1,DateAdd(m,1,@DTFrom6))
SET @DTTo7=DateAdd(d,-1,DateAdd(m,1,@DTFrom7));SET @DTTo8=DateAdd(d,-1,DateAdd(m,1,@DTFrom8));SET @DTTo9=DateAdd(d,-1,DateAdd(m,1,@DTFrom9))
SET @DTTo10=DateAdd(d,-1,DateAdd(m,1,@DTFrom10));SET @DTTo11=DateAdd(d,-1,DateAdd(m,1,@DTFrom11));SET @DTTo12=DateAdd(d,-1,DateAdd(m,1,@DTFrom12))*/


SELECT EntryID,FinancialBudgeting_Expenses.FinancialYear,FinancialBudgeting_Expenses.AccNo,VAccounts.AccTitle,FinancialBudgeting_Expenses.Proposed,FinancialBudgeting_Expenses.Revised 
	FROM FinancialBudgeting_Expenses
	/*LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_July FROM Vouchers WHERE VDate BETWEEN @DTFrom1 AND @DTTo1 GROUP BY AccNo) TJul ON FinancialBudgeting.AccNo=TJul.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_August FROM Vouchers WHERE VDate BETWEEN @DTFrom2 AND @DTTo2 GROUP BY AccNo) TAug ON FinancialBudgeting.AccNo=TAug.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_September FROM Vouchers WHERE VDate BETWEEN @DTFrom3 AND @DTTo3 GROUP BY AccNo) TSep ON FinancialBudgeting.AccNo=TSep.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_October FROM Vouchers WHERE VDate BETWEEN @DTFrom4 AND @DTTo4 GROUP BY AccNo) TOct ON FinancialBudgeting.AccNo=TOct.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_November FROM Vouchers WHERE VDate BETWEEN @DTFrom5 AND @DTTo5 GROUP BY AccNo) TNov ON FinancialBudgeting.AccNo=TNov.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_December FROM Vouchers WHERE VDate BETWEEN @DTFrom6 AND @DTTo6 GROUP BY AccNo) TDec ON FinancialBudgeting.AccNo=TDec.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_January FROM Vouchers WHERE VDate BETWEEN @DTFrom7 AND @DTTo7 GROUP BY AccNo) TJan ON FinancialBudgeting.AccNo=TJan.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_February FROM Vouchers WHERE VDate BETWEEN @DTFrom8 AND @DTTo8 GROUP BY AccNo) TFeb ON FinancialBudgeting.AccNo=TFeb.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_March FROM Vouchers WHERE VDate BETWEEN @DTFrom9 AND @DTTo9 GROUP BY AccNo) TMar ON FinancialBudgeting.AccNo=TMar.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_April FROM Vouchers WHERE VDate BETWEEN @DTFrom10 AND @DTTo10 GROUP BY AccNo) TApr ON FinancialBudgeting.AccNo=TApr.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_May FROM Vouchers WHERE VDate BETWEEN @DTFrom11 AND @DTTo11 GROUP BY AccNo) TMay ON FinancialBudgeting.AccNo=TMay.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_Jun FROM Vouchers WHERE VDate BETWEEN @DTFrom12 AND @DTTo12 GROUP BY AccNo) TJun ON FinancialBudgeting.AccNo=TJun.AccNo*/
	INNER JOIN VAccounts ON FinancialBudgeting_Expenses.AccNo=VAccounts.AccNo
	AND VAccounts.BudgetAccount=1
	WHERE FinancialBudgeting_Expenses.FinancialYear=@FinancialYear
	AND (VACcounts.Type=@Type OR @Type='0')
GO

CREATE OR ALTER PROCEDURE [dbo].[FinancialBudgeting_Monthwise_SP] (@FinancialYear VARCHAR(50),@DTFrom As DateTime,@DTTo As DateTime,@Type VARCHAR(50)='0') AS

SET @DTFrom=Convert(varchar(8),@DTFrom,1);SET @DTTo=Convert(varchar(8),@DTTo,1)

DECLARE @DTFrom1 AS DATETIME,@DTTo1 AS DATETIME
DECLARE @DTFrom2 AS DATETIME,@DTTo2 AS DATETIME
DECLARE @DTFrom3 AS DATETIME,@DTTo3 AS DATETIME
DECLARE @DTFrom4 AS DATETIME,@DTTo4 AS DATETIME
DECLARE @DTFrom5 AS DATETIME,@DTTo5 AS DATETIME
DECLARE @DTFrom6 AS DATETIME,@DTTo6 AS DATETIME
DECLARE @DTFrom7 AS DATETIME,@DTTo7 AS DATETIME
DECLARE @DTFrom8 AS DATETIME,@DTTo8 AS DATETIME
DECLARE @DTFrom9 AS DATETIME,@DTTo9 AS DATETIME
DECLARE @DTFrom10 AS DATETIME,@DTTo10 AS DATETIME
DECLARE @DTFrom11 AS DATETIME,@DTTo11 AS DATETIME
DECLARE @DTFrom12 AS DATETIME,@DTTo12 AS DATETIME

SET @DTFrom1=@DTFrom;SET @DTFrom2=DateAdd(m,1,@DTFrom);SET @DTFrom3=DateAdd(m,2,@DTFrom);SET @DTFrom4=DateAdd(m,3,@DTFrom)
SET @DTFrom5=DateAdd(m,4,@DTFrom);SET @DTFrom6=DateAdd(m,5,@DTFrom);SET @DTFrom7=DateAdd(m,6,@DTFrom);SET @DTFrom8=DateAdd(m,7,@DTFrom)
SET @DTFrom9=DateAdd(m,8,@DTFrom);SET @DTFrom10=DateAdd(m,9,@DTFrom);SET @DTFrom11=DateAdd(m,10,@DTFrom);SET @DTFrom12=DateAdd(m,11,@DTFrom)

SET @DTTo1=DateAdd(d,-1,DateAdd(m,1,@DTFrom1));SET @DTTo2=DateAdd(d,-1,DateAdd(m,1,@DTFrom2));SET @DTTo3=DateAdd(d,-1,DateAdd(m,1,@DTFrom3))
SET @DTTo4=DateAdd(d,-1,DateAdd(m,1,@DTFrom4));SET @DTTo5=DateAdd(d,-1,DateAdd(m,1,@DTFrom5));SET @DTTo6=DateAdd(d,-1,DateAdd(m,1,@DTFrom6))
SET @DTTo7=DateAdd(d,-1,DateAdd(m,1,@DTFrom7));SET @DTTo8=DateAdd(d,-1,DateAdd(m,1,@DTFrom8));SET @DTTo9=DateAdd(d,-1,DateAdd(m,1,@DTFrom9))
SET @DTTo10=DateAdd(d,-1,DateAdd(m,1,@DTFrom10));SET @DTTo11=DateAdd(d,-1,DateAdd(m,1,@DTFrom11));SET @DTTo12=DateAdd(d,-1,DateAdd(m,1,@DTFrom12))


SELECT EntryID,FinancialYear,FinancialBudgeting.AccNo,VAccounts.AccTitle,Month_July,Month_August,Month_September,Month_October,Month_November,Month_December,Month_January,Month_February,Month_March,Month_April,Month_May,Month_June
	,Month_July_R,Month_August_R,Month_September_R,Month_October_R,Month_November_R,Month_December_R,Month_January_R,Month_February_R,Month_March_R,Month_April_R,Month_May_R,Month_June_R
	,Month_A_July,Month_A_August,Month_A_September,Month_A_October,Month_A_November,Month_A_December,Month_A_January,Month_A_February,Month_A_March,Month_A_April,Month_A_May,Month_A_Jun FROM FinancialBudgeting
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_July FROM Vouchers WHERE VDate BETWEEN @DTFrom1 AND @DTTo1 GROUP BY AccNo) TJul ON FinancialBudgeting.AccNo=TJul.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_August FROM Vouchers WHERE VDate BETWEEN @DTFrom2 AND @DTTo2 GROUP BY AccNo) TAug ON FinancialBudgeting.AccNo=TAug.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_September FROM Vouchers WHERE VDate BETWEEN @DTFrom3 AND @DTTo3 GROUP BY AccNo) TSep ON FinancialBudgeting.AccNo=TSep.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_October FROM Vouchers WHERE VDate BETWEEN @DTFrom4 AND @DTTo4 GROUP BY AccNo) TOct ON FinancialBudgeting.AccNo=TOct.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_November FROM Vouchers WHERE VDate BETWEEN @DTFrom5 AND @DTTo5 GROUP BY AccNo) TNov ON FinancialBudgeting.AccNo=TNov.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_December FROM Vouchers WHERE VDate BETWEEN @DTFrom6 AND @DTTo6 GROUP BY AccNo) TDec ON FinancialBudgeting.AccNo=TDec.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_January FROM Vouchers WHERE VDate BETWEEN @DTFrom7 AND @DTTo7 GROUP BY AccNo) TJan ON FinancialBudgeting.AccNo=TJan.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_February FROM Vouchers WHERE VDate BETWEEN @DTFrom8 AND @DTTo8 GROUP BY AccNo) TFeb ON FinancialBudgeting.AccNo=TFeb.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_March FROM Vouchers WHERE VDate BETWEEN @DTFrom9 AND @DTTo9 GROUP BY AccNo) TMar ON FinancialBudgeting.AccNo=TMar.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_April FROM Vouchers WHERE VDate BETWEEN @DTFrom10 AND @DTTo10 GROUP BY AccNo) TApr ON FinancialBudgeting.AccNo=TApr.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_May FROM Vouchers WHERE VDate BETWEEN @DTFrom11 AND @DTTo11 GROUP BY AccNo) TMay ON FinancialBudgeting.AccNo=TMay.AccNo
	LEFT OUTER JOIN (SELECT AccNo,SUM(Debit-Credit) AS Month_A_Jun FROM Vouchers WHERE VDate BETWEEN @DTFrom12 AND @DTTo12 GROUP BY AccNo) TJun ON FinancialBudgeting.AccNo=TJun.AccNo
	INNER JOIN VAccounts ON FinancialBudgeting.AccNo=VAccounts.AccNo
	AND VAccounts.BudgetAccount=1
	WHERE FinancialYear=@FinancialYear
	AND (VAccounts.Type=@Type OR @Type='0')
GO

CREATE OR ALTER PROCEDURE [dbo].[FinancialBudgeting_Report_SP]
	(@FinancialYear VARCHAR(50),@DTFrom AS DATETIME,@DTTo AS DATETIME,
	@QuarterNo AS INT=0,@Type AS VARCHAR(50)='0',@DateRangeWise AS BIT=0,
	@Proposed INT=0,@Revised INT=0) AS
BEGIN
	SET NOCOUNT ON;

	SET @DTFrom = CAST(@DTFrom AS DATE);
	SET @DTTo = CAST(@DTTo AS DATE);

	DECLARE @DTFrom1 AS DATETIME, @DTTo1 AS DATETIME;
	DECLARE @DTFrom2 AS DATETIME, @DTTo2 AS DATETIME;
	DECLARE @DTFrom3 AS DATETIME, @DTTo3 AS DATETIME;
	DECLARE @DTFrom4 AS DATETIME, @DTTo4 AS DATETIME;

	DECLARE @DTFrom_ToUse DATETIME, @DTTo_ToUse DATETIME;
	DECLARE @QuarterName VARCHAR(50);

	SET @DTFrom1 = @DTFrom;
	SET @DTFrom2 = DATEADD(month, 3, @DTFrom);
	SET @DTFrom3 = DATEADD(month, 6, @DTFrom);
	SET @DTFrom4 = DATEADD(month, 9, @DTFrom);

	SET @DTTo1 = DATEADD(day, -1, @DTFrom2);
	SET @DTTo2 = DATEADD(day, -1, @DTFrom3);
	SET @DTTo3 = DATEADD(day, -1, DATEADD(month, 1, @DTFrom4));
	SET @DTTo4 = @DTTo;

	CREATE TABLE #AccNos(AccNo VARCHAR(50) COLLATE database_default, Proposed INT, Revised INT);

	IF @DateRangeWise = 1
	BEGIN
		DECLARE @DTTemp DATETIME;
		SET @DTTemp = @DTFrom;
		DECLARE @Months VARCHAR(1000) = '', @Months_R VARCHAR(1000) = '', @Query VARCHAR(2000);

		WHILE @DTTemp <= @DTTo
		BEGIN
			SET @Months = @Months + 'ISNULL(Month_' + DATENAME(MONTH, @DTTemp) + ',0)+';
			SET @Months_R = @Months_R + 'ISNULL(Month_' + DATENAME(MONTH, @DTTemp) + '_R,0)+';
			SET @DTTemp = DATEADD(month, 1, @DTTemp);
		END;

		IF @Months <> ''
			SET @Months = LEFT(@Months, LEN(@Months) - 1);

		IF @Months_R <> ''
			SET @Months_R = LEFT(@Months_R, LEN(@Months_R) - 1);

		IF @Months <> ''
		BEGIN
			SET @Query = 'INSERT INTO #AccNos(AccNo, Proposed) SELECT AccNo, ' + @Months + ' FROM FinancialBudgeting WHERE FinancialYear=''' + REPLACE(@FinancialYear, '''', '''''') + '''';
			EXEC(@Query);

			SET @Query = 'UPDATE T1 SET T1.Revised=' + @Months_R + ' FROM #AccNos T1 INNER JOIN FinancialBudgeting ON T1.AccNo=FinancialBudgeting.AccNo WHERE FinancialYear=''' + REPLACE(@FinancialYear, '''', '''''') + '''';
			EXEC(@Query);
		END;
	END;

	IF @DateRangeWise = 1
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo;
		SET @QuarterName = LEFT(DATENAME(MONTH, @DTFrom), 3) + '-' + LEFT(DATENAME(MONTH, @DTTo), 3);
	END
	ELSE IF @QuarterNo = 1
	BEGIN
		SET @DTFrom_ToUse = @DTFrom1;
		SET @DTTo_ToUse = @DTTo1;
		SET @QuarterName = 'Jul-Sep';
	END
	ELSE IF @QuarterNo = 2
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo2;
		SET @QuarterName = 'Jul-Dec';
	END
	ELSE IF @QuarterNo = 3
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo3;
		SET @QuarterName = 'Jul-Mar';
	END
	ELSE IF @QuarterNo = 4
	BEGIN
		SET @DTFrom_ToUse = @DTFrom;
		SET @DTTo_ToUse = @DTTo4;
		SET @QuarterName = 'Jul-Jun';
	END;

	SELECT 
		ISNULL(FinancialBudgeting.EntryID, 0) AS EntryID,
		@FinancialYear AS FinancialYear,
		VAccounts.AccNo,
		VAccounts.AccTitle,
		ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)+ISNULL(Month_October,0)+ISNULL(Month_November,0)+ISNULL(Month_December,0)+ISNULL(Month_January,0)+ISNULL(Month_February,0)+ISNULL(Month_March,0)+ISNULL(Month_April,0)+ISNULL(Month_May,0)+ISNULL(Month_June,0) AS YearlyBudget,
		ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)+ISNULL(Month_October_R,0)+ISNULL(Month_November_R,0)+ISNULL(Month_December_R,0)+ISNULL(Month_January_R,0)+ISNULL(Month_February_R,0)+ISNULL(Month_March_R,0)+ISNULL(Month_April_R,0)+ISNULL(Month_May_R,0)+ISNULL(Month_June_R,0) AS YearlyBudget_Revision,
		CASE WHEN @DateRangeWise = 1 THEN
			ISNULL(T1.Proposed, 0)
		ELSE
			CASE @QuarterNo
				WHEN 1 THEN ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)
				WHEN 2 THEN ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)+ISNULL(Month_October,0)+ISNULL(Month_November,0)+ISNULL(Month_December,0)
				WHEN 3 THEN ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)+ISNULL(Month_October,0)+ISNULL(Month_November,0)+ISNULL(Month_December,0)+ISNULL(Month_January,0)+ISNULL(Month_February,0)+ISNULL(Month_March,0)
				WHEN 4 THEN ISNULL(Month_July,0)+ISNULL(Month_August,0)+ISNULL(Month_September,0)+ISNULL(Month_October,0)+ISNULL(Month_November,0)+ISNULL(Month_December,0)+ISNULL(Month_January,0)+ISNULL(Month_February,0)+ISNULL(Month_March,0)+ISNULL(Month_April,0)+ISNULL(Month_May,0)+ISNULL(Month_June,0)
				ELSE 0
			END
		END AS Quarter_Budget,
		CASE WHEN @DateRangeWise = 1 THEN
			ISNULL(T1.Revised, 0)
		ELSE
			CASE @QuarterNo
				WHEN 1 THEN ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)
				WHEN 2 THEN ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)+ISNULL(Month_October_R,0)+ISNULL(Month_November_R,0)+ISNULL(Month_December_R,0)
				WHEN 3 THEN ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)+ISNULL(Month_October_R,0)+ISNULL(Month_November_R,0)+ISNULL(Month_December_R,0)+ISNULL(Month_January_R,0)+ISNULL(Month_February_R,0)+ISNULL(Month_March_R,0)
				WHEN 4 THEN ISNULL(Month_July_R,0)+ISNULL(Month_August_R,0)+ISNULL(Month_September_R,0)+ISNULL(Month_October_R,0)+ISNULL(Month_November_R,0)+ISNULL(Month_December_R,0)+ISNULL(Month_January_R,0)+ISNULL(Month_February_R,0)+ISNULL(Month_March_R,0)+ISNULL(Month_April_R,0)+ISNULL(Month_May_R,0)+ISNULL(Month_June_R,0)
				ELSE 0
			END
		END AS Quarter_Budget_Revision,
		ISNULL(dbo.GetTransactionValue(VAccounts.AccNo, @DTFrom_ToUse, @DTTo_ToUse), 0) AS Quarter_Actual,
		ISNULL(@QuarterName, '') AS QuarterName
	FROM VAccounts
	LEFT JOIN FinancialBudgeting ON VAccounts.AccNo = FinancialBudgeting.AccNo AND FinancialBudgeting.FinancialYear = @FinancialYear
	LEFT JOIN #AccNos T1 ON VAccounts.AccNo = T1.AccNo
	WHERE VAccounts.BudgetAccount = 1
	AND VAccounts.Active = 1
	AND VAccounts.Type IN ('31', '32', '33')
	AND (VAccounts.Type = @Type OR @Type = '0')
	ORDER BY VAccounts.AccNo;

	DROP TABLE #AccNos;
END;
GO


-- Synchronize Default Permissions for Admin and Accounts
UPDATE dbo.Users SET BudgetingMainLink = 1, FixedAssetsMainLink = 1, GateMainLink = 1 WHERE UserName IN ('Administrator', 'accounts', 'Usman');
UPDATE dbo.Users SET BudgetingMainLink = COALESCE(BudgetingMainLink, 0), FixedAssetsMainLink = COALESCE(FixedAssetsMainLink, 0), GateMainLink = COALESCE(GateMainLink, 0) WHERE BudgetingMainLink IS NULL OR FixedAssetsMainLink IS NULL OR GateMainLink IS NULL;
GO


-- =========================================================================
-- Standard Screen & Menu Options for Budgeting, Fixed Assets, and Gate Management
-- =========================================================================

-- 1. BUDGETING
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'BudHub')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('BudHub', 'Budgeting Hub', 'Budgeting', 'BudgetingHub');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'BudDashboard')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('BudDashboard', 'Budgeting Analytics & Performance', 'Budgeting', 'BudgetingDashboard');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'BudExpenseEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('BudExpenseEntry', 'Expense Budget Entry', 'Budgeting', 'BudgetExpenseEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'BudIncomeEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('BudIncomeEntry', 'Income Budget Entry', 'Budgeting', 'BudgetIncomeEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'BudIncomeRevisions')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('BudIncomeRevisions', 'Income Budget Revisions', 'Budgeting', 'BudgetIncomeRevision');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'BudReports')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('BudReports', 'Budget Reports & Variance', 'Budgeting', 'BudgetReports');

-- 2. FIXED ASSETS
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FAHub')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FAHub', 'Fixed Assets Hub', 'FixedAssets', 'FixedAssetsHub');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FAList')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FAList', 'Fixed Assets List', 'FixedAssets', 'FixedAssetsList');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FANewAsset')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FANewAsset', 'New Asset Profile / Entry', 'FixedAssets', 'FixedAssetProfile');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FARegister')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FARegister', 'Depreciation Register', 'FixedAssets', 'FixedAssetsRegister');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FAAdjustment')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FAAdjustment', 'Fixed Asset Adjustment', 'FixedAssets', 'FixedAssetAdjustment');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FAMove')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FAMove', 'Asset Relocation & Move', 'FixedAssets', 'FixedAssetMove');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FADisposal')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FADisposal', 'Asset Disposal', 'FixedAssets', 'FixedAssetDisposal');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FADashboard')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FADashboard', 'Fixed Assets Dashboard', 'FixedAssets', 'FixedAssetsDashboard');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'FAReports')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('FAReports', 'Fixed Assets Reports', 'FixedAssets', 'FixedAssetsReports');

-- 3. GATE MANAGEMENT
IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateHub')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateHub', 'Gate Management Hub', 'GateManagement', 'GateManagementHub');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateDashboard')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateDashboard', 'Gate Operations Dashboard', 'GateManagement', 'GateDashboard');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateInwardList')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateInwardList', 'Gate Inward Passes List', 'GateManagement', 'GateInList');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateInwardEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateInwardEntry', 'Gate Inward Pass Entry', 'GateManagement', 'GateInEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateInwardReceive')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateInwardReceive', 'Returnable Receiving', 'GateManagement', 'GateInReceive');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateMaterialInward')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateMaterialInward', 'Material Inward Register', 'GateManagement', 'MaterialInward');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateMaterialInwardEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateMaterialInwardEntry', 'Material Inward Entry', 'GateManagement', 'MaterialInwardEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateMaterialOutward')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateMaterialOutward', 'Material Outward Register', 'GateManagement', 'MaterialOutward');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateMaterialOutwardEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateMaterialOutwardEntry', 'Material Outward Entry', 'GateManagement', 'MaterialOutwardEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateVisitors')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateVisitors', 'Visitor Management Register', 'GateManagement', 'VisitorsList');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateVisitorEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateVisitorEntry', 'Visitor Pass Entry', 'GateManagement', 'VisitorEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateVisitorCheckout')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateVisitorCheckout', 'Visitor Gate Out Checkout', 'GateManagement', 'VisitorGateOut');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateVehicles')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateVehicles', 'Vehicle Movement Log', 'GateManagement', 'VehiclesList');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateVehicleEntry')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateVehicleEntry', 'Vehicle Entry / Exit', 'GateManagement', 'VehicleEntry');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GatePassTypes')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GatePassTypes', 'Gate Pass Types Setup', 'GateManagement', 'GatePassTypes');

IF NOT EXISTS (SELECT 1 FROM MenuOptions WHERE OptionID = 'GateReports')
    INSERT INTO MenuOptions (OptionID, OptionName, ModuleName, FormName) VALUES ('GateReports', 'Gate Security Reports', 'GateManagement', 'GateReports');
GO

-- Synchronize Default Menu Options for Accounts user (UserID where UserName = 'accounts')
INSERT INTO UserMenuOptions (UserID, OptionID)
SELECT u.UserID, mo.OptionID
FROM Users u
CROSS JOIN MenuOptions mo
WHERE u.UserName = 'accounts'
  AND mo.ModuleName IN ('Budgeting', 'FixedAssets', 'GateManagement')
  AND NOT EXISTS (
      SELECT 1 FROM UserMenuOptions umo WHERE umo.UserID = u.UserID AND umo.OptionID = mo.OptionID
  );
GO


-- ============================================================================
-- Production Item List Performance: Indexes, Optimized VRunningLots_POI, & SP_GetProductionItemList
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_POI_Remarks_LotNo' AND object_id = OBJECT_ID(N'dbo.POI_Remarks'))
    CREATE NONCLUSTERED INDEX IX_POI_Remarks_LotNo
    ON dbo.POI_Remarks (LotNo) INCLUDE (Remarks);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_POI_Remarks_OrderNo_ItemCode' AND object_id = OBJECT_ID(N'dbo.POI_Remarks'))
    CREATE NONCLUSTERED INDEX IX_POI_Remarks_OrderNo_ItemCode
    ON dbo.POI_Remarks (OrderNo, ItemCode) INCLUDE (Remarks);
GO

CREATE OR ALTER VIEW [dbo].[VRunningLots_POI]
AS
SELECT
    TUnion.StartDT,
    TUnion.LotNo,
    TUnion.ItemCode,
    TUnion.Qty,
    TUnion.Description,
    TUnion.LastProcessDays,
    TUnion.OrderNo,
    TUnion.Remarks,
    TUnion.DT,
    TUnion.ProcessID,
    TUnion.ReWorkLot,
    Items_1.GroupID,
    FCustomerOrders_1.CustCode,
    FCustomerOrders_1.Country,
    TRunning.TLRunning,
    TRunning.TLRunning AS TLRunning_Order,
    TSF.R1,
    TSF.R2,
    TPack.PackStock,
    Items_1.ItemName,
    VUnshippedOrderItemList_1.OrderNo AS UnShipped_OrderNo,
    TUnion.EntryType,
    TUnion.POIRemarks,
    TUnion.OpenPOQty,
    TUnion.VendID,
    TUnion.R1 AS RunningLots_R1,
    TLOrder.TLUnShippedQty,
    TLot_Wastage.Lot_Wastage_Qty,
    VUnshippedOrderItemList_1.Price,
    VUnshippedOrderItemList_1.PriceForCost,
    FOrderItems.Price AS FOI_Price,
    dbo.ForeignCustomers.Curr,
    TTray.TrayNo,
    TUnion.MasterPONo,
    FOrderItems.DeliveryDT AS ItemDeliveryDT,
    dbo.ProcessGroupsProcesses.Hub_Name,
    TUnion.TrayNo AS Lot_TrayNo,
    TDispatch.Qty AS DispatchQty,
    FOrderItems.OrderQty
FROM
(
    SELECT
        ISNULL(T1.StartDT, T2.StartDT) AS StartDT,
        VRL.LotNo,
        VRL.ItemCode,
        VRL.Qty,
        VRL.Description,
        DATEDIFF(day, VRL.DT, GETDATE()) AS LastProcessDays,
        VRL.OrderNo,
        '' AS Remarks,
        VRL.DT,
        VRL.ProcessID,
        VRL.ReWorkLot,
        0 AS EntryType,
        dbo.POI_Remarks.Remarks AS POIRemarks,
        0 AS OpenPOQty,
        VRL.VendID,
        CASE WHEN VRL.SNO <= VRL.PolishingItemSNo THEN 1 ELSE 0 END AS R1,
        dbo.VLotsWithMasterPONo.MasterPONo,
        QC.TrayNo
    FROM dbo.VRunningLots_Simple AS VRL WITH (NOLOCK)
    INNER JOIN dbo.Items AS I_RL ON VRL.ItemCode = I_RL.ItemID
    LEFT OUTER JOIN dbo.VendRcvdDetail_QC_Report AS QC WITH (NOLOCK) ON VRL.VRD_EntryID = QC.VRD_RefID
    LEFT OUTER JOIN dbo.POI_Remarks ON VRL.LotNo = dbo.POI_Remarks.LotNo
    LEFT OUTER JOIN dbo.VLotsWithMasterPONo ON VRL.LotNo = dbo.VLotsWithMasterPONo.LotNo
    OUTER APPLY (
        SELECT MIN(vr.DT) AS StartDT
        FROM dbo.vendRcvdDetail AS vrd
        INNER JOIN dbo.VendReceived AS vr ON vr.EntryID = vrd.RefID
        WHERE vrd.LotNo = VRL.LotNo
    ) AS T1
    OUTER APPLY (
        SELECT MIN(vi.DT) AS StartDT
        FROM dbo.VendIssdDetail AS vid
        INNER JOIN dbo.VendIssued AS vi ON vi.EntryID = vid.RefID
        WHERE vid.LotNo = VRL.LotNo
    ) AS T2

    UNION ALL

    SELECT
        u.DT,
        '' AS LotNo,
        u.CompItemCode,
        u.OrderQty - u.ShippedQty - ISNULL(T1_1.RLQty, 0) AS Qty,
        '' AS Description,
        0 AS LastProcessDays,
        u.OrderNo,
        u.Remarks,
        u.DT AS Expr1,
        0 AS ProcessID,
        0 AS ReWorkLot,
        1 AS EntryType,
        POI_Remarks_1.Remarks AS POIRemarks,
        TOpenPOs.OpenPOQty,
        0 AS VendID,
        0 AS R1,
        TOpenPOs.MasterPONo,
        '' AS TrayNo
    FROM dbo.VUnshippedOrderItemList AS u
    LEFT OUTER JOIN dbo.POI_Remarks AS POI_Remarks_1
        ON u.OrderNo = POI_Remarks_1.OrderNo
       AND u.CompItemCode = POI_Remarks_1.ItemCode
    OUTER APPLY (
        SELECT SUM(op.Qty) AS OpenPOQty, MAX(op.MasterPONo) AS MasterPONo
        FROM dbo.VItemOpenPOs AS op
        WHERE op.OrderNo = u.OrderNo
          AND op.ItemCode = u.CompItemCode
    ) AS TOpenPOs
    OUTER APPLY (
        SELECT SUM(vrl3.Qty) AS RLQty
        FROM dbo.VRunningLots_Simple AS vrl3 WITH (NOLOCK)
        WHERE vrl3.OrderNo = u.OrderNo
          AND vrl3.ItemCode = u.CompItemCode
    ) AS T1_1
) AS TUnion
INNER JOIN dbo.Items AS Items_1 ON TUnion.ItemCode = Items_1.ItemID
INNER JOIN (
    SELECT OrderNo, CompItemCode, MAX(Price) AS Price, MAX(DeliveryDT) AS DeliveryDT, SUM(Qty) AS OrderQty
    FROM dbo.FOrderItems
    GROUP BY OrderNo, CompItemCode
) AS FOrderItems ON TUnion.ItemCode = FOrderItems.CompItemCode AND TUnion.OrderNo = FOrderItems.OrderNo
LEFT OUTER JOIN dbo.FCustomerOrders AS FCustomerOrders_1 ON FCustomerOrders_1.OrderNo = TUnion.OrderNo
LEFT OUTER JOIN dbo.ForeignCustomers
    ON dbo.ForeignCustomers.CustCode = FCustomerOrders_1.CustCode
   AND dbo.ForeignCustomers.Country = FCustomerOrders_1.Country
LEFT OUTER JOIN dbo.VUnshippedOrderItemList AS VUnshippedOrderItemList_1
    ON TUnion.ItemCode = VUnshippedOrderItemList_1.CompItemCode
   AND TUnion.OrderNo = VUnshippedOrderItemList_1.OrderNo
LEFT OUTER JOIN dbo.ItemProcessGroups ON TUnion.ItemCode = dbo.ItemProcessGroups.ItemID
LEFT OUTER JOIN dbo.ProcessGroupsProcesses
    ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID
   AND TUnion.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID
OUTER APPLY (
    SELECT SUM(vrl2.Qty) AS TLRunning
    FROM dbo.VRunningLots_Simple AS vrl2 WITH (NOLOCK)
    WHERE vrl2.OrderNo = TUnion.OrderNo
      AND vrl2.ItemCode = TUnion.ItemCode
) AS TRunning
OUTER APPLY (
    SELECT
        SUM(CASE WHEN vso.R1 = 1 THEN vso.Qty - vso.IssdQty ELSE 0 END) AS R1,
        SUM(CASE WHEN vso.R1 = 0 THEN vso.Qty - vso.IssdQty ELSE 0 END) AS R2
    FROM dbo.VStockOrderOpening AS vso
    WHERE vso.Qty > vso.IssdQty
      AND vso.ItemID = TUnion.ItemCode
) AS TSF
OUTER APPLY (
    SELECT SUM(ws.NetQty) AS PackStock
    FROM dbo.VItemsWithShelfWiseStock AS ws
    WHERE ws.ItemID = TUnion.ItemCode
) AS TPack
OUTER APPLY (
    SELECT SUM(u2.OrderQty - u2.ShippedQty) AS TLUnShippedQty
    FROM dbo.VUnshippedOrderItemList AS u2
    WHERE u2.CompItemCode = Items_1.ItemID
) AS TLOrder
OUTER APPLY (
    SELECT SUM(vrd1.Wastage) AS Lot_Wastage_Qty
    FROM dbo.vendRcvdDetail AS vrd1
    WHERE TUnion.LotNo <> ''
      AND vrd1.LotNo = TUnion.LotNo
) AS TLot_Wastage
OUTER APPLY (
    SELECT TOP (1) qc2.TrayNo
    FROM dbo.VendRcvdDetail_QC_Report AS qc2 WITH (NOLOCK)
    INNER JOIN dbo.vendRcvdDetail AS vrd2 ON vrd2.EntryID = qc2.VRD_RefID
    WHERE TUnion.LotNo <> ''
      AND vrd2.LotNo = TUnion.LotNo
) AS TTray
OUTER APPLY (
    SELECT SUM(dl.InnerQty) AS Qty
    FROM dbo.VDispatchListDetail_Ex_Orderwise AS dl
    WHERE dl.OrderNo = TUnion.OrderNo
      AND dl.ItemCode = TUnion.ItemCode
) AS TDispatch
WHERE (VUnshippedOrderItemList_1.OrderNo IS NOT NULL OR TUnion.OrderNo IN ('Stock-Order', 'Stock-OrderIss'))
GO

CREATE OR ALTER PROCEDURE [dbo].[SP_GetProductionItemList]
(
    @LotNo             VARCHAR(50)  = NULL,
    @DateRangeMode     INT          = 0,
    @DtFrom            DATETIME     = NULL,
    @DtTo              DATETIME     = NULL,
    @CustCode          VARCHAR(50)  = NULL,
    @Country           VARCHAR(50)  = NULL,
    @GroupID           INT          = 0,
    @OrderNo           VARCHAR(50)  = NULL,
    @ProcessID         INT          = 0,
    @VendID            INT          = 0,
    @ItemCode          VARCHAR(50)  = NULL,
    @ShowRepairLots    BIT          = 1,
    @ShowRegularLots   BIT          = 1,
    @ShowLotsOnly      BIT          = 1,
    @ShowNotYetStarted BIT          = 1,
    @Hub               VARCHAR(100) = NULL
)
AS
BEGIN
    SET NOCOUNT ON;

    -- 1. Materialize VRunningLots_Simple ONCE per session (multi-user safe)
    SELECT
        VRL.ItemCode,
        VRL.LotNo,
        VRL.OrderNo,
        VRL.Description,
        VRL.Qty,
        VRL.ProcessID,
        VRL.VendID,
        VRL.ReWorkLot,
        VRL.PolishingItemSNo,
        VRL.SNO,
        VRL.DT,
        QC.TrayNo
    INTO #RunningLots
    FROM dbo.VRunningLots_Simple AS VRL WITH (NOLOCK)
    LEFT OUTER JOIN dbo.VendRcvdDetail_QC_Report AS QC WITH (NOLOCK) ON VRL.VRD_EntryID = QC.VRD_RefID;

    CREATE NONCLUSTERED INDEX IX_TmpRL_LotNo ON #RunningLots (LotNo);
    CREATE NONCLUSTERED INDEX IX_TmpRL_OrderItem ON #RunningLots (OrderNo, ItemCode) INCLUDE (Qty);

    SELECT OrderNo, ItemCode, SUM(Qty) AS RLQty
    INTO #RunningSums
    FROM #RunningLots
    GROUP BY OrderNo, ItemCode;

    CREATE CLUSTERED INDEX IX_TmpRS_OrderItem ON #RunningSums (OrderNo, ItemCode);

    -- 2. Materialize VUnshippedOrderItemList ONCE
    SELECT
        OrderNo,
        CompItemCode,
        DT,
        OrderQty,
        ShippedQty,
        Remarks,
        Price,
        PriceForCost
    INTO #Unshipped
    FROM dbo.VUnshippedOrderItemList WITH (NOLOCK);

    CREATE CLUSTERED INDEX IX_TmpUnsh_OrderItem ON #Unshipped (OrderNo, CompItemCode);

    SELECT CompItemCode, SUM(OrderQty - ShippedQty) AS TLUnShippedQty
    INTO #UnshippedByItem
    FROM #Unshipped
    GROUP BY CompItemCode;

    CREATE CLUSTERED INDEX IX_TmpUnshItem ON #UnshippedByItem (CompItemCode);

    -- 3. Materialize small lookup/aggregation views ONCE instead of per-row OUTER APPLY
    SELECT OrderNo, ItemCode, SUM(Qty) AS OpenPOQty, MAX(MasterPONo) AS MasterPONo
    INTO #OpenPOs
    FROM dbo.VItemOpenPOs WITH (NOLOCK)
    GROUP BY OrderNo, ItemCode;

    CREATE CLUSTERED INDEX IX_TmpOpenPOs ON #OpenPOs (OrderNo, ItemCode);

    SELECT OrderNo, ItemCode, SUM(InnerQty) AS Qty
    INTO #Dispatch
    FROM dbo.VDispatchListDetail_Ex_Orderwise WITH (NOLOCK)
    GROUP BY OrderNo, ItemCode;

    CREATE CLUSTERED INDEX IX_TmpDispatch ON #Dispatch (OrderNo, ItemCode);

    SELECT
        ItemID,
        SUM(CASE WHEN R1 = 1 THEN Qty - IssdQty ELSE 0 END) AS R1,
        SUM(CASE WHEN R1 = 0 THEN Qty - IssdQty ELSE 0 END) AS R2
    INTO #SF
    FROM dbo.VStockOrderOpening WITH (NOLOCK)
    WHERE Qty > IssdQty
    GROUP BY ItemID;

    CREATE CLUSTERED INDEX IX_TmpSF ON #SF (ItemID);

    SELECT ItemID, SUM(NetQty) AS PackStock
    INTO #PackStock
    FROM dbo.VItemsWithShelfWiseStock WITH (NOLOCK)
    GROUP BY ItemID;

    CREATE CLUSTERED INDEX IX_TmpPackStock ON #PackStock (ItemID);

    -- 4. Compute lot-level dates, wastage, and tray ONLY for active running lots
    SELECT DISTINCT LotNo INTO #ActiveLotNos FROM #RunningLots WHERE LotNo <> '';
    CREATE CLUSTERED INDEX IX_TmpActiveLots ON #ActiveLotNos (LotNo);

    SELECT vrd.LotNo, MIN(vr.DT) AS StartDT
    INTO #LotStartRcvd
    FROM dbo.vendRcvdDetail AS vrd WITH (NOLOCK)
    INNER JOIN #ActiveLotNos AS al ON vrd.LotNo = al.LotNo
    INNER JOIN dbo.VendReceived AS vr WITH (NOLOCK) ON vr.EntryID = vrd.RefID
    GROUP BY vrd.LotNo;

    CREATE CLUSTERED INDEX IX_TmpLotRcvd ON #LotStartRcvd (LotNo);

    SELECT vid.LotNo, MIN(vi.DT) AS StartDT
    INTO #LotStartIssd
    FROM dbo.VendIssdDetail AS vid WITH (NOLOCK)
    INNER JOIN #ActiveLotNos AS al ON vid.LotNo = al.LotNo
    INNER JOIN dbo.VendIssued AS vi WITH (NOLOCK) ON vi.EntryID = vid.RefID
    GROUP BY vid.LotNo;

    CREATE CLUSTERED INDEX IX_TmpLotIssd ON #LotStartIssd (LotNo);

    SELECT vrd.LotNo, SUM(vrd.Wastage) AS Lot_Wastage_Qty
    INTO #LotWastage
    FROM dbo.vendRcvdDetail AS vrd WITH (NOLOCK)
    INNER JOIN #ActiveLotNos AS al ON vrd.LotNo = al.LotNo
    GROUP BY vrd.LotNo;

    CREATE CLUSTERED INDEX IX_TmpLotWastage ON #LotWastage (LotNo);

    SELECT vrd.LotNo, MAX(qc.TrayNo) AS TrayNo
    INTO #LotTray
    FROM dbo.VendRcvdDetail_QC_Report AS qc WITH (NOLOCK)
    INNER JOIN dbo.vendRcvdDetail AS vrd WITH (NOLOCK) ON vrd.EntryID = qc.VRD_RefID
    INNER JOIN #ActiveLotNos AS al ON vrd.LotNo = al.LotNo
    GROUP BY vrd.LotNo;

    CREATE CLUSTERED INDEX IX_TmpLotTray ON #LotTray (LotNo);

    -- 5. Combine running lots and not-yet-started items, applying filters
    ;WITH BaseRows AS (
        SELECT
            ISNULL(lsr.StartDT, lsi.StartDT) AS StartDT,
            RL.LotNo,
            RL.ItemCode,
            RL.Qty,
            RL.Description,
            DATEDIFF(day, RL.DT, GETDATE()) AS LastProcessDays,
            RL.OrderNo,
            CAST('' AS varchar(255)) AS Remarks,
            RL.DT,
            RL.ProcessID,
            RL.ReWorkLot,
            0 AS EntryType,
            pr.Remarks AS POIRemarks,
            0 AS OpenPOQty,
            RL.VendID,
            CASE WHEN RL.SNO <= RL.PolishingItemSNo THEN 1 ELSE 0 END AS R1,
            mpo.MasterPONo,
            RL.TrayNo
        FROM #RunningLots AS RL
        LEFT OUTER JOIN dbo.POI_Remarks AS pr WITH (NOLOCK) ON RL.LotNo = pr.LotNo
        LEFT OUTER JOIN dbo.VLotsWithMasterPONo AS mpo WITH (NOLOCK) ON RL.LotNo = mpo.LotNo
        LEFT OUTER JOIN #LotStartRcvd AS lsr ON RL.LotNo = lsr.LotNo
        LEFT OUTER JOIN #LotStartIssd AS lsi ON RL.LotNo = lsi.LotNo

        UNION ALL

        SELECT
            u.DT AS StartDT,
            '' AS LotNo,
            u.CompItemCode AS ItemCode,
            u.OrderQty - u.ShippedQty - ISNULL(rs.RLQty, 0) AS Qty,
            '' AS Description,
            0 AS LastProcessDays,
            u.OrderNo,
            u.Remarks,
            u.DT,
            0 AS ProcessID,
            CAST(0 AS bit) AS ReWorkLot,
            1 AS EntryType,
            pr1.Remarks AS POIRemarks,
            ISNULL(opo.OpenPOQty, 0) AS OpenPOQty,
            0 AS VendID,
            0 AS R1,
            opo.MasterPONo,
            '' AS TrayNo
        FROM #Unshipped AS u
        LEFT OUTER JOIN dbo.POI_Remarks AS pr1 WITH (NOLOCK)
            ON u.OrderNo = pr1.OrderNo
           AND u.CompItemCode = pr1.ItemCode
        LEFT OUTER JOIN #RunningSums AS rs
            ON u.OrderNo = rs.OrderNo
           AND u.CompItemCode = rs.ItemCode
        LEFT OUTER JOIN #OpenPOs AS opo
            ON u.OrderNo = opo.OrderNo
           AND u.CompItemCode = opo.ItemCode
    )
    SELECT
        b.StartDT,
        b.LotNo,
        b.ItemCode,
        b.Qty,
        b.Description,
        b.LastProcessDays,
        b.OrderNo,
        b.Remarks,
        b.DT,
        b.ProcessID,
        b.ReWorkLot,
        i.GroupID,
        fco.CustCode,
        fco.Country,
        ISNULL(rs2.RLQty, 0) AS TLRunning,
        ISNULL(rs2.RLQty, 0) AS TLRunning_Order,
        tsf.R1,
        tsf.R2,
        tp.PackStock,
        i.ItemName,
        u1.OrderNo AS UnShipped_OrderNo,
        b.EntryType,
        b.POIRemarks,
        b.OpenPOQty,
        b.VendID,
        b.R1 AS RunningLots_R1,
        ISNULL(ubi.TLUnShippedQty, 0) AS TLUnShippedQty,
        lw.Lot_Wastage_Qty,
        u1.Price,
        u1.PriceForCost,
        foi.Price AS FOI_Price,
        fc.Curr,
        lt.TrayNo,
        b.MasterPONo,
        foi.DeliveryDT AS ItemDeliveryDT,
        pgp.Hub_Name,
        b.TrayNo AS Lot_TrayNo,
        ISNULL(td.Qty, 0) AS DispatchQty,
        foi.OrderQty
    FROM BaseRows AS b
    INNER JOIN dbo.Items AS i WITH (NOLOCK) ON b.ItemCode = i.ItemID
    INNER JOIN (
        SELECT OrderNo, CompItemCode, MAX(Price) AS Price, MAX(DeliveryDT) AS DeliveryDT, SUM(Qty) AS OrderQty
        FROM dbo.FOrderItems WITH (NOLOCK)
        GROUP BY OrderNo, CompItemCode
    ) AS foi ON b.ItemCode = foi.CompItemCode AND b.OrderNo = foi.OrderNo
    LEFT OUTER JOIN dbo.FCustomerOrders AS fco WITH (NOLOCK) ON fco.OrderNo = b.OrderNo
    LEFT OUTER JOIN dbo.ForeignCustomers AS fc WITH (NOLOCK) ON fc.CustCode = fco.CustCode AND fc.Country = fco.Country
    LEFT OUTER JOIN #Unshipped AS u1 ON b.ItemCode = u1.CompItemCode AND b.OrderNo = u1.OrderNo
    LEFT OUTER JOIN #RunningSums AS rs2 ON b.OrderNo = rs2.OrderNo AND b.ItemCode = rs2.ItemCode
    LEFT OUTER JOIN #UnshippedByItem AS ubi ON i.ItemID = ubi.CompItemCode
    LEFT OUTER JOIN dbo.ItemProcessGroups AS ipg WITH (NOLOCK) ON b.ItemCode = ipg.ItemID
    LEFT OUTER JOIN dbo.ProcessGroupsProcesses AS pgp WITH (NOLOCK)
        ON ipg.PG_RefID = pgp.Group_RefID
       AND b.ProcessID = pgp.Process_RefID
    LEFT OUTER JOIN #Dispatch AS td ON b.OrderNo = td.OrderNo AND b.ItemCode = td.ItemCode
    LEFT OUTER JOIN #SF AS tsf ON b.ItemCode = tsf.ItemID
    LEFT OUTER JOIN #PackStock AS tp ON b.ItemCode = tp.ItemID
    LEFT OUTER JOIN #LotWastage AS lw ON b.LotNo = lw.LotNo
    LEFT OUTER JOIN #LotTray AS lt ON b.LotNo = lt.LotNo
    WHERE (u1.OrderNo IS NOT NULL OR b.OrderNo IN ('Stock-Order', 'Stock-OrderIss'))
      AND (
          (NULLIF(LTRIM(RTRIM(@LotNo)), '') IS NOT NULL AND b.LotNo = LTRIM(RTRIM(@LotNo)))
          OR (
              NULLIF(LTRIM(RTRIM(@LotNo)), '') IS NULL
              AND b.Qty > 0
              AND (@DateRangeMode = 0 OR (b.DT >= @DtFrom AND b.DT <= @DtTo))
              AND (NULLIF(@CustCode, '0') IS NULL OR fco.CustCode = @CustCode)
              AND (NULLIF(@Country, '0') IS NULL OR fco.Country = @Country)
              AND (ISNULL(@GroupID, 0) = 0 OR i.GroupID = @GroupID)
              AND (NULLIF(@OrderNo, '0') IS NULL OR b.OrderNo = @OrderNo)
              AND (ISNULL(@ProcessID, 0) = 0 OR b.ProcessID = @ProcessID)
              AND (ISNULL(@VendID, 0) = 0 OR b.VendID = @VendID)
              AND (NULLIF(@ItemCode, '0') IS NULL OR b.ItemCode = @ItemCode)
              AND (@ShowRepairLots = 1 OR b.ReWorkLot = 0)
              AND (@ShowRegularLots = 1 OR b.ReWorkLot = 1)
              AND (NULLIF(@Hub, '0') IS NULL OR pgp.Hub_Name = @Hub)
              AND (
                  (@ShowLotsOnly = 1 AND @ShowNotYetStarted = 1 AND ((b.EntryType <> 0 AND ISNULL(td.Qty, 0) < foi.OrderQty) OR b.EntryType <> 1))
                  OR (
                      NOT (@ShowLotsOnly = 1 AND @ShowNotYetStarted = 1)
                      AND (@ShowLotsOnly = 1 OR (b.EntryType <> 0 AND ISNULL(td.Qty, 0) < foi.OrderQty))
                      AND (@ShowNotYetStarted = 1 OR b.EntryType <> 1)
                  )
              )
          )
      )
    ORDER BY b.StartDT DESC;
END
GO


-- ============================================================================
-- Items Table: MasterCartonTotalPcs and TipCap columns
-- ============================================================================
IF NOT EXISTS (
    SELECT 1 FROM sys.columns 
    WHERE object_id = OBJECT_ID('Items') AND name = 'MasterCartonTotalPcs'
)
BEGIN
    ALTER TABLE Items ADD MasterCartonTotalPcs INT NULL;
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.columns 
    WHERE object_id = OBJECT_ID('Items') AND name = 'TipCap'
)
BEGIN
    ALTER TABLE Items ADD TipCap VARCHAR(1000) NULL;
END
GO

-- ============================================================================
-- Gate Management: Courier_Issuance Table
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'Courier_Issuance')
BEGIN
    CREATE TABLE dbo.Courier_Issuance (
        EntryID int IDENTITY(1,1) NOT NULL CONSTRAINT PK_Courier_Issuance PRIMARY KEY,
        DT datetime NULL,
        TrackingNo varchar(50) NULL,
        Description varchar(255) NULL,
        VendorName varchar(50) NULL,
        VendorAddress varchar(255) NULL,
        IssuedBy varchar(50) NULL,
        ConcernedPerson varchar(50) NULL,
        ReceivedBy varchar(50) NULL,
        Self bit NULL CONSTRAINT DF_Courier_Issuance_Self DEFAULT ((1)),
        Paid bit NULL CONSTRAINT DF_Courier_Issuance_Paid DEFAULT ((0)),
        VendID varchar(50) NULL,
        Weight varchar(50) NULL,
        Dimension varchar(50) NULL,
        CourierStatus bit NULL CONSTRAINT DF_Courier_Issuance_CourierStatus DEFAULT ((0)),
        MachineName varchar(50) NULL,
        UserName varchar(50) NULL,
        Parcel_Qty real NULL,
        Vehicle_No varchar(50) NULL
    );
END
GO

IF EXISTS (
    SELECT 1 FROM sys.columns c
    JOIN sys.types t ON c.user_type_id = t.user_type_id
    WHERE c.object_id = OBJECT_ID('Courier_Issuance')
      AND c.name = 'VendID'
      AND t.name <> 'varchar'
)
BEGIN
    ALTER TABLE dbo.Courier_Issuance ALTER COLUMN VendID varchar(50) NULL;
END
GO


-- ============================================================================
-- Gate Management: MiscEntries_GateOut & MiscEntries_GateOut_Details & VMiscEntries_GateOut
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MiscEntries_GateOut')
BEGIN
    CREATE TABLE dbo.MiscEntries_GateOut (
        EntryID int IDENTITY(1,1) NOT NULL CONSTRAINT PK_MiscEntries_GateOut PRIMARY KEY,
        GatePassNo varchar(50) NULL,
        DT datetime NULL,
        Detail varchar(255) NULL,
        Unit varchar(50) NULL,
        Packing varchar(50) NULL,
        PersonName varchar(255) NULL,
        VehicleNo varchar(50) NULL,
        Description varchar(255) NULL,
        Qty int NULL,
        UserName varchar(50) NULL,
        MachineName varchar(50) NULL,
        DTEntry datetime NULL,
        EmpID varchar(50) NULL,
        GatePassType int NULL,
        DeptID varchar(50) NULL,
        Approved_HOD bit NULL CONSTRAINT DF_MiscEntries_GateOut_Approved_HOD DEFAULT (0),
        Approved bit NULL CONSTRAINT DF_MiscEntries_GateOut_Approved DEFAULT (0),
        Approved_Finance bit NULL CONSTRAINT DF_MiscEntries_GateOut_Approved_Finance DEFAULT (0),
        VendID int NULL,
        VendNameManual varchar(50) NULL,
        VM_AccNo varchar(50) NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'EmpID')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD EmpID varchar(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'GatePassType')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD GatePassType int NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'DeptID')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD DeptID varchar(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'Approved_HOD')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD Approved_HOD bit NULL CONSTRAINT DF_MiscEntries_GateOut_Approved_HOD DEFAULT (0);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'Approved')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD Approved bit NULL CONSTRAINT DF_MiscEntries_GateOut_Approved DEFAULT (0);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'Approved_Finance')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD Approved_Finance bit NULL CONSTRAINT DF_MiscEntries_GateOut_Approved_Finance DEFAULT (0);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'VendID')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD VendID int NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'VendNameManual')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD VendNameManual varchar(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut') AND name = 'VM_AccNo')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut ADD VM_AccNo varchar(50) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'MiscEntries_GateOut_Details')
BEGIN
    CREATE TABLE dbo.MiscEntries_GateOut_Details (
        EntryID int IDENTITY(1,1) NOT NULL CONSTRAINT PK_MiscEntries_GateOut_Details PRIMARY KEY,
        MEGO_RefID int NULL,
        Detail varchar(255) NULL,
        Unit varchar(50) NULL,
        Packing varchar(255) NULL,
        Qty real NULL,
        Rate real NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateOut_Details') AND name = 'Rate')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut_Details ADD Rate real NULL;
END
GO

IF EXISTS (
    SELECT 1 FROM sys.columns c
    JOIN sys.types t ON c.user_type_id = t.user_type_id
    WHERE c.object_id = OBJECT_ID('dbo.MiscEntries_GateOut_Details')
      AND c.name = 'Qty'
      AND t.name <> 'real'
)
BEGIN
    ALTER TABLE dbo.MiscEntries_GateOut_Details ALTER COLUMN Qty real NULL;
END
GO

CREATE OR ALTER VIEW dbo.VMiscEntries_GateOut
AS
SELECT 
    m.EntryID, 
    m.GatePassNo, 
    m.DT, 
    m.PersonName, 
    m.VehicleNo, 
    m.Description, 
    m.UserName, 
    m.MachineName, 
    m.DTEntry, 
    CAST(CONVERT(VARCHAR(50), m.DT, 6) AS DATETIME) AS OnlyDT, 
    m.EmpID, 
    m.GatePassType, 
    m.DeptID, 
    m.VendID, 
    vm.AccTitle AS Name, 
    m.VendNameManual,
    m.VM_AccNo,
    ISNULL(m.Approved_HOD, 0) AS Approved_HOD,
    ISNULL(m.Approved, 0) AS Approved,
    ISNULL(m.Approved_Finance, 0) AS Approved_Finance
FROM dbo.MiscEntries_GateOut m
LEFT OUTER JOIN dbo.VVendersAndMakers vm ON m.VM_AccNo = vm.AccNo;
GO

-- ============================================================================
-- Gate Management: GatePass_Return & VGatePass_Return (Returnable Gate Pass)
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.GatePass_Return') AND name = 'VM_AccNo')
BEGIN
    ALTER TABLE dbo.GatePass_Return ADD VM_AccNo varchar(50) NULL;
END
GO

CREATE OR ALTER VIEW [dbo].[VGatePass_Return]
AS
SELECT        dbo.GatePass_Return.EntryID, dbo.GatePass_Return.GatePassNo, dbo.GatePass_Return.DT, dbo.GatePass_Return.PersonName, dbo.GatePass_Return.VehicleNo, 
              dbo.GatePass_Return.Description, dbo.GatePass_Return.UserName, dbo.GatePass_Return.MachineName, dbo.GatePass_Return.DTEntry, 
              CAST(CONVERT(VARCHAR(50), dbo.GatePass_Return.DT, 6) AS DATETIME) AS OnlyDT, dbo.GatePass_Return.SenderName, dbo.GatePass_Return.Returnable, 
              dbo.GatePass_Return.IssdTo, dbo.GatePass_Return.GatePassType, dbo.GatePass_Return.ReturnDT, T1.TotalQty, T1.TotalQtyRcvd, 
              dbo.GatePass_Return.DeptID_From, dbo.GatePass_Return.DeptID_To, dbo.Departments.name AS DeptName_From, 
              CASE WHEN DeptID_To = '0' THEN 'Outdoor Issuance' ELSE Departments_1.name END AS DeptName_To, dbo.GatePass_Return.VendID, 
              dbo.VVendersAndMakers.AccTitle AS Name, 
              dbo.GatePass_Return.ApprovedBy_Name, dbo.GatePass_Return.ApprovedBy_Designation,
              dbo.GatePass_Return.VM_AccNo
FROM          dbo.Departments RIGHT OUTER JOIN
              dbo.GatePass_Return LEFT OUTER JOIN
              dbo.VVendersAndMakers ON dbo.GatePass_Return.VM_AccNo = dbo.VVendersAndMakers.AccNo LEFT OUTER JOIN
              dbo.Departments AS Departments_1 ON dbo.GatePass_Return.DeptID_To = Departments_1.deptid ON 
              dbo.Departments.deptid = dbo.GatePass_Return.DeptID_From LEFT OUTER JOIN
              (SELECT MEGO_RefID, SUM(Qty) AS TotalQty, SUM(TotalQtyRcvd) AS TotalQtyRcvd
               FROM dbo.VGatePass_Return_Details
               GROUP BY MEGO_RefID) AS T1 ON dbo.GatePass_Return.EntryID = T1.MEGO_RefID;
GO


-- ============================================================================
-- Gate Management: MiscEntries_GateInTemp & VMiscEntries_GateInTemp (Gate In)
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.MiscEntries_GateInTemp') AND name = 'VM_AccNo')
BEGIN
    ALTER TABLE dbo.MiscEntries_GateInTemp ADD VM_AccNo varchar(50) NULL;
END
GO

CREATE OR ALTER VIEW [dbo].[VMiscEntries_GateInTemp]
AS
SELECT 
    m.EntryID, 
    m.GatePassNo, 
    m.DT, 
    m.PersonName, 
    m.VehicleNo, 
    m.Description, 
    m.UserName, 
    m.MachineName, 
    m.DTEntry, 
    CAST(CONVERT(VARCHAR(50), m.DT, 6) AS DATETIME) AS OnlyDT, 
    m.EmpID, 
    emp.Name AS EmpName,
    m.GatePassType, 
    m.GatePassType2,
    m.DeptID, 
    d.name AS DeptName, 
    m.VendID, 
    vm.AccTitle AS Name, 
    m.VendNameManual,
    m.VM_AccNo,
    ISNULL(m.Approved_HOD, 0) AS Approved_HOD,
    ISNULL(m.Approved, 0) AS Approved,
    ISNULL(m.Approved_Finance, 0) AS Approved_Finance
FROM dbo.MiscEntries_GateInTemp m
LEFT OUTER JOIN dbo.Departments d ON m.DeptID = d.deptid
LEFT OUTER JOIN dbo.Employees emp ON m.EmpID = emp.EmpID
LEFT OUTER JOIN dbo.VVendersAndMakers vm ON m.VM_AccNo = vm.AccNo;
GO

-- ============================================================================
-- Gate Management: Screen & Menu Options Synchronization
-- ============================================================================
DELETE FROM dbo.UserMenuOptions 
WHERE OptionID IN (
    'GateMaterialInward', 'GateMaterialInwardEntry', 
    'GateMaterialOutward', 'GateMaterialOutwardEntry',
    'GateInwardList', 'GateInwardEntry', 'GateInwardReceive'
);

DELETE FROM dbo.MenuOptions 
WHERE OptionID IN (
    'GateMaterialInward', 'GateMaterialInwardEntry', 
    'GateMaterialOutward', 'GateMaterialOutwardEntry',
    'GateInwardList', 'GateInwardEntry', 'GateInwardReceive'
);

MERGE dbo.MenuOptions AS target
USING (VALUES
    ('GateHub', 'Gate Management Hub', 'GateManagement', 'GateManagementHub'),
    ('GateDashboard', 'Gate Operations Dashboard', 'GateManagement', 'GateDashboard'),
    ('GateIn', 'Gate In (Inward Register)', 'GateManagement', 'GateInList'),
    ('GateInEntry', 'Gate In Pass Entry', 'GateManagement', 'GateInEntry'),
    ('GatePassPermanent', 'Gate Pass Permanent (Outward)', 'GateManagement', 'GatePassPermanentList'),
    ('GatePassPermanentEntry', 'Permanent Gate Pass Entry', 'GateManagement', 'GatePassPermanentEntry'),
    ('GatePassReturnable', 'Gate pass Returnable', 'GateManagement', 'GatePassReturnableList'),
    ('GatePassReturnableEntry', 'Returnable Gate Pass Entry', 'GateManagement', 'GatePassReturnableEntry'),
    ('CourierIssuance', 'Courier Issuance', 'GateManagement', 'CourierIssuanceList'),
    ('CourierIssuanceEntry', 'New Courier Pass', 'GateManagement', 'CourierIssuanceEntry'),
    ('GateVisitors', 'Visitor Management Register', 'GateManagement', 'VisitorList'),
    ('GateVisitorEntry', 'Visitor Pass Entry', 'GateManagement', 'VisitorEntry'),
    ('GateVisitorCheckout', 'Visitor Gate Out Checkout', 'GateManagement', 'VisitorGateOut'),
    ('GateVehicles', 'Vehicle Movement Log', 'GateManagement', 'VehicleList'),
    ('GateVehicleEntry', 'Vehicle Entry / Exit', 'GateManagement', 'VehicleEntry'),
    ('GatePassTypes', 'Gate Pass Types Setup', 'GateManagement', 'GatePassTypes'),
    ('GateReports', 'Gate Security Reports', 'GateManagement', 'GateReports')
) AS source (OptionID, OptionName, ModuleName, FormName)
ON target.OptionID = source.OptionID
WHEN MATCHED THEN
    UPDATE SET 
        target.OptionName = source.OptionName,
        target.ModuleName = source.ModuleName,
        target.FormName = source.FormName
WHEN NOT MATCHED THEN
    INSERT (OptionID, OptionName, ModuleName, FormName)
    VALUES (source.OptionID, source.OptionName, source.ModuleName, source.FormName);

INSERT INTO dbo.UserMenuOptions (UserID, OptionID)
SELECT DISTINCT u.UserID, mo.OptionID
FROM dbo.Users u
CROSS JOIN dbo.MenuOptions mo
WHERE mo.ModuleName = 'GateManagement'
  AND (
      u.UserName = 'Administrator'
      OR ISNULL(u.GateMainLink, 0) = 1
      OR ISNULL(u.UserManagement, 0) = 1
      OR EXISTS (
          SELECT 1 FROM dbo.UserMenuOptions umo2 
          INNER JOIN dbo.MenuOptions mo2 ON umo2.OptionID = mo2.OptionID
          WHERE umo2.UserID = u.UserID AND mo2.ModuleName = 'GateManagement'
      )
  )
  AND NOT EXISTS (
      SELECT 1 FROM dbo.UserMenuOptions existing 
      WHERE existing.UserID = u.UserID AND existing.OptionID = mo.OptionID
  );
GO


-- -------------------------------------------------------------------------------------------------
-- Ensure CustCode normalization ('Stock') in RcvItemsSimple & IssItemsSimple
-- and enhance VItemsWithShelfWiseStock_Customerwise for unified Stock lookups
-- -------------------------------------------------------------------------------------------------
IF EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'RcvItemsSimple' AND COLUMN_NAME = 'CustCode')
BEGIN
    UPDATE RcvItemsSimple 
    SET CustCode = 'Stock' 
    WHERE CustCode IS NULL OR LTRIM(RTRIM(CustCode)) = '' OR CustCode = '0';
END
GO

IF EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'IssItemsSimple' AND COLUMN_NAME = 'CustCode')
BEGIN
    UPDATE IssItemsSimple 
    SET CustCode = 'Stock' 
    WHERE CustCode IS NULL OR LTRIM(RTRIM(CustCode)) = '' OR CustCode = '0';
END
GO

CREATE OR ALTER VIEW [dbo].[VItemsWithShelfWiseStock_Customerwise]
AS
SELECT 
    dbo.VStoreShelfs.StoreName, 
    dbo.VStoreShelfs.RackNo, 
    dbo.VStoreShelfs.ShelfNo, 
    T1.ItemID, 
    T1.RcvdQty - ISNULL(T1.IssdQty, 0) AS NetQty, 
    T1.Shelf_RefID, 
    T2.Remarks, 
    dbo.VStoreShelfs.Store_RefID, 
    T1.CustCode
FROM dbo.VStoreShelfs 
INNER JOIN (
    SELECT ItemID, Shelf_RefID, CustCode, SUM(RcvdQty) AS RcvdQty, SUM(IssdQty) AS IssdQty
    FROM (
        SELECT dbo.RcvItemsSimpleDetail.ItemID, 
               COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(dbo.RcvItemsSimple.CustCode)), ''), '0'), 'Stock') AS CustCode, 
               dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID, 
               SUM(dbo.RcvItemsSimpleDetail_Placement.RcvdQty) AS RcvdQty, 
               0 AS IssdQty
        FROM dbo.RcvItemsSimpleDetail_Placement 
        INNER JOIN dbo.RcvItemsSimpleDetail ON dbo.RcvItemsSimpleDetail_Placement.RISD_RefID = dbo.RcvItemsSimpleDetail.EntryID 
        INNER JOIN dbo.RcvItemsSimple ON dbo.RcvItemsSimple.RcvNo = dbo.RcvItemsSimpleDetail.RcvNo
        GROUP BY dbo.RcvItemsSimpleDetail.ItemID, 
                 COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(dbo.RcvItemsSimple.CustCode)), ''), '0'), 'Stock'), 
                 dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID

        UNION ALL

        SELECT dbo.IssItemsSimpleDetail.ItemID, 
               COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(dbo.IssItemsSimple.CustCode)), ''), '0'), 'Stock') AS CustCode, 
               dbo.IssItemsSimpleDetail_More.Shelf_RefID, 
               0 AS RcvdQty, 
               SUM(dbo.IssItemsSimpleDetail_More.IssdQty) AS IssdQty
        FROM dbo.IssItemsSimpleDetail 
        INNER JOIN dbo.IssItemsSimpleDetail_More ON dbo.IssItemsSimpleDetail.EntryID = dbo.IssItemsSimpleDetail_More.IISD_RefID 
        INNER JOIN dbo.IssItemsSimple ON dbo.IssItemsSimple.IssNo = dbo.IssItemsSimpleDetail.IssNo
        GROUP BY dbo.IssItemsSimpleDetail.ItemID, 
                 COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(dbo.IssItemsSimple.CustCode)), ''), '0'), 'Stock'), 
                 dbo.IssItemsSimpleDetail_More.Shelf_RefID
    ) AS TInner1
    GROUP BY ItemID, CustCode, Shelf_RefID
) AS T1 ON dbo.VStoreShelfs.EntryID = T1.Shelf_RefID 
LEFT OUTER JOIN (
    SELECT dbo.VRcvitemsSimpleDetail_Placement.ItemID, 
           COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(dbo.VRcvitemsSimpleDetail_Placement.CustCode)), ''), '0'), 'Stock') AS CustCode, 
           dbo.VRcvitemsSimpleDetail_Placement.Shelf_RefID, 
           dbo.VRcvitemsSimpleDetail_Placement.Remarks
    FROM dbo.VRcvitemsSimpleDetail_Placement 
    INNER JOIN (
        SELECT ItemID, 
               COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(CustCode)), ''), '0'), 'Stock') AS CustCode, 
               Shelf_RefID, 
               MAX(EntryID) AS MaxEntryID
        FROM dbo.VRcvitemsSimpleDetail_Placement
        GROUP BY ItemID, 
                 COALESCE(NULLIF(NULLIF(LTRIM(RTRIM(CustCode)), ''), '0'), 'Stock'), 
                 Shelf_RefID
    ) AS TMax ON dbo.VRcvitemsSimpleDetail_Placement.EntryID = TMax.MaxEntryID
) AS T2 ON T1.CustCode = T2.CustCode AND T1.ItemID = T2.ItemID AND T1.Shelf_RefID = T2.Shelf_RefID
WHERE (T1.RcvdQty - ISNULL(T1.IssdQty, 0)) > 0;
GO


-- -------------------------------------------------------------------------------------------------
-- Factory IP Restriction & Remote Access Management
-- -------------------------------------------------------------------------------------------------
IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Users' AND COLUMN_NAME = 'AllowOutsideAccess')
BEGIN
    ALTER TABLE dbo.Users ADD AllowOutsideAccess BIT NOT NULL CONSTRAINT DF_Users_AllowOutsideAccess DEFAULT 0;
END
GO

IF NOT EXISTS (SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'RemoteAccessRequests')
BEGIN
    CREATE TABLE dbo.RemoteAccessRequests (
        EntryID INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        UserID INT NOT NULL,
        UserName VARCHAR(50) NOT NULL,
        ClientIP VARCHAR(50) NOT NULL,
        RequestDT DATETIME NOT NULL DEFAULT GETDATE(),
        Reason NVARCHAR(255) NULL,
        Status VARCHAR(20) NOT NULL DEFAULT 'Pending', -- 'Pending', 'Approved', 'Rejected', 'Expired'
        DurationMinutes INT NULL,
        ExpiresAt DATETIME NULL,
        ActionDT DATETIME NULL,
        ActionByUserID INT NULL,
        ActionByUserName VARCHAR(50) NULL,
        Remarks NVARCHAR(255) NULL
    );

    CREATE INDEX IX_RemoteAccessRequests_User_Status 
        ON dbo.RemoteAccessRequests (UserID, Status, RequestDT DESC);
    CREATE INDEX IX_RemoteAccessRequests_Expires 
        ON dbo.RemoteAccessRequests (Status, ExpiresAt);
END
GO

-- ==============================================================================
-- PPC Order Planning: Exception Handling, Rejection Tracking & PO Short-Close
-- ==============================================================================
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Planning') AND name = 'RejectedStockQty')
BEGIN
    ALTER TABLE PPC_Order_Item_Planning ADD RejectedStockQty INT NOT NULL CONSTRAINT DF_PPC_ItemPlan_RejectedStockQty DEFAULT 0;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Planning') AND name = 'RejectedSFQty')
BEGIN
    ALTER TABLE PPC_Order_Item_Planning ADD RejectedSFQty INT NOT NULL CONSTRAINT DF_PPC_ItemPlan_RejectedSFQty DEFAULT 0;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'Status')
BEGIN
    ALTER TABLE PPC_Order_Item_Purchases ADD Status VARCHAR(30) NOT NULL CONSTRAINT DF_PPC_ItemPurch_Status DEFAULT 'Active';
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'OriginalPlannedQty')
BEGIN
    ALTER TABLE PPC_Order_Item_Purchases ADD OriginalPlannedQty INT NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'ShortClosedQty')
BEGIN
    ALTER TABLE PPC_Order_Item_Purchases ADD ShortClosedQty INT NOT NULL CONSTRAINT DF_PPC_ItemPurch_ShortClosedQty DEFAULT 0;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'ExceptionNotes')
BEGIN
    ALTER TABLE PPC_Order_Item_Purchases ADD ExceptionNotes NVARCHAR(500) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'UpdatedAt')
BEGIN
    ALTER TABLE PPC_Order_Item_Purchases ADD UpdatedAt DATETIME2 NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('PPC_Order_Item_Purchases') AND name = 'UpdatedBy')
BEGIN
    ALTER TABLE PPC_Order_Item_Purchases ADD UpdatedBy NVARCHAR(100) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'PPC_Order_Planning_Exceptions')
BEGIN
    CREATE TABLE dbo.PPC_Order_Planning_Exceptions (
        EntryID INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        OrderNo VARCHAR(100) NOT NULL,
        ItemID VARCHAR(50) NOT NULL,
        ExceptionType VARCHAR(50) NOT NULL, -- 'FinishStockRelease', 'FinishStockRejection', 'SFStockRelease', 'SFStockRejection', 'CancelMakerPO', 'ShortCloseMakerPO', 'UnlockPlan'
        AffectedQty INT NOT NULL DEFAULT 0,
        SourceRef VARCHAR(100) NULL,
        Reason NVARCHAR(500) NOT NULL,
        CreatedBy NVARCHAR(100) NOT NULL,
        CreatedAt DATETIME2 NOT NULL DEFAULT GETUTCDATE()
    );

    CREATE INDEX IX_PPC_Exceptions_Order_Item ON dbo.PPC_Order_Planning_Exceptions(OrderNo, ItemID, CreatedAt DESC);
END
GO
-- =============================================================================
-- METRO SYNC DELTA (2026-11-17) - Idempotent Additions & Updates
-- =============================================================================
SET NOCOUNT ON;
GO
IF OBJECT_ID(N'[dbo].[Items_Parts]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Items_Parts] (
        [EntryID] [int] IDENTITY(1, 1) NOT NULL,
        [ItemID] [varchar](50) NOT NULL,
        [ItemID_Part] [varchar](50) NOT NULL,
        [Qty] [real] NULL,
        [ProcessID] [int] NULL,
        CONSTRAINT [PK_Items_Parts] PRIMARY KEY CLUSTERED ([ItemID] ASC, [ItemID_Part] ASC)
    );
END
GO
IF OBJECT_ID(N'[dbo].[PTC_Printing]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PTC_Printing] (
        [OrderNo] [varchar](50) NULL,
        [ItemCode] [varchar](50) NULL,
        [Qty] [int] NULL,
        [CustCode] [varchar](50) NULL,
        [Country] [varchar](50) NULL,
        [DT] [datetime] NULL,
        [ItemName] [varchar](255) NULL,
        [ItemSize] [varchar](255) NULL,
        [SizeUnit] [varchar](50) NULL,
        [Type] [varchar](50) NULL,
        [Packaging] [varchar](50) NULL,
        [DeliveryDT] [datetime] NULL,
        [SNo] [int] NULL,
        [ProcessID] [int] NULL,
        [Description] [varchar](255) NULL,
        [RcvdQty] [int] NULL,
        [LotNo] [varchar](50) NULL,
        [VendID] [int] NULL,
        [VenderName] [varchar](255) NULL,
        [RcvDT] [datetime] NULL,
        [IssDT] [datetime] NULL,
        [MinProcessID] [int] NULL,
        [Wastage] [int] NULL,
        [PassQty] [int] NULL,
        [EmpID] [varchar](50) NULL,
        [Name] [varchar](255) NULL,
        [ReWorkQty] [int] NULL,
        [CompItemCode] [varchar](50) NULL,
        [Code] [varchar](50) NULL,
        [ProcessNameUrdu] [nvarchar](255) NULL,
        [ItemNameUrdu] [nvarchar](255) NULL,
        [RcvEmpName] [varchar](50) NULL,
        [Rate] [real] NULL,
        [MasterPONo] [varchar](50) NULL,
        [SteelBatchNo] [varchar](50) NULL,
        [ForgeBatchNo] [varchar](50) NULL,
        [SFRemarks] [varchar](255) NULL,
        [SplitQty] [int] NULL,
        [SplitType] [tinyint] NULL,
        [ToOrderNo] [varchar](50) NULL,
        [ToLotNo] [varchar](50) NULL,
        [FromOrderNo] [varchar](50) NULL,
        [FromLotNo] [varchar](50) NULL,
        [SplitQtyFrom] [int] NULL,
        [FromItemCode] [varchar](50) NULL,
        [ToItemCode] [varchar](50) NULL,
        [RecieptID] [varchar](50) NULL,
        [IssSFLotNo] [varchar](50) NULL,
        [IssSFRemarks] [varchar](50) NULL,
        [IssSFQty] [int] NULL,
        [LotLastEntryID] [int] NULL,
        [ShippedQty] [int] NULL,
        [FromLotPolisher] [varchar](50) NULL,
        [FromLotOriginator] [varchar](50) NULL,
        [RcvTemperValue] [varchar](50) NULL,
        [IssSpecialInstructions] [varchar](50) NULL,
        [InternalRefNo] [varchar](50) NULL,
        [PGReference] [varchar](50) NULL,
        [ReceivedEntryID] [int] NULL,
        [Employees] [varchar](255) NULL,
        [Quality] [varchar](255) NULL,
        [RepairLots] [varchar](255) NULL,
        [LotTransferRemarks] [varchar](255) NULL,
        [LotTransferRemarksFrom] [varchar](255) NULL,
        [UserName] [varchar](50) NULL,
        [MachineName] [varchar](50) NULL,
        [Hub_Name] [varchar](50) NULL,
        [VI_DT] [datetime] NULL,
        [VID_Batch_No] [varchar](50) NULL,
        [MasterPODT] [datetime] NULL,
        [StoreName] [varchar](50) NULL,
        [Location] [varchar](50) NULL,
        [Lots_List_Batch_No] [varchar](50) NULL,
        [Reference_LotNo] [varchar](50) NULL,
        [Mill_Certificate_No] [varchar](50) NULL,
        [Mill_Certificate_No_From_RM] [varchar](50) NULL,
        [HRC_From] [int] NULL,
        [HRC_To] [int] NULL,
        [Lots_List_Forge_Batch_No] [varchar](50) NULL,
        [FinQuality] [varchar](50) NULL,
        [SpecialInstructions_FCC] [varchar](50) NULL,
        [StampInstructions] [varchar](50) NULL,
        [PackingInstructions] [varchar](50) NULL,
        [MDMA] [varchar](50) NULL,
        [SFDA_Listing_No] [varchar](50) NULL,
        [MD_Group] [varchar](50) NULL,
        [ItemPic] [image] NULL,
        [FOI_Stamps] [varchar](50) NULL,
        [SpecialInstruction] [varchar](50) NULL,
        [BatchNo] [varchar](50) NULL,
        [Maker_Second_Name] [varchar](50) NULL,
        [Finishing] [varchar](50) NULL,
        [ItemOrderNo] [varchar](50) NULL,
        [DeliveryDate] [datetime] NULL,
        [ItemRemarks] [varchar](50) NULL,
        [VI_UserName] [varchar](50) NULL,
        [VI_MachineName] [varchar](50) NULL,
        [IssEmpID] [varchar](50) NULL,
        [Iss_Emp_Name] [varchar](50) NULL
    );
END
GO
IF EXISTS (
    SELECT 1
    FROM sys.columns c
    JOIN sys.types ty ON c.user_type_id = ty.user_type_id
    WHERE c.object_id = OBJECT_ID(N'[dbo].[MiscEntries_GateOut_Details]') AND c.name = N'Qty' AND (ty.name <> N'real' OR c.is_nullable = 0)
)
BEGIN
    ALTER TABLE [dbo].[MiscEntries_GateOut_Details] ALTER COLUMN [Qty] [real] NULL;
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'[dbo].[vendRcvdDetail]') AND name = N'IX_vendRcvdDetail_RefID_ItemCode')
BEGIN
    CREATE NONCLUSTERED INDEX [IX_vendRcvdDetail_RefID_ItemCode] ON [dbo].[vendRcvdDetail] ([RefID] ASC, [ItemCode] ASC) INCLUDE ([EntryID], [RecieptID], [LotNo], [OrderNo], [RcvdQty], [Wastage], [LostQty], [ReWorkQty], [ReWorkLot], [IssQty], [Opening_RefID], [Issue_RefID]);
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'[dbo].[VendReceived]') AND name = N'IX_VendReceived_DT')
BEGIN
    CREATE NONCLUSTERED INDEX [IX_VendReceived_DT] ON [dbo].[VendReceived] ([DT] ASC) INCLUDE ([EntryID], [VendID], [ProcessID], [Issuance_RefID], [EmpID], [UserID]);
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'[dbo].[VendReceived_Employees]') AND name = N'IX_VendReceived_Employees_VR_RefID')
BEGIN
    CREATE NONCLUSTERED INDEX [IX_VendReceived_Employees_VR_RefID] ON [dbo].[VendReceived_Employees] ([VR_RefID] ASC, [EmpID] ASC);
END
GO
IF OBJECT_ID(N'[dbo].[Items_Parts]', N'U') IS NOT NULL
   AND OBJECT_ID(N'[dbo].[Items]', N'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_Items_Parts_Items' AND parent_object_id = OBJECT_ID(N'[dbo].[Items_Parts]'))
BEGIN
    ALTER TABLE [dbo].[Items_Parts] WITH NOCHECK ADD CONSTRAINT [FK_Items_Parts_Items] FOREIGN KEY ([ItemID]) REFERENCES [dbo].[Items] ([ItemID]) ON DELETE CASCADE ON UPDATE CASCADE;
END
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VendReceived_Employees_F]') AND type IN (N'FN', N'IF', N'TF'))
BEGIN
    DROP FUNCTION [dbo].[VendReceived_Employees_F];
END
GO
CREATE   FUNCTION [dbo].[VendReceived_Employees_F] (@EntryID INT)
RETURNS VARCHAR(1000)
AS
BEGIN
    DECLARE @ReturnStr AS VARCHAR(1000);

    SELECT @ReturnStr = STUFF((
        SELECT ', ' + E.Name
        FROM dbo.VendReceived_Employees VRE
        INNER JOIN dbo.Employees E ON VRE.EmpID = E.EmpID
        WHERE VRE.VR_RefID = @EntryID
        FOR XML PATH(''), TYPE
    ).value('.', 'NVARCHAR(MAX)'), 1, 2, '');

    RETURN ISNULL(@ReturnStr, '');
END
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VDispatchList]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VDispatchList];
END
GO
CREATE VIEW [dbo].[VDispatchList]
AS
SELECT dbo.DispatchList.DispatchListNo, dbo.DispatchList.DT, CASE WHEN NewFormat = 1 THEN T2.TotalCartons ELSE T1.TotalCartons END AS TotalCartons, dbo.DispatchList.EntryID, dbo.DispatchList.NewFormat, dbo.DispatchList.Finalyzed, dbo.DispatchList.FinalyzedDT, dbo.DispatchList.FinalyzedUserName, dbo.DispatchList.FinalyzedMachineName, dbo.DispatchList.CustCode, 
         T2.TotalQty
         ,dbo.DispatchList.UserName , dbo.DispatchList.MachineName , dbo.DispatchList.EntryDT , dbo.DispatchList.Country 
FROM  dbo.DispatchList LEFT OUTER JOIN
             (SELECT dbo.DispatchListDetails_Adv.RefID, MAX(dbo.DispatchListDetail_Cartons.CartonTo) AS TotalCartons
            FROM  dbo.DispatchListDetail_Cartons INNER JOIN
                     dbo.DispatchListDetails_Adv ON dbo.DispatchListDetails_Adv.EntryID = dbo.DispatchListDetail_Cartons.RefID
            GROUP BY dbo.DispatchListDetails_Adv.RefID) AS T1 ON dbo.DispatchList.EntryID = T1.RefID LEFT OUTER JOIN
             (SELECT DispatchListDetails_Adv_1.RefID, MAX(dbo.DispatchListDetail_Inners.CartonNo) AS TotalCartons, SUM(dbo.DispatchListDetail_Inners.Qty) AS TotalQty
            FROM  dbo.DispatchListDetail_Inners INNER JOIN
                     dbo.DispatchListDetails_Adv AS DispatchListDetails_Adv_1 ON DispatchListDetails_Adv_1.EntryID = dbo.DispatchListDetail_Inners.RefID
            GROUP BY DispatchListDetails_Adv_1.RefID) AS T2 ON dbo.DispatchList.EntryID = T2.RefID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VEmpTimes2]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VEmpTimes2];
END
GO
CREATE VIEW [dbo].[VEmpTimes2]
AS
SELECT     TOP 100 PERCENT dbo.Employees.empid, dbo.Employees.deptid, dbo.Employees.name, dbo.Employees.fname, dbo.Employees.Rel, dbo.Employees.Active, 
                      dbo.VEmpDailyEntries.DT, EmpTimes_1.InTime AS FirstInTime, EmpTimes_1.OutTime AS FirstOutTime, EmpTimes_2.InTime AS SecondInTime, 
                      EmpTimes_2.OutTime AS SecondOutTime, EmpTimes_3.InTime AS OTInTime, EmpTimes_3.OutTime AS OTOutTime, dbo.VEmpDailyEntries.FirstEntryID, 
                      ISNULL(EmpTimes_1.Hrs, 0) + ISNULL(EmpTimes_2.Hrs, 0) AS Hrs, ISNULL(EmpTimes_1.PayableHrs, 0) + ISNULL(EmpTimes_2.PayableHrs, 0) AS PayableHrs, 
                      ISNULL(EmpTimes_3.Hrs, 0) AS OTHrs, dbo.VEmpDailyEntries.TotalEntries, dbo.VEmpDailyEntries.SecondEntryID, dbo.VEmpDailyEntries.OverTimeEntryID, 
                      dbo.VEmpSettings.LunchInTime, dbo.VEmpSettings.LunchOutTime,AttendanceSheet.LateHours
FROM         dbo.VEmpDailyEntries INNER JOIN
                      dbo.Employees ON dbo.VEmpDailyEntries.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                      dbo.VEmpSettings ON dbo.Employees.empid = dbo.VEmpSettings.empid LEFT OUTER JOIN
                      dbo.VEmpPayableHrs EmpTimes_1 ON dbo.VEmpDailyEntries.FirstEntryID = EmpTimes_1.EntryID LEFT OUTER JOIN
                      dbo.VEmpPayableHrs EmpTimes_2 ON dbo.VEmpDailyEntries.SecondEntryID = EmpTimes_2.EntryID LEFT OUTER JOIN
                      dbo.VEmpPayableHrsOverTime EmpTimes_3 ON dbo.VEmpDailyEntries.OverTimeEntryID = EmpTimes_3.EntryID
					  INNER JOIN AttendanceSheet ON EmpTimes_1.EmpID=AttendanceSheet.EmpID AND EmpTimes_1.DT=AttendanceSheet.DT
ORDER BY dbo.Employees.empid
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VFCustomers]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VFCustomers];
END
GO
CREATE VIEW [dbo].[VFCustomers]
AS
SELECT        dbo.ForeignCustomers.CustCode, dbo.ForeignCustomers.Country, dbo.ForeignCustomers.Name, dbo.ForeignCustomers.Address, dbo.ForeignCustomers.FakeAddress, dbo.ForeignCustomers.Phone1, 
                         dbo.ForeignCustomers.Phone2, dbo.ForeignCustomers.Phone3, dbo.ForeignCustomers.Email1, dbo.ForeignCustomers.Email2, dbo.ForeignCustomers.Fax1, dbo.ForeignCustomers.Fax2, dbo.ForeignCustomers.Fax3, 
                         dbo.ForeignCustomers.URL, dbo.ForeignCustomers.Curr, dbo.ForeignCustomers.Cont1name, dbo.ForeignCustomers.cont1phone, dbo.ForeignCustomers.cont1email, dbo.ForeignCustomers.cont1Mobile, 
                         dbo.ForeignCustomers.Cont1Skype, dbo.ForeignCustomers.cont2name, dbo.ForeignCustomers.cont2phone, dbo.ForeignCustomers.cont2email, dbo.ForeignCustomers.cont2Mobile, dbo.ForeignCustomers.Cont2Skype, 
                         dbo.ForeignCustomers.AgentName, dbo.ForeignCustomers.AgentAddress, dbo.ForeignCustomers.AgentPhone1, dbo.ForeignCustomers.AgentPhone2, dbo.ForeignCustomers.AgentFax1, dbo.ForeignCustomers.AgentFax2, 
                         dbo.ForeignCustomers.AgentEmail, dbo.ForeignCustomers.AgentWeb, dbo.ForeignCustomers.ACName, dbo.ForeignCustomers.ACPhone, dbo.ForeignCustomers.ACMobile, dbo.ForeignCustomers.AgentURL, 
                         dbo.ForeignCustomers.ACEmail, dbo.ForeignCustomers.DTFormat, dbo.ForeignCustomers.Active, dbo.ForeignCustomers.AccNo, dbo.ForeignCustomers.NearestAirport, dbo.ForeignCustomers.NearestRailwaystation, 
                         dbo.ForeignCustomers.FedexNo, dbo.ForeignCustomers.DHLNo, dbo.ForeignCustomers.TradeTerms, dbo.ForeignCustomers.PaymentTerms, dbo.ForeignCustomers.AcceptsExtraQty, dbo.ForeignCustomers.SpecialInstructions, 
                         dbo.ForeignCustomers.City, dbo.ForeignCustomers.MaxDiscount, dbo.ForeignCustomers.PaymentDays, dbo.ForeignCustomers.LateOrderAlerts, dbo.ForeignCustomers.Customer_Type, 
                         dbo.ForeignCustomers.OuterPackingLabel, dbo.ForeignCustomers.InnerPackingLabel, dbo.ForeignCustomers.ShowCustomerRef, dbo.ForeignCustomers.FinishingQuality, dbo.ForeignCustomers.Stamps, 
                         dbo.ForeignCustomers.RcvdVia, dbo.ForeignCustomers.DefaultPort, dbo.ForeignCustomers.DefaultShipMethod, dbo.ForeignCustomers.Cont1Designation, dbo.ForeignCustomers.Cont2Designation, 
                         dbo.ForeignCustomers.CustomerSource, dbo.ForeignCustomers.Name AS AccTitle, dbo.VPorts.CityID AS DisCityID, dbo.VPorts.City AS DisCity, dbo.VPorts.PortID AS DisPortID, dbo.VPorts.Port AS DisPort, 
                         dbo.ForeignCustomers.FC_Note_I, dbo.ForeignCustomers.FC_Note_II, dbo.ForeignCustomers.Inner_Label_Manual_I, dbo.ForeignCustomers.Inner_Label_Manual_II
FROM            dbo.ForeignCustomers LEFT OUTER JOIN
                         dbo.VPorts ON dbo.ForeignCustomers.DefaultPort = dbo.VPorts.PortID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER OFF;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VGatePass_Return_Details]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VGatePass_Return_Details];
END
GO
CREATE     VIEW [dbo].[VGatePass_Return_Details]
AS
SELECT     dbo.GatePass_Return_Details.EntryID, dbo.GatePass_Return_Details.MEGO_RefID, dbo.GatePass_Return_Details.Detail, 
                      dbo.GatePass_Return_Details.Unit, dbo.GatePass_Return_Details.Packing, dbo.GatePass_Return_Details.Qty, ISNULL(T1.QtyRcvd, 0) 
                      AS TotalQtyRcvd
FROM         dbo.GatePass_Return_Details LEFT OUTER JOIN
                          (SELECT     ME_GO_D_RefID, SUM(QtyRcvd) AS QtyRcvd
                             FROM         dbo.GatePass_Return_Receiving_Detail
                             GROUP BY ME_GO_D_RefID) AS T1 ON dbo.GatePass_Return_Details.EntryID = T1.ME_GO_D_RefID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VItems]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VItems];
END
GO
CREATE   VIEW [dbo].[VItems]
AS
SELECT dbo.Items.CreateDT, dbo.Items.CatID, dbo.Items.ItemID, dbo.Items.ItemName, dbo.Items.Unit, dbo.Items.Type, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.ItemUsage, dbo.Items.Attributes, dbo.Items.FinQuality, dbo.Items.SteelUsed, dbo.Items.Gage, dbo.Items.PacknLabel, dbo.Items.AssetAccNo, dbo.Items.SaleAccNo, dbo.Items.SRTAccNo, dbo.Items.FOB, dbo.Items.CIFSea, 
         dbo.Items.CIFAir, dbo.Items.CnFSea, dbo.Items.CnFAir, dbo.Items.ExWorks, dbo.Items.CnISea, dbo.Items.CnIAir, dbo.Items.ItemCurr, dbo.Items.UnitWeight, dbo.Items.ForgingWeight, dbo.Items.WasteVisible, dbo.Items.FinishedWeight, dbo.Items.InActive, dbo.Items.ItemPic, dbo.Items.RevID, dbo.Items.GroupID, dbo.Items.PlantRate, dbo.Items.SnaffRate, dbo.Items.StampRate, 
         dbo.Items.ReorderPoint, dbo.Items.FinishDescription1, dbo.Items.FinishDescription2, dbo.Items.MakerDescription1, dbo.Items.MakerDescription2, dbo.Items.Tagging, dbo.Items.EAN128, dbo.Items.CustomDescription, dbo.Items.ItemColor, dbo.Items.PackingInstructions, dbo.Items.MasterCartonL, dbo.Items.MasterCartonW, dbo.Items.MasterCartonH, dbo.Items.SmallCartonL, 
         dbo.Items.SmallCartonW, dbo.Items.SmallCartonH, dbo.Items.PolyBag, dbo.Items.FixedPackingUnit, dbo.VItemWithStocks.TotalFinishedStock AS InHand, dbo.Items.OpenBal, dbo.Items.ItemNameUrdu, dbo.Items.PriceForCost, dbo.Items.TechnicalDrawing, dbo.Items.TipSize, dbo.Items.MinLevel, dbo.Items.MaxLevel, dbo.Items.ReOrderLevel, dbo.Items.ItemType, dbo.Items.FOBTop, 
         dbo.Items.CIFSeaTop, dbo.Items.CIFAirTop, dbo.Items.CnFSeaTop, dbo.Items.CnFAirTop, dbo.Items.ExWorksTop, dbo.Items.CnISeaTop, dbo.Items.CnIAirTop, dbo.Items.GTINBarcodeNo, dbo.Items.Description, dbo.Items.UMDNSCode, dbo.Items.FDAListingNo, dbo.Items.FDAProductCode, dbo.Items.EuropeanRegNo, dbo.Items.FDA510K, dbo.Items.ItemMaxLotSize, 
         dbo.Items.ItemLotSizeBuffer, dbo.Items.ReadyFinishPrice, dbo.Items.FillingPrice, dbo.Items.MainGroupID, dbo.Items.Sample, dbo.Items.Type AS Typ1, Accounts_3.AccTitle AS AssetAccNoText, Accounts_1.AccTitle AS SaleAccNoText, Accounts_2.AccTitle AS SRTAccNoText, dbo.SteelGages.Gage AS SteelGage, dbo.SteelTypes.SteelType, dbo.ItemGroups.Description AS ItemGroup, 
         dbo.ItemGroups.GrpColor, dbo.ItemCatagories.Description AS Category, dbo.ItemGroupsMain.MainGroupName, dbo.Items.SmallBoxPcs, dbo.Items.MasterCartonSmallBoxes, dbo.Items.AvailableForECommerce, dbo.Items.PicForECommerce, dbo.Items.DescriptionForECommerce, dbo.Items.PriceForECommerce, dbo.Items.GroupIDForECommerce, 
         dbo.ItemGroups_ECommerce.ECommerceGroupName, dbo.Items.POInustructions, dbo.Items.SFDA_Name, dbo.Items.SFDA_No, dbo.Items.SFDA_Listing, dbo.Items.HRC_From, dbo.Items.HRC_To,
         dbo.Items.Fig_No, dbo.Items.Scale, dbo.Items.Additional_Detail, dbo.SteelGages.GageUnit, dbo.Items.MakerDescription
         ,0 AS Parts
         ,dbo.Items.MasterCartonTotalPcs,dbo.Items.TipCap
FROM  dbo.SteelTypes RIGHT OUTER JOIN
         dbo.Items INNER JOIN
         dbo.ItemCatagories ON dbo.Items.CatID = dbo.ItemCatagories.CatID LEFT OUTER JOIN
         dbo.ItemGroups_ECommerce ON dbo.Items.GroupIDForECommerce = dbo.ItemGroups_ECommerce.ID LEFT OUTER JOIN
         dbo.ItemGroupsMain ON dbo.Items.MainGroupID = dbo.ItemGroupsMain.MainGroupID LEFT OUTER JOIN
         dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID ON dbo.SteelTypes.SteelID = dbo.Items.SteelUsed LEFT OUTER JOIN
         dbo.SteelGages ON dbo.Items.Gage = dbo.SteelGages.GageID LEFT OUTER JOIN
         dbo.Accounts AS Accounts_2 ON dbo.Items.SRTAccNo = Accounts_2.AccNo LEFT OUTER JOIN
         dbo.Accounts AS Accounts_1 ON dbo.Items.SaleAccNo = Accounts_1.AccNo LEFT OUTER JOIN
         dbo.Accounts AS Accounts_3 ON dbo.Items.AssetAccNo = Accounts_3.AccNo LEFT OUTER JOIN
         dbo.VItemWithStocks ON dbo.Items.ItemID = dbo.VItemWithStocks.ItemID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VItems_Parts]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VItems_Parts];
END
GO
CREATE VIEW [dbo].[VItems_Parts]
AS
SELECT dbo.Items_Parts.EntryID, dbo.Items_Parts.ItemID, dbo.Items_Parts.ItemID_Part, dbo.Items_Parts.Qty, dbo.Items_Parts.ProcessID, dbo.Items.ItemName, T1.ItemName AS ItemName_Part, dbo.Processes.Description
FROM  dbo.Items_Parts INNER JOIN
         dbo.Items ON dbo.Items.ItemID = dbo.Items_Parts.ItemID INNER JOIN
         dbo.Items AS T1 ON dbo.Items_Parts.ItemID_Part = T1.ItemID INNER JOIN
         dbo.Processes ON dbo.Items_Parts.ProcessID = dbo.Processes.ProcessID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VItems_StockReport]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VItems_StockReport];
END
GO
CREATE VIEW [dbo].[VItems_StockReport]
AS
SELECT        dbo.VItems.CatID, dbo.VItems.ItemID, dbo.VItems.ItemName, dbo.VItems.Unit, dbo.VItems.Type, dbo.VItems.ItemSize, dbo.VItems.SizeUnit, dbo.VItems.ItemUsage, dbo.VItems.FinQuality, dbo.VItems.ItemGroup, 
                         dbo.VItems.InActive, TSF.SFStock, TForging.ForgingStock, dbo.VItems.MinLevel, dbo.VItems.MaxLevel, dbo.VItems.ReOrderLevel, TFinished.InHand, TRunning.InProductionQty, dbo.VStoreShelfs.ShelfNo, TFinished.Shelf_RefID, 
dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.StoreName, dbo.VItems.PriceForCost, dbo.VItems.FillingPrice,
ISNULL(TMakerPO.MaxRate,0) AS ItemMaxRate
,VItems.Parts
FROM            dbo.VStoreShelfs RIGHT OUTER JOIN
                             (SELECT        ItemID, SUM(NetQty) AS InHand, MAX(Shelf_RefID) AS Shelf_RefID
                                FROM            dbo.VItemsWithShelfWiseStock_Simple
                                GROUP BY ItemID) AS TFinished ON dbo.VStoreShelfs.EntryID = TFinished.Shelf_RefID RIGHT OUTER JOIN
                         dbo.VItems LEFT OUTER JOIN
                             (SELECT        ItemID, SUM(Qty) AS SFStock
                                FROM            dbo.VItemSFStock
                                GROUP BY ItemID) AS TSF ON dbo.VItems.ItemID = TSF.ItemID LEFT OUTER JOIN
                             (SELECT        dbo.ItemsRMComp.ItemID, SUM(dbo.VRM.QtyInStock) AS ForgingStock
                                FROM            dbo.ItemsRMComp INNER JOIN
                                                         dbo.VRM ON dbo.VRM.RMID = dbo.ItemsRMComp.RMID
                                GROUP BY dbo.ItemsRMComp.ItemID) AS TForging ON dbo.VItems.ItemID = TForging.ItemID ON TFinished.ItemID = dbo.VItems.ItemID LEFT OUTER JOIN
                             (SELECT        dbo.VRunningLots_Simple_PHF.ItemCode, SUM(dbo.VRunningLots_Simple_PHF.Qty) AS InProductionQty
                                FROM            dbo.VRunningLots_Simple_PHF INNER JOIN
                                                         dbo.FCustomerOrders ON dbo.VRunningLots_Simple_PHF.OrderNo = dbo.FCustomerOrders.OrderNo
                                WHERE        (dbo.FCustomerOrders.CustCode IN ('Stock'))
                                GROUP BY dbo.VRunningLots_Simple_PHF.ItemCode) AS TRunning ON dbo.VItems.ItemID = TRunning.ItemCode
LEFT JOIN (SELECT ItemCode,MAX(IssRate) As MaxRate FROM VVendRcvdDetail GROUP BY ItemCode) TMakerPO ON 
VItems.ItemID=TMakerPO.ItemCode
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VItemsRMComp]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VItemsRMComp];
END
GO
CREATE VIEW [dbo].[VItemsRMComp]
AS
SELECT        dbo.ItemsRMComp.EntryID, dbo.ItemsRMComp.ItemID, dbo.ItemsRMComp.RMID, dbo.ItemsRMComp.Qty, dbo.ItemsRMComp.ProcessID, dbo.VRM.RMName AS Description, dbo.Processes.Description AS ProcDesc, 
                         dbo.VRM.Description AS GroupDescription, dbo.Items.ItemName, dbo.VRM.RMID1, dbo.VRM.GroupID, dbo.VRM.QtyInStock,dbo.ItemsRMComp.Functional_Status
                         ,VRM.GroupName,VRM.Unit,VRM.InActive
FROM            dbo.ItemsRMComp INNER JOIN
                         dbo.VRM ON dbo.ItemsRMComp.RMID = dbo.VRM.RMID INNER JOIN
                         dbo.Items ON dbo.ItemsRMComp.ItemID = dbo.Items.ItemID LEFT OUTER JOIN
                         dbo.Processes ON dbo.ItemsRMComp.ProcessID = dbo.Processes.ProcessID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VItemsWithLotWiseStock]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VItemsWithLotWiseStock];
END
GO
CREATE VIEW [dbo].[VItemsWithLotWiseStock]
AS
SELECT dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, T1.ItemID, T1.LotNo, T1.RcvdQty - ISNULL(T1.IssdQty, 0) AS NetQty, T1.Shelf_RefID, T1.Remarks, dbo.VStoreShelfs.Store_RefID, T1.EntryID
    ,CASE WHEN ISNULL(Lots_List.Batch_No,'')='' THEN 'No-Batch' ELSE ISNULL(Lots_List.Batch_No,'') END  AS Batch_No,ISNULL(Lots_List.Mill_Certificate_No,'') AS Mill_Certificate_No
FROM  dbo.VStoreShelfs INNER JOIN
             (SELECT dbo.RcvItemsSimpleDetail.EntryID, dbo.RcvItemsSimpleDetail.ItemID, ISNULL(dbo.vendRcvdDetail.LotNo, dbo.RcvItemsSimpleDetail.LotNo_Manual) AS LotNo, dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID, dbo.RcvItemsSimpleDetail_Placement.RcvdQty, ISNULL(T1_1.IssdQty, 0) AS IssdQty, dbo.RcvItemsSimpleDetail_Placement.RcvdQty - ISNULL(T1_1.IssdQty, 0) 
                     AS NetQty, dbo.RcvItemsSimpleDetail.Remarks
            FROM  dbo.RcvItemsSimpleDetail INNER JOIN
                     dbo.RcvItemsSimpleDetail_Placement ON dbo.RcvItemsSimpleDetail.EntryID = dbo.RcvItemsSimpleDetail_Placement.RISD_RefID LEFT OUTER JOIN
                     dbo.TransferredToReadyFinishLotsDetail ON dbo.RcvItemsSimpleDetail.TTRFLD_RefID = dbo.TransferredToReadyFinishLotsDetail.EntryID LEFT OUTER JOIN
                     dbo.vendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.vendRcvdDetail.EntryID LEFT OUTER JOIN
                         (SELECT RCV_ISD_RefID, SUM(Qty) AS IssdQty
                        FROM  dbo.IssItemsSimpleDetail
                        GROUP BY RCV_ISD_RefID) AS T1_1 ON dbo.RcvItemsSimpleDetail.EntryID = T1_1.RCV_ISD_RefID) AS T1 ON T1.Shelf_RefID = dbo.VStoreShelfs.EntryID
                        LEFT OUTER JOIN Lots_List ON T1.LotNo=Lots_List.LotNo
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VMakerAdvancesLedger]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VMakerAdvancesLedger];
END
GO
CREATE VIEW [dbo].[VMakerAdvancesLedger]
AS
SELECT VendID,T1.* FROM
(SELECT EntryID,AccNo,DT,Description,Amount,AccVoucherNo,DAmount,'' AS Remarks FROM MakerAdvances
UNION
SELECT MakerAmtCleared.EntryID,MakerAmtCleared.AccNo,MakerAmtCleared.DT,'Deduction in Bill',-AmtClrd,MakerAmtCleared.VchrNo,0 AS DAmount,MakerLoanClearance_Manual.Remarks FROM MakerAmtCleared
LEFT JOIN MakerLoanClearance_Manual ON MakerAmtCleared.EntryID=MakerLoanClearance_Manual.MPB_STD_EntryID
) T1 INNER JOIN Makers ON T1.AccNo=Makers.AccNo
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VMakerBilling_Receivings_Hidden]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VMakerBilling_Receivings_Hidden];
END
GO
CREATE VIEW [dbo].[VMakerBilling_Receivings_Hidden]
AS
SELECT        dbo.MakerBilling_Receivings_Hidden.EntryID, dbo.MakerBilling_Receivings_Hidden.VRD_RefID, dbo.VVendReceivingList_Simple.DT, dbo.VVendReceivingList_Simple.ProcessID, dbo.VVendReceivingList_Simple.ItemCode, 
                         dbo.VVendReceivingList_Simple.RcvdQty, dbo.VVendReceivingList_Simple.VenderName, dbo.VVendReceivingList_Simple.VendID1, dbo.VVendReceivingList_Simple.OnlyDT, dbo.VVendReceivingList_Simple.Description, 
                         dbo.VVendReceivingList_Simple.LotNo, dbo.VVendReceivingList_Simple.OrderNo, dbo.VVendReceivingList_Simple.CompItemCode, dbo.VVendReceivingList_Simple.ReWorkLot, dbo.VVendReceivingList_Simple.ItemName, 
                         dbo.VVendReceivingList_Simple.ItemSize, dbo.VVendReceivingList_Simple.SizeUnit, dbo.VVendReceivingList_Simple.Type, dbo.VVendReceivingList_Simple.CustCode, dbo.VVendReceivingList_Simple.VendID
FROM            dbo.MakerBilling_Receivings_Hidden INNER JOIN
                         dbo.VVendReceivingList_Simple ON dbo.MakerBilling_Receivings_Hidden.VRD_RefID = dbo.VVendReceivingList_Simple.VRD_EntryID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VMaterialLocationWiseStatus]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VMaterialLocationWiseStatus];
END
GO
CREATE VIEW [dbo].[VMaterialLocationWiseStatus]
AS
SELECT     dbo.MaterialLocationwiseStatus.EntryID, dbo.MaterialLocationwiseStatus.Rcvd_RefID, dbo.MaterialLocationwiseStatus.Shelf_RefID, dbo.MaterialLocationwiseStatus.QtyPlaced, dbo.MaterialLocationwiseStatus.QtyIssued, dbo.VendRcvdDetailPO.MaterialID, 
                  dbo.MaterialLocationwiseStatus.SheetsPlaced, dbo.MaterialLocationwiseStatus.SheetsIssued, dbo.RM.RMName, dbo.VVenders.AccTitle, dbo.VendRcvdDetailPO.QtyRcvd, dbo.MaterialLocationwiseStatus.BatchNo, dbo.MaterialLocationwiseStatus.LotNo, 
                  dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, dbo.VendRcvdDetailPO.RcvID, dbo.VendRcvdDetailPO.PORefNo, dbo.VendRcvd.RcvDate, dbo.MaterialLocationwiseStatus.Mill_Certificate_No, dbo.VVenders.AccNo, dbo.RM.Pic, 
                  dbo.RM.Unit, dbo.RM.GroupID, dbo.RM.RMID1, dbo.RM.TechnicalDrawing, dbo.MaterialLocationwiseStatus.UserName, dbo.MaterialLocationwiseStatus.MachineName, dbo.VVenders.VendID, dbo.VVenders.VenderDescription, dbo.VVenders.ContactPerson, 
                  dbo.VVenders.CPhone
FROM        dbo.MaterialLocationwiseStatus INNER JOIN
                  dbo.VendRcvdDetailPO ON dbo.MaterialLocationwiseStatus.Rcvd_RefID = dbo.VendRcvdDetailPO.EntryID INNER JOIN
                  dbo.RM ON dbo.VendRcvdDetailPO.MaterialID = dbo.RM.RMID1 INNER JOIN
                  dbo.VendRcvd ON dbo.VendRcvdDetailPO.RcvID = dbo.VendRcvd.RcvID INNER JOIN
                  dbo.VStoreShelfs ON dbo.MaterialLocationwiseStatus.Shelf_RefID = dbo.VStoreShelfs.EntryID LEFT OUTER JOIN
                  dbo.VVenders ON dbo.VendRcvd.VendID = dbo.VVenders.AccNo
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER OFF;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VMiscEntries_GateInTemp]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VMiscEntries_GateInTemp];
END
GO
CREATE   VIEW [dbo].[VMiscEntries_GateInTemp] AS 
SELECT m.EntryID, m.GatePassNo, m.DT, m.PersonName, m.VehicleNo, m.Description, m.UserName, m.MachineName, 
m.DTEntry, CAST(CONVERT(VARCHAR(50), m.DT, 6) AS DATETIME) AS OnlyDT, m.EmpID, emp.Name AS EmpName, m.GatePassType, m.GatePassType2, 
m.DeptID, d.name AS DeptName, m.VendID, vm.AccTitle AS Name, m.VendNameManual, m.VM_AccNo, ISNULL(m.Approved_HOD, 0) AS Approved_HOD
, ISNULL(m.Approved, 0) AS Approved, ISNULL(m.Approved_Finance, 0) AS Approved_Finance FROM dbo.MiscEntries_GateInTemp m 
LEFT OUTER JOIN dbo.Departments d ON m.DeptID = d.deptid 
LEFT OUTER JOIN dbo.Employees emp ON m.EmpID = emp.EmpID 
LEFT OUTER JOIN dbo.VVendersAndMakers vm ON m.VM_AccNo = vm.AccNo;
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VPaySlip]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VPaySlip];
END
GO
CREATE VIEW [dbo].[VPaySlip]
AS
SELECT        dbo.Departments.deptid, dbo.Departments.name AS DeptName, dbo.Employees.empid, dbo.Employees.name, dbo.Employees.Rel, dbo.Employees.fname, dbo.PrintSalary.BSal, dbo.PrintSalary.Rate, dbo.PrintSalary.ADays, 
                         dbo.PrintSalary.AAmt, dbo.PrintSalary.SDays, dbo.PrintSalary.SAmt, dbo.PrintSalary.OHrs, dbo.PrintSalary.OAmt, dbo.PrintSalary.LHrs, dbo.PrintSalary.LAmt, dbo.PrintSalary.Total, dbo.PrintSalary.Tax, dbo.PrintSalary.NetTtl, 
                         dbo.PrintSalary.Paid, dbo.PrintSalary.Balance, dbo.PrintSalary.DT, dbo.Employees.Salary, dbo.Employees.PProfit, dbo.Employees.StartingSalary, dbo.PrintSalary.LongTerm, dbo.Employees.Designation, 
                         dbo.PrintSalary.AdvSal, dbo.Employees.EmpType, dbo.Employees.Status, dbo.PrintSalary.PrevLTLoan, dbo.PrintSalary.AdvPer, dbo.PrintSalary.AAllow, dbo.PrintSalary.AAllowAmt, dbo.PrintSalary.Leaves, 
                         dbo.PrintSalary.LeaveAmt, dbo.PrintSalary.Fine, dbo.PrintSalary.Bonus, dbo.PrintSalary.SocialAmt, dbo.Employees.NTN, dbo.Employees.BankPymt, dbo.PrintSalary.CasualLeaves, dbo.PrintSalary.SickLeaves, 
                         dbo.PrintSalary.AnnualLeaves, dbo.PrintSalary.CompensatoryLeaves, dbo.PrintSalary.MaternityLeaves, dbo.PrintSalary.WPLeaves, dbo.Employees.sex, dbo.Employees.Lunch, dbo.PrintSalary.EOBI, dbo.Employees.EmpIDOld, 
                         dbo.PrintSalary.SundayOTHrs, dbo.PrintSalary.SundayOTRate, dbo.PrintSalary.FixAllowance, dbo.Employees.EOBIAmt, dbo.Employees.SocialSecurityAmt, dbo.Employees.EmpLunchAmt, dbo.PrintSalary.HoldSalaryAmt, 
                         dbo.PrintSalary.PresentDays, dbo.PrintSalary.LeaveDays, dbo.PrintSalary.LateComingHrs, dbo.PrintSalary.ShortHrs, dbo.PrintSalary.AmtPaid, dbo.PrintSalary.GPHrs, dbo.PrintSalary.GPHrsAmt, dbo.PrintSalary.OTDinnerCount, 
                         dbo.PrintSalary.OTDinnerAmount, dbo.PrintSalary.DedOnePercent, dbo.PrintSalary.PerformanceDedAmt, dbo.PrintSalary.RejectionDedAmt, dbo.PrintSalary.ShortHrsAmt, dbo.PrintSalary.ZeroAbsentBonus, 
                         dbo.VEmpSettings.OTRate, dbo.PrintSalary.OTHrs_Original, dbo.PrintSalary.LateHrs_Original, dbo.PrintSalary.OTHrs_Net, dbo.PrintSalary.LateHrs_Net
FROM            dbo.Departments INNER JOIN
                         dbo.PrintSalary INNER JOIN
                         dbo.Employees ON dbo.PrintSalary.EmpID = dbo.Employees.empid ON dbo.Departments.deptid = dbo.PrintSalary.DeptID INNER JOIN
                         dbo.VEmpSettings ON dbo.Employees.empid = dbo.VEmpSettings.empid
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VRawMaterialIssuanceList]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VRawMaterialIssuanceList];
END
GO
CREATE   VIEW [dbo].[VRawMaterialIssuanceList]
AS
SELECT        dbo.RawMaterialIssuance.IssNo, dbo.RawMaterialIssuance.DT, dbo.RawMaterialIssuance.EntryDT, dbo.RawMaterialIssuance.UserName, dbo.RawMaterialIssuance.ComputerName, dbo.RawMaterialIssuance.VI_RefID, 
                         dbo.RawMaterialIssuance.IssdToEmpID, dbo.RawMaterialIssuance.VchrNo, dbo.RawMaterialIssuance.VO_OrderNo, dbo.RawMaterialIssuance.AuthorizedByEmpID, dbo.RawMaterialIssuance.EntryID, 
                         dbo.VEmp.name AS IssdToEmpName, dbo.Makers.VenderName, TInner1.RM, dbo.VEmp.deptid, dbo.VendIssued.VendID, dbo.RawMaterialIssuance.Remarks, dbo.RawMaterialIssuance.Entry_Type, 
                         dbo.RawMaterialIssuance.Vendor_AccNo, dbo.RawMaterialIssuance.Vendor_PO_No, dbo.RawMaterialIssuance.Vendor_VchrNo,
                         VVendersAndMakers.AccTitle AS Debit_Note_Vendor,
                         TInner1.Total_Issued_Qty,
                         TEmpID.IssdToEmpIDOnly
FROM            dbo.Makers RIGHT OUTER JOIN
                         dbo.VendIssued ON dbo.Makers.VendID = dbo.VendIssued.VendID RIGHT OUTER JOIN
                         dbo.RawMaterialIssuance ON dbo.VendIssued.EntryID = dbo.RawMaterialIssuance.VI_RefID
                         OUTER APPLY (SELECT CASE WHEN CHARINDEX('}', dbo.RawMaterialIssuance.IssdToEmpID) > 2 
                                                  THEN SUBSTRING(dbo.RawMaterialIssuance.IssdToEmpID, 2, CHARINDEX('}', dbo.RawMaterialIssuance.IssdToEmpID) - 2)
                                                  ELSE dbo.RawMaterialIssuance.IssdToEmpID END AS IssdToEmpIDOnly) TEmpID
                         LEFT OUTER JOIN
                         dbo.VEmp ON TEmpID.IssdToEmpIDOnly = dbo.VEmp.empid LEFT OUTER JOIN
                             (SELECT        IssNo, MAX('{' + RMID1 + '} ' + RMName) AS RM, SUM(Qty) AS Total_Issued_Qty
                               FROM            dbo.VRawMaterialIssuance
                               GROUP BY IssNo) AS TInner1 ON dbo.RawMaterialIssuance.IssNo = TInner1.IssNo
LEFT JOIN VVendersAndMakers ON dbo.RawMaterialIssuance.Vendor_AccNo=VVendersAndMakers.AccNo
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VRcvitemsSimpleDetail_Placement]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VRcvitemsSimpleDetail_Placement];
END
GO
CREATE VIEW [dbo].[VRcvitemsSimpleDetail_Placement]
AS
SELECT        dbo.RcvItemsSimpleDetail.ItemID, dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID, dbo.RcvItemsSimpleDetail_Placement.RcvdQty, dbo.RcvItemsSimpleDetail_Placement.IssdQty, 
                         dbo.RcvItemsSimpleDetail_Placement.EntryID, dbo.RcvItemsSimpleDetail_Placement.RISD_RefID, dbo.RcvItemsSimpleDetail_Placement.Remarks, dbo.RcvItemsSimpleDetail.Sample_Type, 
                         dbo.RcvItemsSimple.CustCode, dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, dbo.RcvItemsSimpleDetail.TTRFLD_RefID
FROM            dbo.RcvItemsSimpleDetail INNER JOIN
                         dbo.RcvItemsSimpleDetail_Placement ON dbo.RcvItemsSimpleDetail.EntryID = dbo.RcvItemsSimpleDetail_Placement.RISD_RefID INNER JOIN
                         dbo.RcvItemsSimple ON dbo.RcvItemsSimpleDetail.RcvNo = dbo.RcvItemsSimple.RcvNo LEFT OUTER JOIN
         dbo.VStoreShelfs ON dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID = dbo.VStoreShelfs.EntryID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VrptOrders]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VrptOrders];
END
GO
CREATE VIEW [dbo].[VrptOrders]
AS
SELECT dbo.FOrderItems.ID, dbo.FOrderItems.ItemCode, dbo.FOrderItems.Price, dbo.FOrderItems.Qty, dbo.FOrderItems.Qty - ISNULL(TProforma.ProformaUsedQty, 0) AS InvQty, dbo.Items.ItemName, dbo.FCustomerCatalog.Description, dbo.FCustomerCatalog.ItemID, dbo.FCustomerCatalog.CompItemID, dbo.ForeignCustomers.Curr, dbo.FCustomerCatalog.Unit, 
         dbo.ForeignCustomers.Name, dbo.ForeignCustomers.Address, dbo.FOrderItems.CustomPrice, dbo.Items.CustomDescription, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.SteelTypes.SteelType, dbo.SteelGages.Gage, dbo.Items.ItemColor, dbo.FCustomerCatalog.BarcodeNo, dbo.FCustomerCatalog.PackingMode, dbo.Items.MasterCartonL, dbo.Items.MasterCartonW, 
         dbo.Items.MasterCartonH, dbo.Items.SmallCartonL, dbo.Items.SmallCartonW, dbo.Items.SmallCartonH, dbo.Items.PolyBag, dbo.FCustomerCatalog.SpecialInstructions, dbo.FCustomerCatalog.StampInstructions, dbo.FCustomerCatalog.PackingInstructions, dbo.Items.Unit AS UnitItems, dbo.FCustomerCatalog.ItemColor AS CustomerColor, ISNULL(Shipped.TotalShipped, 0) 
         AS ShippedQty, dbo.Items.ItemNameUrdu, dbo.Items.InHand, dbo.FOrderItems.SortNo, dbo.ItemCatagories.MaxLotSize, dbo.FOrderItems.DeliveryDT AS DeliveryDTItem, dbo.FOrderItems.Stamps AS StampsItem, dbo.FOrderItems.Quality AS QualityItem, dbo.Items.FinQuality, dbo.Items.Type, dbo.FOrderItems.DeliveryStatus, dbo.FCustomerCatalog.OCR, 
         dbo.FOrderItems.CompItemCode, dbo.ItemGroups.Description AS GroupDescription, dbo.FCustomerOrders.OrderNo, dbo.FCustomerOrders.DT, dbo.FCustomerOrders.TradeTerms, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.PartialShipment, dbo.FCustomerOrders.PaymentTerms, dbo.FCustomerOrders.TransShipment, 
         dbo.FCustomerOrders.Packaging, dbo.FCustomerOrders.DeliveryDT, dbo.FCustomerOrders.BatchNo, dbo.FCustomerOrders.CompanyRefID, dbo.FCustomerOrders.StampDT, dbo.FCustomerOrders.Quality, dbo.FCustomerOrders.InternalRefNo, dbo.FCustomerOrders.OrderRcvdVia, dbo.FOrderItems.Remarks, dbo.FCustomerOrders.OrderType, dbo.Items.GroupID, T1.FOI_RefID, 
         dbo.FCustomerFinalOrders.Cancelled, dbo.Items.MasterCartonSmallBoxes, dbo.Items.SmallBoxPcs, dbo.Items.FinishedWeight, dbo.FCustomerOrders.OrderRevisionNo, dbo.FCustomerOrders.OrderRevisionDT, dbo.FOrderItems.Item_Edited, dbo.FCustomerOrders.ShippingMode, dbo.FOrderItems.Weight, dbo.FOrderItems.Item_Finishing_Type, 
         dbo.Item_Finishing_Type.Item_Finishing_Type_Text
         , dbo.FOrderItems.IW_OrderNo, dbo.FOrderItems.IW_BatchNo, dbo.Items.ItemPic
				  ,dbo.FCustomerOrders.Packaging_Weight,ReadyFinishPrice,Fillingprice,PriceForCost
FROM  dbo.FCustomerOrders INNER JOIN
         dbo.FOrderItems ON dbo.FCustomerOrders.OrderNo = dbo.FOrderItems.OrderNo INNER JOIN
         dbo.FCustomerCatalog ON dbo.FCustomerOrders.CustCode = dbo.FCustomerCatalog.CustCode AND dbo.FCustomerOrders.Country = dbo.FCustomerCatalog.Country AND dbo.FOrderItems.CompItemCode = dbo.FCustomerCatalog.CompItemID INNER JOIN
         dbo.Items ON dbo.FCustomerCatalog.CompItemID = dbo.Items.ItemID INNER JOIN
         dbo.ForeignCustomers ON dbo.FCustomerOrders.CustCode = dbo.ForeignCustomers.CustCode AND dbo.FCustomerOrders.Country = dbo.ForeignCustomers.Country INNER JOIN
         dbo.ItemCatagories ON dbo.Items.CatID = dbo.ItemCatagories.CatID INNER JOIN
         dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID LEFT OUTER JOIN
         dbo.Item_Finishing_Type ON dbo.FOrderItems.Item_Finishing_Type = dbo.Item_Finishing_Type.EntryID LEFT OUTER JOIN
         dbo.FCustomerFinalOrders ON dbo.FCustomerOrders.OrderNo = dbo.FCustomerFinalOrders.OrderNo LEFT OUTER JOIN
         dbo.SteelGages ON dbo.Items.Gage = dbo.SteelGages.GageID LEFT OUTER JOIN
         dbo.SteelTypes ON dbo.Items.SteelUsed = dbo.SteelTypes.SteelID LEFT OUTER JOIN
             (SELECT FOI_RefID
            FROM  dbo.FOrderItems_PDF
            GROUP BY FOI_RefID) AS T1 ON dbo.FOrderItems.ID = T1.FOI_RefID LEFT OUTER JOIN
             (SELECT OrderEntryID, SUM(Qty) AS ProformaUsedQty
            FROM  dbo.FProformaOrders
            GROUP BY OrderEntryID) AS TProforma ON dbo.FOrderItems.ID = TProforma.OrderEntryID LEFT OUTER JOIN
             (SELECT FProformaOrders_1.OrderEntryID, SUM(ISNULL(dbo.CustomInvoiceItems.Qty, 0)) AS TotalShipped
            FROM  dbo.CustomInvoiceItems INNER JOIN
                     dbo.CustomInvoice ON dbo.CustomInvoiceItems.CustomInvoice = dbo.CustomInvoice.CustomInvoice INNER JOIN
                     dbo.FProformaOrders AS FProformaOrders_1 ON dbo.CustomInvoiceItems.RefID = FProformaOrders_1.EntryID
            WHERE (dbo.CustomInvoice.GatePassDT IS NOT NULL)
            GROUP BY FProformaOrders_1.OrderEntryID) AS Shipped ON dbo.FOrderItems.ID = Shipped.OrderEntryID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VRunningLots_POI_Old]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VRunningLots_POI_Old];
END
GO
CREATE VIEW [dbo].[VRunningLots_POI_Old]
AS
SELECT     TUnion.StartDT, TUnion.LotNo, TUnion.ItemCode, TUnion.Qty, TUnion.Description, TUnion.LastProcessDays, TUnion.OrderNo, TUnion.Remarks, TUnion.DT, 
                      TUnion.ProcessID, TUnion.ReWorkLot, VItems_1.GroupID, FCustomerOrders_1.CustCode, FCustomerOrders_1.Country, TRunning.TLRunning, 
                      TRunningOrder.TLRunning_Order, TSF.R1, TSF.R2, TPack.PackStock, VItems_1.ItemName, VUnshippedOrderItemList_1.OrderNo AS UnShipped_OrderNo, 
                      TUnion.EntryType, TUnion.POIRemarks, TUnion.OpenPOQty, TUnion.VendID, TUnion.R1 AS RunningLots_R1, TLOrder.TLUnShippedQty, 
                      TLot_Wastage.Lot_Wastage_Qty, VUnshippedOrderItemList_1.Price, VUnshippedOrderItemList_1.PriceForCost, dbo.FOrderItems.Price AS FOI_Price, 
                      dbo.ForeignCustomers.Curr
FROM         dbo.ForeignCustomers INNER JOIN
                      dbo.FCustomerOrders AS FCustomerOrders_1 ON dbo.ForeignCustomers.CustCode = FCustomerOrders_1.CustCode AND 
                      dbo.ForeignCustomers.Country = FCustomerOrders_1.Country RIGHT OUTER JOIN
                          (SELECT     ISNULL(T1.StartDT, T2.StartDT) AS StartDT, dbo.RunningLots_Temp.LotNo, dbo.RunningLots_Temp.ItemCode, dbo.RunningLots_Temp.Qty, 
                                                   dbo.RunningLots_Temp.Description, DATEDIFF(day, dbo.RunningLots_Temp.DT, GETDATE()) AS LastProcessDays, dbo.RunningLots_Temp.OrderNo, 
                                                   '' AS Remarks, dbo.RunningLots_Temp.DT, dbo.RunningLots_Temp.ProcessID, dbo.RunningLots_Temp.ReWorkLot, 0 AS EntryType, 
                                                   dbo.POI_Remarks.Remarks AS POIRemarks, 0 AS OpenPOQty, dbo.RunningLots_Temp.VendID, 
                                                   CASE WHEN SNo <= PolishingItemSNo THEN 1 ELSE 0 END AS R1
                             FROM         dbo.RunningLots_Temp LEFT OUTER JOIN
                                                   dbo.POI_Remarks ON dbo.RunningLots_Temp.LotNo = dbo.POI_Remarks.LotNo LEFT OUTER JOIN
                                                       (SELECT     dbo.vendRcvdDetail.LotNo, MIN(dbo.VendReceived.DT) AS StartDT
                                                          FROM         dbo.VendReceived INNER JOIN
                                                                                dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID
                                                          GROUP BY dbo.vendRcvdDetail.LotNo) AS T1 ON dbo.RunningLots_Temp.LotNo = T1.LotNo INNER JOIN
                                                   dbo.VItems ON dbo.RunningLots_Temp.ItemCode = dbo.VItems.ItemID LEFT OUTER JOIN
                                                   dbo.FCustomerOrders ON dbo.RunningLots_Temp.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                                                       (SELECT     dbo.VendIssdDetail.LotNo, MIN(dbo.VendIssued.DT) AS StartDT
                                                          FROM         dbo.VendIssued INNER JOIN
                                                                                dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID
                                                          GROUP BY dbo.VendIssdDetail.LotNo) AS T2 ON dbo.RunningLots_Temp.LotNo = T2.LotNo
                             UNION ALL
                             SELECT     dbo.VUnshippedOrderItemList.DT, '' AS LotNo, dbo.VUnshippedOrderItemList.CompItemCode, 
                                                   dbo.VUnshippedOrderItemList.OrderQty - dbo.VUnshippedOrderItemList.ShippedQty - ISNULL(T1_1.RLQty, 0) AS Qty, '' AS Description, 
                                                   0 AS LastProcessDays, dbo.VUnshippedOrderItemList.OrderNo, dbo.VUnshippedOrderItemList.Remarks, dbo.VUnshippedOrderItemList.DT AS Expr1, 
                                                   0 AS ProcessID, 0 AS ReWorkLot, 1 AS EntryType, POI_Remarks_1.Remarks AS POIRemarks, TOpenPOs.OpenPOQty, 0 AS VendID, 0 AS R1
                             FROM         dbo.VUnshippedOrderItemList LEFT OUTER JOIN
                                                   dbo.POI_Remarks AS POI_Remarks_1 ON dbo.VUnshippedOrderItemList.OrderNo = POI_Remarks_1.OrderNo AND 
                                                   dbo.VUnshippedOrderItemList.CompItemCode = POI_Remarks_1.ItemCode LEFT OUTER JOIN
                                                       (SELECT     OrderNo, ItemCode, SUM(Qty) AS OpenPOQty
                                                          FROM         dbo.VItemOpenPOs
                                                          GROUP BY OrderNo, ItemCode) AS TOpenPOs ON dbo.VUnshippedOrderItemList.OrderNo = TOpenPOs.OrderNo AND 
                                                   dbo.VUnshippedOrderItemList.CompItemCode = TOpenPOs.ItemCode LEFT OUTER JOIN
                                                       (SELECT     OrderNo, ItemCode, SUM(Qty) AS RLQty
                                                          FROM         dbo.RunningLots_Temp AS VRunningLots_Simple_3
                                                          GROUP BY OrderNo, ItemCode) AS T1_1 ON dbo.VUnshippedOrderItemList.OrderNo = T1_1.OrderNo AND 
                                                   dbo.VUnshippedOrderItemList.CompItemCode = T1_1.ItemCode) AS TUnion INNER JOIN
                      dbo.VItems AS VItems_1 ON TUnion.ItemCode = VItems_1.ItemID INNER JOIN
                      dbo.FOrderItems ON TUnion.ItemCode = dbo.FOrderItems.CompItemCode AND TUnion.OrderNo = dbo.FOrderItems.OrderNo ON 
                      FCustomerOrders_1.OrderNo = TUnion.OrderNo LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(Qty) AS TLRunning
                             FROM         dbo.RunningLots_Temp AS VRunningLots_Simple_2
                             GROUP BY OrderNo, ItemCode) AS TRunning ON TUnion.OrderNo = TRunning.OrderNo AND TUnion.ItemCode = TRunning.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(Qty) AS TLRunning_Order
                             FROM         dbo.RunningLots_Temp AS VRunningLots_Simple_1
                             GROUP BY OrderNo, ItemCode) AS TRunningOrder ON TUnion.OrderNo = TRunningOrder.OrderNo AND 
                      TUnion.ItemCode = TRunningOrder.ItemCode LEFT OUTER JOIN
                          (SELECT     ItemID, SUM(CASE WHEN R1 = 1 THEN Qty - IssdQty ELSE 0 END) AS R1, SUM(CASE WHEN R1 = 0 THEN Qty - IssdQty ELSE 0 END) AS R2
                             FROM         dbo.VStockOrderOpening
                             WHERE     (Qty > IssdQty)
                             GROUP BY ItemID) AS TSF ON TUnion.ItemCode = TSF.ItemID LEFT OUTER JOIN
                          (SELECT     ItemID, SUM(NetQty) AS PackStock
                             FROM         dbo.VItemsWithShelfWiseStock
                             GROUP BY ItemID) AS TPack ON TUnion.ItemCode = TPack.ItemID LEFT OUTER JOIN
                      dbo.VUnshippedOrderItemList AS VUnshippedOrderItemList_1 ON TUnion.ItemCode = VUnshippedOrderItemList_1.CompItemCode AND 
                      TUnion.OrderNo = VUnshippedOrderItemList_1.OrderNo LEFT OUTER JOIN
                          (SELECT     CompItemCode, SUM(OrderQty - ShippedQty) AS TLUnShippedQty
                             FROM         dbo.VUnshippedOrderItemList AS VUnshippedOrderItemList_2
                             GROUP BY CompItemCode) AS TLOrder ON VItems_1.ItemID = TLOrder.CompItemCode LEFT OUTER JOIN
                          (SELECT     LotNo, SUM(Wastage) AS Lot_Wastage_Qty
                             FROM         dbo.vendRcvdDetail AS vendRcvdDetail_1
                             GROUP BY LotNo) AS TLot_Wastage ON TUnion.LotNo = TLot_Wastage.LotNo
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VSFStockTransaction]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VSFStockTransaction];
END
GO
-- ============================================================================
-- Fix VSFStockTransaction View: Ensure LotNo is populated for manual SF open receiving
-- Fallback to StockOrderOpening.LotNo_Manual when VendRcvdDetail.LotNo is null
-- ============================================================================
CREATE   VIEW [dbo].[VSFStockTransaction]
AS
SELECT        dbo.StockOrderOpening.EntryID, dbo.VendIssued.UserName, dbo.VendIssued.DT, dbo.VendIssdDetail.ItemCode, dbo.Items.ItemName, dbo.StockOrderOpening.ProcessID, dbo.Processes.Description, dbo.StockOrderOpening_Issuance.QtyIssd, 1 AS Issuance, 
                         Location, StoreName, Store_RefID, ISNULL(NULLIF(VendIssdDetail.LotNo, ''), StockOrderOpening.LotNo_Manual) AS LotNo
                         ,dbo.VendIssdDetail.OrderNo,StockOrderOpening.Remarks
FROM            dbo.StockOrderOpening_Issuance INNER JOIN
                         dbo.StockOrderOpening ON dbo.StockOrderOpening_Issuance.SOO_RefID = dbo.StockOrderOpening.EntryID INNER JOIN
                         dbo.VendIssdDetail ON dbo.VendIssdDetail.EntryID = dbo.StockOrderOpening_Issuance.VID_RefID INNER JOIN
                         dbo.VendIssued ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
                         dbo.Items ON dbo.VendIssdDetail.ItemCode = dbo.Items.ItemID INNER JOIN
                         dbo.Processes ON dbo.StockOrderOpening.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         VStoreShelfs ON VStoreShelfs.EntryID = StockOrderOpening.Shelf_RefID
UNION
SELECT        StockOrderOpening.EntryID, UserName, CAST(CONVERT(VARCHAR(50), DTEntry, 6) AS DATETIME), Items.ItemID, ItemName, StockOrderOpening.ProcessID, Processes.Description, StockOrderOpening.Qty, 0 AS Issuance, Location, StoreName, Store_RefID, 
                         ISNULL(NULLIF(VendRcvdDetail.LotNo, ''), StockOrderOpening.LotNo_Manual) AS LotNo
                         ,VendRcvdDetail.OrderNo,StockOrderOpening.Remarks
FROM            StockOrderOpening INNER JOIN
                         Items ON StockOrderOpening.ItemID = Items.ItemID INNER JOIN
                         Processes ON StockOrderOpening.ProcessID = Processes.ProcessID INNER JOIN
                         VStoreShelfs ON VStoreShelfs.EntryID = StockOrderOpening.Shelf_RefID LEFT OUTER JOIN
                         LotTransferDetails ON StockOrderOpening.EntryID = LotTransferDetails.SOO_RefID LEFT OUTER JOIN
                         VendRcvdDetail ON LotTransferDetails.VRD_From_RefID = VendRcvdDetail.EntryID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VStockTransactions]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VStockTransactions];
END
GO
CREATE VIEW [dbo].[VStockTransactions]
AS
SELECT     StockTransactions.EntryNo, StockTransactions.DT, StockTransactions.OrderNo, StockTransactions.RcvdBy, StockTransactions.RcvdFrom, StockTransactions.ItemID, StockTransactions.Qty, StockTransactions.Location, StockTransactions.ChildEntryID, 
                  StockTransactions.EntryType, StockTransactions.Shelf_RefID, dbo.Items.ItemName, dbo.VStoreShelfs.Store_RefID, StockTransactions.SampleEntry, StockTransactions.LotNo_Manual, dbo.Items.ItemPic, StockTransactions.Remarks, dbo.VStoreShelfs.StoreName, 
                  dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, dbo.Items.ItemNameUrdu, dbo.Items.Unit,StockTransactions.TransferRemarks
FROM        dbo.Items INNER JOIN
                      (SELECT     dbo.RcvItemsSimple.RcvNo AS EntryNo, CAST(CONVERT(VARCHAR(50), dbo.RcvItemsSimple.DT, 6) AS DATETIME) AS DT, dbo.RcvItemsSimple.OrderNo, dbo.RcvItemsSimple.RcvdBy, dbo.RcvItemsSimple.RcvdFrom, dbo.RcvItemsSimpleDetail.ItemID, 
                                         dbo.RcvItemsSimpleDetail.Qty, dbo.RcvItemsSimpleDetail.Location, dbo.RcvItemsSimpleDetail.EntryID AS ChildEntryID, 1 AS EntryType, dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID, 0 AS SampleEntry, dbo.RcvItemsSimpleDetail.LotNo_Manual, 
                                         dbo.RcvItemsSimpleDetail.Remarks,
										 dbo.RcvItemsSimpleDetail_Placement.Remarks TransferRemarks
                       FROM        dbo.RcvItemsSimple INNER JOIN
                                         dbo.RcvItemsSimpleDetail ON dbo.RcvItemsSimple.RcvNo = dbo.RcvItemsSimpleDetail.RcvNo INNER JOIN
                                         dbo.RcvItemsSimpleDetail_Placement ON dbo.RcvItemsSimpleDetail.EntryID = dbo.RcvItemsSimpleDetail_Placement.RISD_RefID
                       UNION
                       SELECT     dbo.IssItemsSimple.IssNo AS EntryNo, CAST(CONVERT(VARCHAR(50), dbo.IssItemsSimple.DT, 6) AS DATETIME) AS DT, dbo.IssItemsSimple.OrderNo, dbo.IssItemsSimple.Department, dbo.IssItemsSimple.AttnPerson, dbo.IssItemsSimpleDetail.ItemID, 
                                         dbo.IssItemsSimpleDetail_More.IssdQty AS Qty, dbo.IssItemsSimpleDetail.Location, dbo.IssItemsSimpleDetail.EntryID AS ChildEntryID, 0 AS EntryType, dbo.IssItemsSimpleDetail_More.Shelf_RefID, 
                                         dbo.IssItemsSimple.SampleIssuance AS SampleEntry, dbo.IssItemsSimpleDetail.LotNo_Manual, 
										 dbo.IssItemsSimpleDetail.Remarks,
										 dbo.IssItemsSimpleDetail_More.Remarks  TransferRemarks
                       FROM        dbo.IssItemsSimple INNER JOIN
                                         dbo.IssItemsSimpleDetail ON dbo.IssItemsSimple.IssNo = dbo.IssItemsSimpleDetail.IssNo INNER JOIN
                                         dbo.IssItemsSimpleDetail_More ON dbo.IssItemsSimpleDetail.EntryID = dbo.IssItemsSimpleDetail_More.IISD_RefID
				  ) AS StockTransactions ON dbo.Items.ItemID = StockTransactions.ItemID LEFT OUTER JOIN
                  dbo.VStoreShelfs ON StockTransactions.Shelf_RefID = dbo.VStoreShelfs.EntryID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VTransferredToReadyFinishLotsDetail]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VTransferredToReadyFinishLotsDetail];
END
GO
CREATE VIEW [dbo].[VTransferredToReadyFinishLotsDetail]
AS
SELECT dbo.vendRcvdDetail.LotNo, dbo.TransferredToReadyFinishLotsDetail.Qty, dbo.TransferredToReadyFinishLotsDetail.EntryID, dbo.TransferredToReadyFinishLotsDetail.RefID, dbo.TransferredToReadyFinishLotsDetail.VRD_RefID, dbo.TransferredToReadyFinishLots.DT, dbo.TransferredToReadyFinishLots.UserName, dbo.TransferredToReadyFinishLots.MachineName, 
         dbo.vendRcvdDetail.ItemCode, dbo.TransferredToReadyFinishLots.ItemID, dbo.TransferredToReadyFinishLots.Remarks
         
		 ,VRcvItemsSimpleDetail_Placement.Shelf_RefID,VRcvItemsSimpleDetail_Placement.StoreName,VRcvItemsSimpleDetail_Placement.ShelfNo,VRcvItemsSimpleDetail_Placement.RackNo
FROM  dbo.TransferredToReadyFinishLots INNER JOIN
         dbo.TransferredToReadyFinishLotsDetail ON dbo.TransferredToReadyFinishLots.EntryID = dbo.TransferredToReadyFinishLotsDetail.RefID INNER JOIN
         dbo.vendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.vendRcvdDetail.EntryID
         LEFT JOIN VRcvItemsSimpleDetail_Placement ON dbo.TransferredToReadyFinishLots.EntryID=VRcvItemsSimpleDetail_Placement.TTRFLD_RefID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VVenderAssItems]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VVenderAssItems];
END
GO
CREATE VIEW [dbo].[VVenderAssItems]
AS
SELECT     dbo.VenderAssItems.VendID, dbo.VenderAssItems.RMID, dbo.VenderAssItems.Rate, dbo.RM.RMID1, dbo.RM.RMName, dbo.RM.Unit, 
                      dbo.RMGroups.Description AS GroupName, dbo.VenderAssItems.EntryID
                      ,dbo.VenderAssItems.Remarks
                      ,Accounts.AccTitle
FROM         dbo.VenderAssItems INNER JOIN
                      dbo.RM ON dbo.VenderAssItems.RMID = dbo.RM.RMID INNER JOIN
                      dbo.RMGroups ON dbo.RM.GroupID = dbo.RMGroups.ID
                      INNER JOIN Accounts ON dbo.VenderAssItems.VendID=Accounts.AccNo
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VVendIssdDetailWithValueWORcving]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VVendIssdDetailWithValueWORcving];
END
GO
CREATE   VIEW [dbo].[VVendIssdDetailWithValueWORcving]
AS
SELECT        dbo.VendIssued.EntryID AS MainEntryID, dbo.VendIssued.RecieptID AS MainRecieptID, dbo.VendIssued.DT, dbo.VendIssdDetail.EntryID, dbo.VendIssued.VendID, 
                         dbo.VendIssdDetail.RefID, dbo.VendIssdDetail.RecieptID, dbo.VendIssdDetail.ItemCode, dbo.VendIssdDetail.Rate, dbo.VendIssdDetail.IssQty, 
                         dbo.VendIssdDetail.RcvdQty, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail.ReqAuth, dbo.VendIssdDetail.OrderNo, dbo.VendIssdDetail.RcvProcessID, 
                         dbo.VendIssdDetail.ReturnDT, dbo.VendIssdDetail.Priority, dbo.VendIssdDetail.SpecialInstructions, dbo.VendIssued.VchrNo, dbo.Items.ForgingWeight, 
                         VendIssdDetail.IssQty * VendIssdDetail.Rate AS IssValue, 
                         (VendIssdDetail.IssQty - VendIssdDetail.RcvdQty) * VendIssdDetail.Rate AS BalanceValue
                         , dbo.VendIssdDetail.ReWorkLot, 
                         dbo.VendIssdDetail.Repair_RefID, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.InternalRefNo, dbo.VID_Bookmarks.EntryID AS BookMarkEntryID, 
                         T1.ItemCode AS CustItemCode, 
			T1.Quality, dbo.VIssuanceEntryWithWastage.WastageQty,T1.OrderQty,VendIssdDetail.Batch_No
FROM            dbo.VendIssdDetail INNER JOIN
                         dbo.VendIssued ON dbo.VendIssdDetail.RefID = dbo.VendIssued.EntryID INNER JOIN
                         dbo.Items ON dbo.VendIssued.ItemID = dbo.Items.ItemID INNER JOIN
                         dbo.FCustomerOrders ON dbo.VendIssdDetail.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                         dbo.VID_Bookmarks ON dbo.VendIssdDetail.EntryID = dbo.VID_Bookmarks.VID_RefID LEFT OUTER JOIN
                             (SELECT        OrderNo, ItemCode,CompItemCode, MAX(Quality) AS Quality,SUM(Qty) AS OrderQty
                                FROM            dbo.FOrderItems
                                GROUP BY OrderNo, ItemCode,CompItemCode) AS T1 ON dbo.VendIssdDetail.OrderNo = T1.OrderNo AND 
                         dbo.VendIssdDetail.ItemCode = T1.CompItemCode LEFT OUTER JOIN
                         dbo.VIssuanceEntryWithWastage ON dbo.VendIssdDetail.EntryID = dbo.VIssuanceEntryWithWastage.EntryID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[VVendRcvdDetail]') AND type IN (N'V'))
BEGIN
    DROP VIEW [dbo].[VVendRcvdDetail];
END
GO
CREATE VIEW [dbo].[VVendRcvdDetail]
AS
SELECT     dbo.VendReceived.DT, dbo.VendReceived.VendID, dbo.VendRcvdDetail.RcvdQty - dbo.VendRcvdDetail.Wastage - ISNULL(dbo.VendRcvdDetail.RcvRepairQty, 0) 
                      - dbo.VendRcvdDetail.IssQty AS IssuableQty, dbo.VendReceived.UserID, dbo.VItems1.CompleteItemName AS ItemDescription, dbo.VendReceived.Issuance_RefID, 
                      dbo.VendReceived.ProcessID AS MainProcessID, dbo.VendAssItems.Unit, dbo.VItems1.ForgingWeight, 
                      CASE WHEN VendAssItems.UNIT = 'Kgs' THEN (RcvdWeight - ((RcvdWeight / dbo.VendRcvdDetail.RcvdQty) * (Wastage + LostQty))) 
                      * VendIssdDetail.Rate ELSE VendIssdDetail.Rate * (dbo.VendRcvdDetail.RcvdQty - Wastage - LostQty) END AS RcvdValue, 
                      (CASE WHEN dbo.VendRcvdDetail.RcvdQty = 0 THEN 0 ELSE RcvdWeight / dbo.VendRcvdDetail.RcvdQty END) * dbo.VendRcvdDetail.LostQty AS LostQtyWeight, 
                      (CASE WHEN dbo.VendRcvdDetail.RcvdQty = 0 THEN 0 ELSE RcvdWeight / dbo.VendRcvdDetail.RcvdQty END) * dbo.VendRcvdDetail.Wastage AS WasteQtyWeight, 
                      dbo.VendIssdDetail.Rate AS IssRate, CAST(CONVERT(VARCHAR(50), dbo.VendReceived.DT, 6) AS DATETIME) AS OnlyDT, dbo.Processes.BillingProcessID, 
                      dbo.Makers.VenderName, dbo.Processes.Code, dbo.Processes.Description, dbo.VItems1.ItemName, dbo.VItems1.ItemSize, dbo.VItems1.SizeUnit, 
                      dbo.VItems1.TipSize, dbo.VendIssued.RecieptID AS MainRecieptID, dbo.VendReceived.EmpID, 
                      dbo.Employees.name + ' ' + dbo.Employees.Rel + ' ' + dbo.Employees.fname AS EmployeeName, dbo.ItemProcesses.SNO AS ItemSNo, 
                      ItemBillingProcess.SNO AS BillingProcessSNo, dbo.VendReceived.EntryID AS ReceivedEntryID, dbo.VendRcvdDetail.EntryID, dbo.VendRcvdDetail.RefID, 
                      dbo.VendRcvdDetail.ItemCode, dbo.VendRcvdDetail.RecieptID, dbo.VendRcvdDetail.RcvdQty, dbo.VendRcvdDetail.Wastage, dbo.VendRcvdDetail.Rate, 
                      dbo.VendRcvdDetail.LotNo, dbo.VendRcvdDetail.ReqAuth, dbo.VendRcvdDetail.RcvRepairQty, dbo.VendRcvdDetail.IssRepairQty, dbo.VendRcvdDetail.NextProcessID, 
                      dbo.VendRcvdDetail.LostQty, dbo.VendRcvdDetail.OrderNo, dbo.VendRcvdDetail.CountedBy, dbo.VendRcvdDetail.Issue_RefID, dbo.VendRcvdDetail.ProcessID, 
                      dbo.VendRcvdDetail.RcvdWeight, dbo.VendRcvdDetail.RepairAmt, dbo.VendRcvdDetail.Opening_RefID, dbo.VendRcvdDetail.ReWorkQty, 
                      dbo.VendRcvdDetail.ReWorkLot, dbo.VendRcvdDetail.Repair_RefID, dbo.VendRcvdDetail.Insp_EmpID, dbo.VendRcvdDetail.Audited, dbo.VendRcvdDetail.IssQty, 
                      dbo.VendAssItems.Rate AS VAIRate
                      ,VendIssdDetail.Rate * (dbo.VendRcvdDetail.RcvdQty) AS RcvdValue_For_Billing
FROM         dbo.VendReceived INNER JOIN
                      dbo.VendRcvdDetail ON dbo.VendReceived.EntryID = dbo.VendRcvdDetail.RefID INNER JOIN
                      dbo.VItems1 ON dbo.VendRcvdDetail.ItemCode = dbo.VItems1.ItemID 
					  LEFT JOIN FCustomerOrders ON VendRcvdDetail.OrderNo=FCustomerOrders.OrderNo
                      LEFT OUTER JOIN dbo.VendAssItems ON dbo.VendRcvdDetail.ItemCode = dbo.VendAssItems.ItemID AND dbo.VendReceived.VendID = dbo.VendAssItems.VendID AND dbo.VendRcvdDetail.ProcessID = dbo.VendAssItems.ProcessID  AND dbo.FCustomerOrders.CustCode=dbo.VendAssItems.CustCode
                      INNER JOIN dbo.VendIssdDetail ON dbo.VendIssdDetail.EntryID = dbo.VendRcvdDetail.Issue_RefID INNER JOIN
                      dbo.Processes ON dbo.VendRcvdDetail.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
                      dbo.ItemProcesses ON dbo.VendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID AND 
                      dbo.VendRcvdDetail.ProcessID = dbo.ItemProcesses.ProcessID LEFT OUTER JOIN
                      dbo.ItemProcesses AS ItemBillingProcess ON dbo.Processes.BillingProcessID = ItemBillingProcess.ProcessID AND 
                      dbo.VendRcvdDetail.ItemCode = ItemBillingProcess.ItemID INNER JOIN
                      dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID INNER JOIN
                      dbo.VendIssued ON dbo.VendIssdDetail.RefID = dbo.VendIssued.EntryID LEFT OUTER JOIN
                      dbo.Employees ON dbo.VendReceived.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                          (SELECT     VRD_From_RefID, SUM(SplitQty) AS SplitQtyForRcvdQty
                             FROM         dbo.LotTransferDetails
                             GROUP BY VRD_From_RefID) AS TSplitQtyForRcvdQty ON dbo.VendRcvdDetail.EntryID = TSplitQtyForRcvdQty.VRD_From_RefID
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER OFF;
GO
-- ====================================================================================================
-- Performance Indexes & Optimized VVendReceivingList View
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_MakerPostedBillsDetail_Receivings_VRDRefID' AND object_id = OBJECT_ID(N'dbo.MakerPostedBillsDetail_Receivings'))
    CREATE NONCLUSTERED INDEX IX_MakerPostedBillsDetail_Receivings_VRDRefID
    ON dbo.MakerPostedBillsDetail_Receivings (VRD_RefID) INCLUDE (EntryID, MPB_RefID);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_DispatchListDetail_VRD_VRDRefID' AND object_id = OBJECT_ID(N'dbo.DispatchListDetail_VRD'))
    CREATE NONCLUSTERED INDEX IX_DispatchListDetail_VRD_VRDRefID
    ON dbo.DispatchListDetail_VRD (VRD_RefID) INCLUDE (Qty, DLDC_RefID);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_LotTransferDetails_Type_VRDFromRefID' AND object_id = OBJECT_ID(N'dbo.LotTransferDetails'))
    CREATE NONCLUSTERED INDEX IX_LotTransferDetails_Type_VRDFromRefID
    ON dbo.LotTransferDetails (Type, VRD_From_RefID);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_VendIssdDetail_RcvdRefID' AND object_id = OBJECT_ID(N'dbo.VendIssdDetail'))
    CREATE NONCLUSTERED INDEX IX_VendIssdDetail_RcvdRefID
    ON dbo.VendIssdDetail (Rcvd_RefID);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_VendRcvdDetail_IssueRefID_RcvdQty' AND object_id = OBJECT_ID(N'dbo.vendRcvdDetail'))
    CREATE NONCLUSTERED INDEX IX_VendRcvdDetail_IssueRefID_RcvdQty
    ON dbo.vendRcvdDetail (Issue_RefID) INCLUDE (RcvdQty);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_TransferredToReadyFinishLotsDetail_VRDRefID_Inc' AND object_id = OBJECT_ID(N'dbo.TransferredToReadyFinishLotsDetail'))
    CREATE NONCLUSTERED INDEX IX_TransferredToReadyFinishLotsDetail_VRDRefID_Inc
    ON dbo.TransferredToReadyFinishLotsDetail (VRD_RefID) INCLUDE (Qty, RefID, EntryID);
GO

CREATE OR ALTER VIEW [dbo].[VVendReceivingList]
AS
SELECT
    dbo.VendReceived.EntryID,
    dbo.VendReceived.VendID,
    dbo.VendReceived.DT,
    dbo.VendReceived.UserID,
    dbo.VendReceived.ProcessID,
    dbo.vendRcvdDetail.RecieptID,
    dbo.vendRcvdDetail.ItemCode,
    dbo.vendRcvdDetail.RcvdQty,
    dbo.vendRcvdDetail.Wastage,
    dbo.vendRcvdDetail.LostQty,
    dbo.Makers.VenderName,
    dbo.Makers.VendID1,
    CAST(CONVERT(varchar(10), dbo.VendReceived.DT, 1) AS datetime) AS OnlyDT,
    dbo.vendRcvdDetail.ReqAuth,
    dbo.VendReceived.Issuance_RefID,
    dbo.Processes.Description,
    dbo.ItemProcesses.Scanning,
    dbo.vendRcvdDetail.LotNo,
    dbo.vendRcvdDetail.NextProcessID,
    dbo.vendRcvdDetail.IssQty,
    dbo.vendRcvdDetail.EntryID AS VRD_EntryID,
    dbo.vendRcvdDetail.Opening_RefID,
    dbo.Items.CatID,
    dbo.vendRcvdDetail.OrderNo,
    dbo.VendIssued.MasterPONo,
    dbo.vendRcvdDetail.ReWorkLot,
    FOrderItems.CompItemCode,
    dbo.vendRcvdDetail.ReWorkQty,
    dbo.FCustomerOrders.CustCode,
    dbo.Items.ItemName,
    dbo.Items.ItemSize,
    dbo.Items.SizeUnit,
    dbo.Items.Type,
    dbo.Items.GroupID,
    dbo.ItemGroups.Description AS ItemGroup,
    dbo.VendReceived.EmpID,
    T1.VRD_From_RefID,
    dbo.VendIssued.DT AS IssDT,
    dbo.VendIssdDetail.IssQty AS Issuance_IssQty,
    dbo.VendIssdDetail.RcvdQty AS Issuance_RcvdQty,
    TEmp.Empoloyees,
    TDL.VRD_RefID,
    dbo.VendIssdDetail.ReturnDT,
    dbo.MakerPostedBillsDetail_Receivings.EntryID AS MPB_D_EntryID,
    dbo.MakerPostedBills.BillNo,
    dbo.FCustomerOrders.InternalRefNo,
    FOrderItems.OrderQty,
    dbo.VendIssued.Closed,
    dbo.VItems_Complaints.ItemID AS ComplaintItemID,
    dbo.Lots_List.Batch_No,
    dbo.Lots_List.Mill_Certificate_No,
    dbo.Items.TipSize,
    dbo.VendReceived.EntryDT,
    dbo.Employees.Phone1,
    dbo.VHubSupervisors.Hub_Name,
    dbo.VHubSupervisors.Supervisors,
    ISNULL(TDL.DispatchQty, 0) AS DispatchQty,
    ISNULL(TTRF.StoreTransferQty, 0) AS StoreTransferQty,
    CASE WHEN TLC.LotNo IS NOT NULL THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsLotClosed,
    dbo.VendIssued.BillingDays,
    dbo.VendIssdDetail.Rate,
    TLotDispatch.DispatchListNo,
    TTRFLD.TTRFD_EntryID,
    TRunLot.Lot_Current_Process,
    TTotalRcvd.Total_Rcvd_Qty,
    TTRFLD.Shelf_RefID,
    TTRFLD.StoreName,
    TTRFLD.RackNo,
    TTRFLD.ShelfNo
FROM dbo.VendReceived
INNER JOIN dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID
INNER JOIN dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID
INNER JOIN dbo.Processes ON dbo.VendReceived.ProcessID = dbo.Processes.ProcessID
INNER JOIN dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID
LEFT OUTER JOIN dbo.Employees ON dbo.VendReceived.EmpID = dbo.Employees.empid
LEFT OUTER JOIN dbo.Lots_List ON dbo.vendRcvdDetail.LotNo = dbo.Lots_List.LotNo
LEFT OUTER JOIN dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo
LEFT OUTER JOIN dbo.VItems_Complaints ON dbo.Items.ItemID = dbo.VItems_Complaints.ItemID
LEFT OUTER JOIN dbo.MakerPostedBillsDetail_Receivings ON dbo.vendRcvdDetail.EntryID = dbo.MakerPostedBillsDetail_Receivings.VRD_RefID
LEFT OUTER JOIN dbo.MakerPostedBills ON dbo.MakerPostedBillsDetail_Receivings.MPB_RefID = dbo.MakerPostedBills.EntryID
LEFT OUTER JOIN dbo.VendIssdDetail ON dbo.vendRcvdDetail.Issue_RefID = dbo.VendIssdDetail.EntryID
LEFT OUTER JOIN dbo.VendIssued ON dbo.VendIssdDetail.RefID = dbo.VendIssued.EntryID
LEFT OUTER JOIN dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID
LEFT OUTER JOIN dbo.ItemProcesses
    ON dbo.Processes.ProcessID = dbo.ItemProcesses.ProcessID
   AND dbo.vendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID
   AND dbo.VendReceived.ProcessID = dbo.ItemProcesses.ProcessID
LEFT OUTER JOIN dbo.Lots_Closed AS TLC ON dbo.vendRcvdDetail.LotNo = TLC.LotNo
LEFT OUTER JOIN dbo.ItemProcessGroups ON dbo.vendRcvdDetail.ItemCode = dbo.ItemProcessGroups.ItemID
LEFT OUTER JOIN dbo.ProcessGroupsProcesses
    ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID
   AND dbo.VendReceived.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID
LEFT OUTER JOIN dbo.VHubSupervisors
    ON dbo.ProcessGroupsProcesses.Group_RefID = dbo.VHubSupervisors.GroupID
   AND dbo.ProcessGroupsProcesses.Hub_Name = dbo.VHubSupervisors.Hub_Name
OUTER APPLY (
    SELECT ISNULL(STUFF((
        SELECT ', ' + E.Name
        FROM dbo.VendReceived_Employees AS VRE
        INNER JOIN dbo.Employees AS E ON VRE.EmpID = E.empid
        WHERE VRE.VR_RefID = dbo.VendReceived.EntryID
        FOR XML PATH(''), TYPE
    ).value('.', 'NVARCHAR(MAX)'), 1, 2, ''), '') AS Empoloyees
) AS TEmp
OUTER APPLY (
    SELECT foi.CompItemCode, SUM(foi.Qty) AS OrderQty
    FROM dbo.VFOrderItems AS foi
    WHERE foi.OrderNo = dbo.vendRcvdDetail.OrderNo
      AND foi.CompItemCode = dbo.vendRcvdDetail.ItemCode
    GROUP BY foi.CompItemCode
) AS FOrderItems
OUTER APPLY (
    SELECT TOP (1) ltd.VRD_From_RefID
    FROM dbo.LotTransferDetails AS ltd
    WHERE ltd.Type = 1
      AND ltd.VRD_From_RefID = dbo.vendRcvdDetail.EntryID
) AS T1
OUTER APPLY (
    SELECT dld.VRD_RefID, SUM(dld.Qty) AS DispatchQty
    FROM dbo.DispatchListDetail_VRD AS dld
    WHERE dld.VRD_RefID = dbo.vendRcvdDetail.EntryID
    GROUP BY dld.VRD_RefID
) AS TDL
OUTER APPLY (
    SELECT MAX(dl.DispatchListNo) AS DispatchListNo
    FROM dbo.vendRcvdDetail AS vrd2
    INNER JOIN dbo.DispatchListDetail_VRD AS dld2 ON vrd2.EntryID = dld2.VRD_RefID
    INNER JOIN dbo.DispatchListDetail_Inners AS dldi ON dld2.DLDC_RefID = dldi.EntryID
    INNER JOIN dbo.DispatchListDetails_Adv AS dlda ON dldi.RefID = dlda.EntryID
    INNER JOIN dbo.DispatchList AS dl ON dlda.RefID = dl.EntryID
    WHERE vrd2.LotNo = dbo.vendRcvdDetail.LotNo
) AS TLotDispatch
OUTER APPLY (
    SELECT
        MAX(trf.EntryID) AS TTRFD_EntryID,
        MAX(pl.Shelf_RefID) AS Shelf_RefID,
        MAX(pl.StoreName) AS StoreName,
        MAX(pl.ShelfNo) AS ShelfNo,
        MAX(pl.RackNo) AS RackNo
    FROM dbo.vendRcvdDetail AS vrd3
    INNER JOIN dbo.TransferredToReadyFinishLotsDetail AS trf ON vrd3.EntryID = trf.VRD_RefID
    INNER JOIN dbo.TransferredToReadyFinishLots AS trfh ON trf.RefID = trfh.EntryID
    LEFT OUTER JOIN dbo.VRcvItemsSimpleDetail_Placement AS pl ON trfh.EntryID = pl.TTRFLD_RefID
    WHERE vrd3.LotNo = dbo.vendRcvdDetail.LotNo
) AS TTRFLD
OUTER APPLY (
    SELECT SUM(trf2.Qty) AS StoreTransferQty
    FROM dbo.TransferredToReadyFinishLotsDetail AS trf2
    WHERE trf2.VRD_RefID = dbo.vendRcvdDetail.EntryID
) AS TTRF
OUTER APPLY (
    SELECT SUM(vrd4.RcvdQty) AS Total_Rcvd_Qty
    FROM dbo.vendRcvdDetail AS vrd4
    WHERE dbo.vendRcvdDetail.Issue_RefID <> 0
      AND vrd4.Issue_RefID = dbo.vendRcvdDetail.Issue_RefID
) AS TTotalRcvd
OUTER APPLY (
    SELECT TOP (1) rl.Description AS Lot_Current_Process
    FROM dbo.VRunningLots_Simple_Main AS rl
    WHERE TLC.LotNo IS NULL
      AND dbo.vendRcvdDetail.LotNo <> '0'
      AND rl.LotNo = dbo.vendRcvdDetail.LotNo
    ORDER BY rl.SNO DESC
) AS TRunLot
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS OFF;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[MakerBilling_RcvingWise_SP]') AND type IN (N'P'))
BEGIN
    DROP PROCEDURE [dbo].[MakerBilling_RcvingWise_SP];
END
GO
CREATE PROCEDURE [dbo].[MakerBilling_RcvingWise_SP] (@MakerID AS INT=0,@DTFrom AS DATETIME,@DTTo AS DATETIME,@CatID AS VARCHAR(255),@ProcessID AS INT=0,@MasterPONo VARCHAR(50)='')
AS
BEGIN

CREATE TABLE #myTBL (CatID VARCHAR(50))
CREATE TABLE #Processes(ProcessID INT)
IF @ProcessID=0 
	INSERT INTO #Processes SELECT ProcessID FROM Processes
ELSE
	INSERT INTO #Processes SELECT ProcessID FROM Processes WHERE ProcessID=@ProcessID
	
DECLARE @myQuery AS VARCHAR(1000)

IF @CatID='0' 
	INSERT INTO #myTBL SELECT CatID FROM ItemCatagories
ELSE
	BEGIN	
		SET @myQuery='INSERT INTO #myTBL(CatID) SELECT CatID FROM ItemCatagories WHERE CatID IN(' + @CatID +')'
		EXEC(@myQuery)
	END
	
SELECT Makers.VendID,Makers.VendID1,Makers.VenderName,VendIssued.EntryID,VendIssued.RecieptID,Vendissued.DT,VendIssued.ItemID,TabIssd.IssQty,TabIssd.Rate,TempAdvance,TabRcvd.RcvdQty ,RcvdQtyUnAuth,RcvdWeight,
RcvdWeightUnAuth,RcvdValue,RcvdValueUnAuth
--,(TabRcvd.RcvdQty+RcvdQtyUnAuth)/CAST(TabIssd.IssQty AS FLOAT)*100 AS PercentRcvd
,100 AS PercentRcvd
,TabRcvd.RepairAmt,ItemName,ItemNameUrdu,Wastage,Accounts.Balance As AccBalance,TabRcvd.OrderNo,
Issue_RefID,TabRcvd.EntryID AS RcvDetailEntryID,TabRcvd.RecieptID AS RcvRecieptID,TabRcvd.LotNo,
BillingProcRcvdQty-ISNULL(WastageQtyFromRepair,0) AS BillingProcRcvdQty,BillingProcAmount-(ISNULL(WastageQtyFromRepair,0)*TabIssd.Rate) AS BillingProcAmount
--BillingProcRcvdQty-ISNULL(WastageQtyFromRepair,0) AS BillingProcRcvdQty,BillingProcAmount-ISNULL(WastageQtyFromRepair*Rate,0) AS BillingProcAmount
--TabRcvd.RcvdQty-ISNULL(ReWorkQty,0)-ISNULL(WastageQtyFromRepair,0) AS BillingProcRcvdQty,((TabRcvd.RcvdQty-ISNULL(ReWorkQty,0)-ISNULL(WastageQtyFromRepair,0))*Rate) AS BillingProcAmount
,OnlyDT,TabRcvd.ProcessID,Processes.Description,
CatID,TabRcvd.MasterPONo,MasterRecieptID,MainIssuanceEntryID,LotClearDT
,WastageQtyFromRepair,WastageQtyFromRepair*VendAssItems.Rate AS WastageValueFromRepair,RcvDT,ItemGroups.Description AS ItemGroupName,Audited,BillQtyDirect,BillQtyInDirect,FCustomerOrders.CustCode
,VendIssued.BillingDays,TRunningLots.Lot_Current_Process
,FCustomerOrders.InternalRefNo
FROM VendIssued
LEFT OUTER JOIN VendIssdDetail TabIssd ON VendIssued.EntryID=TabIssd.RefID
LEFT OUTER JOIN (SELECT VVendRcvdDetail.EntryID,Issuance_RefID,Issue_RefID,OrderNo,0 AS Not_Available_For_Billing
					--,CASE WHEN ReqAuth=0 THEN RcvdQty ELSE 0 END +ISNULL(SplitQtyForRcvdQty,0) AS RcvdQty
					,CASE WHEN ReqAuth=0 THEN RcvdQty ELSE 0 END AS RcvdQty
					,CASE WHEN ReqAuth=1 THEN RcvdQty ELSE 0 END AS RcvdQtyUnAuth,
					CASE WHEN ReqAuth=0 THEN RcvdWeight ELSE 0 END AS RcvdWeight,CASE WHEN ReqAuth=1 THEN RcvdWeight ELSE 0 END AS RcvdWeightUnAuth,
					CASE WHEN ReqAuth=0 THEN RcvdValue_For_Billing ELSE 0 END AS RcvdValue,CASE WHEN ReqAuth=1 THEN RcvdValue_For_Billing ELSE 0 END AS RcvdValueUnAuth,RepairAmt AS RepairAmt
,Wastage,VVendRcvdDetail.LotNo,VVendRcvdDetail.RecieptID,ISNULL(BillQtyDirect,0)+ISNULL(BillQtyInDirect,0) AS BillingProcRcvdQty,(ISNULL(BillQtyDirect,0)+ISNULL(BillQtyInDirect,0))*IssRate AS BillingProcAmount,OnlyDT,VVendRcvdDetail.ProcessID,MasterPONo,TMasters.RecieptID AS MasterRecieptID,MainIssuanceEntryID,LotClearDT,DT AS RcvDT,ReWorkQty,Audited,BillQtyDirect,BillQtyInDirect
FROM VVendRcvdDetail 
LEFT OUTER JOIN(SELECT VRD_From_RefID,SUM(SplitQty) AS SplitQtyForRcvdQty FROM LotTransferDetails GROUP BY VRD_From_RefID) TSplitQtyForRcvdQty ON VVendRcvdDetail.EntryID=TSplitQtyForRcvdQty.VRD_From_RefID
/*INNER JOIN
(SELECT LotNo,ProcessID,MAX(DT) AS LotClearDT,SUM(BillingProcRcvdQty) AS BillingProcRcvdQty1 FROM(
SELECT LotNo,VendRcvdDetail.ProcessID,DT,RcvdQty-ISNULL(ReWorkQty,0)-ISNULL(Wastage,0) AS BillingProcRcvdQty FROM VendRcvdDetail INNER JOIN VendReceived ON VendReceived.EntryID=VendRcvdDetail.RefID WHERE (VendID=@MakerID OR @MakerID=0) AND ReqAuth=0
UNION ALL
SELECT VRD_From.LotNo,VRD_Lots.ProcessID,VendReceived.DT,VRD_Lots.RcvdQty-ISNULL(VRD_Lots.ReWorkQty,0) AS BillingProcRcvdQty FROM LotTransferDetails
	INNER JOIN VendRcvdDetail VRD_From ON LotTransferDetails.VRD_From_RefID=VRD_From.EntryID
	INNER JOIN VendRcvdDetail VRD_To ON LotTransferDetails.VRD_To_RefID=VRD_To.EntryID
	INNER JOIN VendRcvdDetail VRD_Lots ON VRD_To.LotNo=VRD_Lots.LotNo
	INNER JOIN VendReceived ON VRD_Lots.RefID=VendReceived.EntryID
	WHERE VRD_Lots.ReqAuth=0 AND Type=1 --AND VRD_To.ProcessID <> VendRcvdDetail.ProcessID
	) TBilling GROUP BY LotNo,ProcessID
) TBillProc ON VVendRcvdDetail.BillingProcessID=TBillProc.ProcessID AND VVendRcvdDetail.LotNo=TBillProc.LotNo*/

INNER JOIN(SELECT LotNo,VendRcvdDetail.ProcessID,MAX(DT) AS LotClearDT,SUM(RcvdQty-ISNULL(ReWorkQty,0)-ISNULL(Wastage,0)) AS BillQtyDirect FROM VendRcvdDetail INNER JOIN VendReceived  ON VendReceived.EntryID=VendRcvdDetail.RefID GROUP BY LotNo,VendRcvdDetail.ProcessID) TBillQtyDirect ON VVendRcvdDetail.LotNo=TBillQtyDirect.LotNo AND VVendRcvdDetail.BillingProcessID=TBillQtyDirect.ProcessID
LEFT OUTER JOIN(SELECT VRD_From.LotNo,VRD_Lots.ProcessID,SNo,SUM(VRD_Lots.RcvdQty-ISNULL(VRD_Lots.ReWorkQty,0)) AS BillQtyInDirect FROM LotTransferDetails
	INNER JOIN VendRcvdDetail VRD_From ON LotTransferDetails.VRD_From_RefID=VRD_From.EntryID
	INNER JOIN VendRcvdDetail VRD_To ON LotTransferDetails.VRD_To_RefID=VRD_To.EntryID
	INNER JOIN VendRcvdDetail VRD_Lots ON VRD_To.LotNo=VRD_Lots.LotNo
	INNER JOIN VendReceived ON VRD_Lots.RefID=VendReceived.EntryID
	INNER JOIN ItemProcesses ON VRD_From.ProcessID=ItemProcesses.ProcessID AND ItemProcesses.ItemID=VRD_From.ItemCode 
	WHERE VRD_Lots.ReqAuth=0 AND Type=1 GROUP BY VRD_From.LotNo,VRD_Lots.ProcessID,SNo) TBillQtyInDirect ON VVendRcvdDetail.LotNo=TBillQtyInDirect.LotNo AND VVendRcvdDetail.BillingProcessID=TBillQtyInDirect.ProcessID AND (TBillQtyInDirect.SNo>VVendRcvdDetail.ItemSNo)

LEFT OUTER JOIN (SELECT LotNo,MIN(EntryID) AS MinEntryID FROM VendRcvdDetail GROUP BY LotNo) TMinLot ON VVendRcvdDetail.LotNo=TMinLot.LotNo
LEFT OUTER JOIN (SELECT VendIssued.EntryID AS MainIssuanceEntryID,VendRcvdDetail.EntryID,MasterPONo,VendIssued.RecieptID FROM VendIssued INNER JOIN VendIssdDetail ON VendIssdDetail.RefID=VendIssued.EntryID INNER JOIN VendRcvdDetail ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID) TMasters
	ON TMinLot.MinEntryID=TMasters.EntryID

WHERE (VendID=@MakerID OR @MakerID=0) AND OnlyDT BETWEEN @DTFrom AND @DTTo  --AND ReWorkLot=0
			) TabRcvd ON VendIssued.EntryID=TabRcvd.Issuance_RefID AND TabIssd.EntryID=TabRcvd.Issue_RefID
LEFT OUTER JOIN (SELECT Issuance_RefID,SUM(Amount) AS TempAdvance FROM MakerTemporaryLoans WHERE ISNULL(GroupID,0)=0 OR GroupID IN(SELECT EntryID FROM MakerTemporaryLoansGroup WHERE Active=1) 
																	GROUP BY Issuance_RefID) TabTemp ON VendIssued.EntryID=TabTemp.Issuance_RefID

LEFT OUTER JOIN (SELECT VRD_RefID_ChargeTo,SUM(Qty) AS WastageQtyFromRepair FROM VMakerRepair_BIlling WHERE ShowInBilling=0 AND ItemSNo>BillingProcessSNo AND BillingProcessSNo IS NOT NULL GROUP BY VRD_RefID_ChargeTo) TMakerWastage ON TabRcvd.EntryID=TMakerWastage.VRD_RefID_ChargeTo
INNER JOIN Items ON VendIssued.ItemID=Items.ItemID
INNER JOIN ItemGroups ON Items.GroupID=ItemGroups.ID
INNER JOIN Makers ON VendIssued.VendID=Makers.VendID
INNER JOIN Accounts ON Makers.AccNo=Accounts.AccNo
INNER JOIN Processes ON TabRcvd.ProcessID=Processes.ProcessID
INNER JOIN #Processes ON #Processes.ProcessID=TabRcvd.ProcessID
INNER JOIN FCustomerOrders ON TabIssd.OrderNo=FCustomerOrders.OrderNo
OUTER APPLY (
    SELECT TOP 1 vai.Rate
    FROM VendAssItems vai
    WHERE vai.VendID = VendIssued.VendID
      AND vai.ProcessID = VendIssued.ProcessID
      AND vai.ItemID = TabIssd.ItemCode
    ORDER BY
        CASE
            WHEN vai.CustCode = FCustomerOrders.CustCode THEN 0
            WHEN ISNULL(vai.CustCode, '') = '' THEN 1
            ELSE 2
        END
) VendAssItems
LEFT JOIN (SELECT LotNo,MAX(Description) AS Lot_Current_Process FROM VRunningLots_Simple GROUP BY LotNo) TRunningLots ON TabRcvd.LotNo=TRunningLots.LotNo
WHERE (VendIssued.VendID=@MakerID OR @MakerID=0) AND Issue_RefID IS NOT NULL
AND TabRcvd.EntryID NOT IN(SELECT VRD_RefID FROM MakerPostedBillsDetail_Receivings)
AND Items.CatID IN(SELECT CatID FROM #myTBL)
AND TabRcvd.EntryID NOT IN(SELECT VRD_RefID FROM MakerBilling_Receivings_Hidden)
AND TabRcvd.Not_Available_For_Billing=0
AND ((TabRcvd.MasterPONo LIKE '%'+@MasterPONo+'%') OR @MasterPONo='')
AND OnlyDT>='12/1/2019'
--ORDER BY RcvDT
ORDER BY FCustomerOrders.InternalRefNo
--ORDER BY (RcvdQty+RcvdQtyUnAuth)/CAST(TabIssd.IssQty AS FLOAT) *100 DESC
END
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[ProductionOrderReport_WithSet_SP]') AND type IN (N'P'))
BEGIN
    DROP PROCEDURE [dbo].[ProductionOrderReport_WithSet_SP];
END
GO
/****** Object:  StoredProcedure [dbo].[ProductionOrderReportPHF_SP]    Script Date: 03/10/2014 09:45:10 ******/
/*SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER ON
GO*/

CREATE PROCEDURE [dbo].[ProductionOrderReport_WithSet_SP] (@OrderNo AS VARCHAR(255)) AS

BEGIN
	SET ANSI_NULLS ON
	
	SET ARITHABORT ON


	SELECT     dbo.VrptOrders_ForProduction.OrderNo, dbo.VrptOrders_ForProduction.DT, dbo.VrptOrders_ForProduction.TradeTerms, dbo.VrptOrders_ForProduction.CustCode, dbo.VrptOrders_ForProduction.Country, dbo.VrptOrders_ForProduction.PartialShipment, 
                      dbo.VrptOrders_ForProduction.PaymentTerms, dbo.VrptOrders_ForProduction.TransShipment, dbo.VrptOrders_ForProduction.Packaging, dbo.VrptOrders_ForProduction.DeliveryDT, dbo.VrptOrders_ForProduction.BatchNo, 
                      dbo.VrptOrders_ForProduction.CompanyRefID, dbo.VrptOrders_ForProduction.StampDT, dbo.VrptOrders_ForProduction.Quality, dbo.VrptOrders_ForProduction.InternalRefNo, dbo.VrptOrders_ForProduction.OrderRcvdVia, 0 AS ID, 
                      '' AS ItemCode, 0 AS Price, dbo.VrptOrders_ForProduction.Qty, 0 AS InvQty, dbo.VrptOrders_ForProduction.ItemName, dbo.VrptOrders_ForProduction.Description, 
                      dbo.VrptOrders_ForProduction.ItemID, dbo.VrptOrders_ForProduction.CompItemID, dbo.VrptOrders_ForProduction.Curr, dbo.VrptOrders_ForProduction.Unit, dbo.VrptOrders_ForProduction.Name, dbo.VrptOrders_ForProduction.Address, 
                      0 AS CustomPrice, dbo.VrptOrders_ForProduction.CustomDescription, dbo.VrptOrders_ForProduction.ItemSize, dbo.VrptOrders_ForProduction.SizeUnit, dbo.VrptOrders_ForProduction.SteelType, dbo.VrptOrders_ForProduction.Gage, 
                      dbo.VrptOrders_ForProduction.ItemColor, dbo.VrptOrders_ForProduction.BarcodeNo, dbo.VrptOrders_ForProduction.PackingMode, dbo.VrptOrders_ForProduction.MasterCartonL, dbo.VrptOrders_ForProduction.MasterCartonW, 
                      dbo.VrptOrders_ForProduction.MasterCartonH, dbo.VrptOrders_ForProduction.SmallCartonL, dbo.VrptOrders_ForProduction.SmallCartonW, dbo.VrptOrders_ForProduction.SmallCartonH, dbo.VrptOrders_ForProduction.PolyBag, 
                      dbo.VrptOrders_ForProduction.SpecialInstructions, dbo.VrptOrders_ForProduction.StampInstructions, dbo.VrptOrders_ForProduction.PackingInstructions, dbo.VrptOrders_ForProduction.UnitItems, dbo.VrptOrders_ForProduction.CustomerColor, 
                      dbo.VrptOrders_ForProduction.ShippedQty, dbo.VrptOrders_ForProduction.ItemNameUrdu, dbo.VrptOrders_ForProduction.InHand, 0 AS SortNo, dbo.VrptOrders_ForProduction.MaxLotSize, dbo.VrptOrders_ForProduction.FinQuality
                      ,dbo.VrptOrders_ForProduction.Type, TabPO.RecieptID, TabPO.IssQty, TabAdj.AdjQty
                      ,TPTC.PTC
                      ,TProcesses.Processes
                      ,TPOQty.POQty
                      ,TPONo.PONos
                      ,TabPacked.PackQty
                      ,TCartons.Cartons
                      ,TabQC.RcvdQtyQC,TabQC.WastageQC,TabQC.ReWorkQtyQC,TabInsp.RcvdQtyInsp,TabInsp.WastageInsp,TabInsp.ReWorkQtyInsp,ReWorkQtyQCBalance,TotalQtyRcvd,TotalTransferred,ReWorkQtyInspBalance
                      ,TIMR.InitialMakerRcvings
                      ,'' AS DeliveryDTItem,'' AS DeliveryStatus,'' AS StampsItem,'' AS QualityItem,'' AS Remarks
					  ,TPOMN.POMakerName
					  ,VenderName,ReturnDT,'' AS GroupDescription,0 AS GroupID,CompanyName,0 AS FinishedWeight,0 AS SmallBoxPcs,0 AS MasterCartonSmallBoxes
					  ,0 AS MainItem,ItemsSets.Set_ItemID
FROM         dbo.VrptOrders_ForProduction WITH (NOLOCK) 
			LEFT OUTER JOIN Companies WITH (NOLOCK)ON VrptOrders_ForProduction.CompanyRefID=Companies.EntryID 
			LEFT OUTER JOIN ItemsSets WITH (NOLOCK)ON VrptOrders_ForProduction.ItemID=ItemsSets.ItemID
			AND VrptOrders_ForProduction.CompItemID=ItemsSets.Set_ItemID
			LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, RecieptID, IssQty,VenderName,ReturnDT
                            FROM          dbo.VVendIssdDetail WITH (NOLOCK) INNER JOIN
                            (SELECT     MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo AND VendID<>653 GROUP BY OrderNo, ItemCode) TI1 ON dbo.VVendIssdDetail.EntryID=TI1.MinEntryID) TabPO ON dbo.VrptOrders_ForProduction.OrderNo = TabPO.OrderNo AND 
                      dbo.VrptOrders_ForProduction.CompItemID = TabPO.ItemCode 
					  
					  LEFT OUTER JOIN
                      (SELECT     OrderNo, ItemID, SUM(Qty) AS AdjQty
                      FROM          StockOrderAdjustments WITH (NOLOCK) WHERE OrderNo=@OrderNo
                      GROUP BY OrderNo, ItemID) TabAdj ON dbo.VrptOrders_ForProduction.OrderNo = TabAdj.OrderNo AND dbo.VrptOrders_ForProduction.CompItemID = TabAdj.ItemID LEFT OUTER JOIN
                      (SELECT     OrderNo, ItemCode, SUM(Qty) AS PackQty
                      FROM          VDispatchListDetail  WITH (NOLOCK) WHERE OrderNo=@OrderNo
                      GROUP BY OrderNo, ItemCode) TabPacked ON dbo.VrptOrders_ForProduction.OrderNo = TabPacked.OrderNo AND 
                      dbo.VrptOrders_ForProduction.CompItemID = TabPacked.ItemCode 
					  
					  LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(RcvdQty) AS RcvdQtyQC, SUM(Wastage + LostQty) AS WastageQC, SUM(VendRcvdDetailReWorkDetail.Qty) AS ReWorkQtyQC, 
                                                   SUM(VendRcvdDetailReWorkDetail.Qty - VendRcvdDetailReWorkDetail.IssQty) AS ReWorkQtyQCBalance
                            FROM          VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN
                                                   VendRcvdDetailReWorkDetail  WITH (NOLOCK) ON VendRcvdDetail.EntryID = VendRcvdDetailReWorkDetail.VRD_RefID
                            WHERE      ProcessID = 69 AND ReqAuth = 0 AND ReWorkLot=0 AND OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabQC ON dbo.VrptOrders_ForProduction.OrderNo = TabQC.OrderNo AND dbo.VrptOrders_ForProduction.CompItemID = TabQC.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(RcvdQty) AS RcvdQtyInsp, SUM(Wastage + LostQty) AS WastageInsp, SUM(VendRcvdDetailReWorkDetail.Qty) AS ReWorkQtyInsp,
			SUM(VendRcvdDetailReWorkDetail.Qty - VendRcvdDetailReWorkDetail.IssQty) AS ReWorkQtyInspBalance
                            FROM          VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN
                                                   VendRcvdDetailReWorkDetail  WITH (NOLOCK) ON VendRcvdDetail.EntryID = VendRcvdDetailReWorkDetail.VRD_RefID
                            WHERE      ProcessID = 65 AND ReqAuth = 0 AND ReWorkLot=0 AND OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabInsp ON dbo.VrptOrders_ForProduction.OrderNo = TabInsp.OrderNo AND dbo.VrptOrders_ForProduction.CompItemID = TabInsp.ItemCode LEFT OUTER JOIN
		(SELECT VendRcvdDetail.OrderNo,VendRcvdDetail.ItemCode,SUM(VendRcvdDetail.RcvdQty) AS TotalQtyRcvd FROM VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN VendIssdDetail  WITH (NOLOCK) ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID 
			WHERE ISNULL(VendIssdDetail.LotNo,'0')='0' AND VendRcvdDetail.OrderNo=@OrderNo--VendRcvdDetail.EntryID IN(SELECT MIN(EntryID) FROM VendRcvdDetail WHERE ReWorkLot=0)  
			GROUP BY VendRcvdDetail.OrderNo,VendRcvdDetail.ItemCode) TTotalRcvd ON dbo.VrptOrders_ForProduction.OrderNo = TTotalRcvd.OrderNo AND dbo.VrptOrders_ForProduction.CompItemID = TTotalRcvd.ItemCode LEFT OUTER JOIN
		(SELECT OrderNo,ItemCode,SUM(Qty) AS TotalTransferred FROM TransferredToReadyFinishLotsDetail  WITH (NOLOCK) INNER JOIN VendRcvdDetail  WITH (NOLOCK) ON TransferredToReadyFinishLotsDetail.VRD_RefID=VendRcvdDetail.EntryID WHERE OrderNo=@OrderNo
			GROUP BY OrderNo,ItemCode) TTTRF ON dbo.VrptOrders_ForProduction.OrderNo = TTTRF.OrderNo AND dbo.VrptOrders_ForProduction.CompItemID = TTTRF.ItemCode 
			
			
		LEFT OUTER JOIN (SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT ','+LotNo + ' ('+CAST(RcvdQty AS VARCHAR(5)) +')' FROM VendRcvdDetail WITH (NOLOCK) 
	INNER JOIN (SELECT MAX(EntryID) AS MAXEntryID FROM VendRcvdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo GROUP BY LotNo) T1 ON VendRcvdDetail.EntryID=T1.MaxEntryID
	WHERE OrderNo=@OrderNo AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=FOrderItems.CompItemCode  ORDER BY LotNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS PTC
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPTC ON VrptOrders_ForProduction.OrderNo=TPTC.OrderNo AND VrptOrders_ForProduction.ItemID=TPTC.ItemCode
		

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+Description + + ' (' + CONVERT(VARCHAR(50),DT,5) + ') ('  + CAST(RcvdQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) AS VARCHAR(10)) + ')' FROM VendRcvdDetail WITH (NOLOCK) INNER JOIN VendReceived WITH (NOLOCK) ON VendReceived.EntryID=VendRcvdDetail.RefID 
	INNER JOIN Processes ON VendReceived.ProcessID=Processes.ProcessID
	INNER JOIN (SELECT MAX(EntryID) AS MAXEntryID FROM VendRcvdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=FOrderItems.CompItemCode GROUP BY LotNo) T1 ON VendRcvdDetail.EntryID=T1.MAXEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Processes
	FROM FOrderItems WHERE OrderNo=@OrderNo) TProcesses ON VrptOrders_ForProduction.OrderNo=TProcesses.OrderNo AND VrptOrders_ForProduction.ItemID=TProcesses.ItemCode

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,	
(STUFF((SELECT CHAR(13) + CHAR(10)+CAST(IssQty AS VARCHAR(5)) FROM VVendIssdDetail_Simple WITH (NOLOCK) INNER JOIN 
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND ProcessID IN(172,212) 
	AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VVendIssdDetail_Simple.EntryID=T1.MINEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POQty
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOQty ON VrptOrders_ForProduction.OrderNo=TPOQty.OrderNo AND VrptOrders_ForProduction.ItemID=TPOQty.ItemCode
	
LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,	
(STUFF((SELECT CHAR(13) + CHAR(10)+RecieptID FROM VVendIssdDetail_Simple WITH (NOLOCK) INNER JOIN 
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND ProcessID IN(172,212) 
	AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VVendIssdDetail_Simple.EntryID=T1.MINEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS PONos
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPONo ON VrptOrders_ForProduction.OrderNo=TPONo.OrderNo AND VrptOrders_ForProduction.ItemID=TPONo.ItemCode
	
LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,FOrderItems.CompItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+CAST(CartonNo AS VARCHAR(10)) + '(' + CAST(SUM(Qty) AS VARCHAR(10)) + ')' FROM VDispatchListDetail_Adv WITH (NOLOCK) WHERE OrderNo=@OrderNo
	AND VDispatchListDetail_Adv.OrderNo=FOrderItems.OrderNo AND VDispatchListDetail_Adv.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,CartonNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Cartons
	FROM FOrderItems WHERE OrderNo=@OrderNo) TCartons ON VrptOrders_ForProduction.OrderNo=TCartons.OrderNo AND VrptOrders_ForProduction.CompItemID=TCartons.CompItemCode

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+VendRcvdDetail.LotNo+ ' (' + CAST(SUM(VendRcvdDetail.RcvdQty) AS VARCHAR(10)) + ')' FROM VendRcvdDetail WITH (NOLOCK) 
	INNER JOIN VendIssdDetail ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID WHERE VendIssdDetail.LotNo='0' AND VendRcvdDetail.ReWorkLot=0 AND VendRcvdDetail.EntryID NOT IN(SELECT EntryID FROM LotTransferDetails)
		AND VendRcvdDetail.OrderNo=@OrderNo	
		AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=ForderItems.CompItemCode
		GROUP BY VendRcvdDetail.LotNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS InitialMakerRcvings
	FROM FOrderItems WHERE OrderNo=@OrderNo) TIMR ON VrptOrders_ForProduction.OrderNo=TIMR.OrderNo AND VrptOrders_ForProduction.ItemID=TIMR.ItemCode
	
LEFT OUTER JOIN (SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+VenderName FROM VendIssdDetail WITH (NOLOCK) INNER JOIN VendIssued WITH (NOLOCK) ON VendIssued.EntryID=VendIssdDetail.RefID INNER JOIN Makers WITH (NOLOCK) ON Makers.VendID=VendIssued.VendID INNER JOIN
	(SELECT MIN(EntryID) MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE ProcessID IN(172,212) AND VVendIssdDetail_Simple.OrderNo=@OrderNo AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=ForderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VendIssdDetail.EntryID=T1.MinEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POMakerName
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOMN ON VrptOrders_ForProduction.OrderNo=TPOMN.OrderNo AND VrptOrders_ForProduction.ItemID=TPOMN.ItemCode
	WHERE VrptOrders_ForProduction.OrderNo=@OrderNo

END
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[PTC_SP]') AND type IN (N'P'))
BEGIN
    DROP PROCEDURE [dbo].[PTC_SP];
END
GO
CREATE PROCEDURE [dbo].[PTC_SP] (@LotNo AS VARCHAR(50)) AS

BEGIN
--SET ANSI_WARNINGS OFF

DECLARE @RepairGeneratedFrom AS VARCHAR(4000),@RepairType AS VARCHAR(255)


--IF @Repair=0
	BEGIN
	SET @RepairGeneratedFrom=''
	SET @RepairType=''
SELECT     TFOrderItems.OrderNo, TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.DT, 
                      dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.FCustomerOrders.Packaging, dbo.FCustomerOrders.DeliveryDT, 
                      dbo.ItemProcesses.SNO, dbo.ItemProcesses.ProcessID, dbo.Processes.Description, Tab1.RcvdQty, Tab2.LotNo, Tab1.VendID, dbo.Makers.VenderName, Tab1.RcvDT, 
                      TabIss.IssDT, TabMin.MinProcessID, Tab1.Wastage, Tab1.PassQty, dbo.Employees.empid, dbo.Employees.name, Tab1.ReWorkQty, TFOrderItems.CompItemCode, 
                      dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Items.ItemNameUrdu, EmpRcv.name AS RcvEmpName, Tab1.Rate, TMasterPO.MasterPONo
                      ,TSteelBatch.SteelBatchNo
					  --,TForgeBatch.ForgeBatchNo
					  ,TSteelBatch.ForgeBatchNo
					  , TSFRemarks.SFRemarks, TSplit.SplitQty, ISNULL(TSplit.Type, TSplitFrom.SplitTypeFrom) AS SplitType, 
                      TSplit.ToOrderNo, TSplit.ToLotNo, TSplitFrom.FromOrderNo, TSplitFrom.FromLotNo, TSplitFrom.SplitQtyFrom, TSplit.FromItemCode, TSplit.ToItemCode, 
                      TMasterPO.RecieptID, TIssFromSF.LotNo AS IssSFLotNo, TIssFromSF.IssSFRemarks, TIssFromSF.IssSFQty, TLastRcv.LotLastEntryID, 
                      dbo.VFOrderItemsWithShippedQtyItemCodeWise.ShippedQty, ISNULL(dbo.VLotWithPolishingMaker.VenderName, '') AS FromLotPolisher, 
                      ISNULL(dbo.VLotWithFirstProcessOfIssuance.VenderName, '') AS FromLotOriginator, Tab1.RcvTemperValue, TabIss.IssSpecialInstructions, 
                      dbo.FCustomerOrders.InternalRefNo, dbo.ProcessGroups.PGReference, Tab1.ReceivedEntryID, dbo.VendReceived_Employees_F(Tab1.ReceivedEntryID) 
                      AS Employees, TFOrderItems.Quality, dbo.GetAllRepairLots_F(Tab2.LotNo) AS RepairLots, TSplit.LotTransferRemarks, 
                      TSplitFrom.LotTransferRemarks AS LotTransferRemarksFrom, Tab1.UserName, Tab1.MachineName,ProcessGroupsProcesses.Hub_Name,VI_DT,VLotsWithMasterPONo.Batch_No AS VID_Batch_No,VLotsWithMasterPONo.MasterPODT
					  ,TIssFromSF.StoreName,TIssFromSF.Location
					  ,Lots_List.Batch_No AS Lots_List_Batch_No,Lots_List.Reference_LotNo,Lots_List.Mill_Certificate_No,Mill_Certificate_No_From_RM
					  ,Items.HRC_From,Items.HRC_To
					  ,Tab_TTRF.TTRFQty
					  ,Iss_MakerName,Makers.VendID1 
FROM         (SELECT     OrderNo, ItemCode, CompItemCode, Quality, SUM(Qty) AS Qty
                       FROM          dbo.VrptOrders_ForProduction_Simple 
                       GROUP BY OrderNo, ItemCode, CompItemCode, Quality) AS TFOrderItems LEFT OUTER JOIN
                      dbo.VFOrderItemsWithShippedQtyItemCodeWise ON TFOrderItems.OrderNo = dbo.VFOrderItemsWithShippedQtyItemCodeWise.OrderNo AND 
                      TFOrderItems.CompItemCode = dbo.VFOrderItemsWithShippedQtyItemCodeWise.CompItemCode INNER JOIN
                      dbo.Items ON TFOrderItems.CompItemCode = dbo.Items.ItemID INNER JOIN
                      dbo.ItemProcesses ON dbo.Items.ItemID = dbo.ItemProcesses.ItemID INNER JOIN
                      dbo.FCustomerOrders ON TFOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo INNER JOIN
                      dbo.Processes ON dbo.ItemProcesses.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
                      dbo.ItemProcessGroups ON dbo.Items.ItemID = dbo.ItemProcessGroups.ItemID LEFT OUTER JOIN
                      dbo.ProcessGroups ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroups.EntryID LEFT OUTER JOIN
					  ProcessGroupsProcesses ON dbo.ProcessGroups.EntryID=ProcessGroupsProcesses.Group_RefID AND ItemProcesses.ProcessID=ProcessGroupsProcesses.Process_RefID
					  LEFT OUTER JOIN
                          (SELECT DISTINCT OrderNo, ItemCode, LotNo
                             FROM dbo.VendRcvdDetail WHERE LotNo=@LotNo) AS Tab2 ON TFOrderItems.OrderNo = Tab2.OrderNo AND TFOrderItems.CompItemCode = Tab2.ItemCode LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_2.ProcessID,VendRcvdDetail_2.LotNo,VendRcvdDetail_2.Rate,dbo.VendReceived.EmpID, 
                                                   dbo.VendReceived.TemperValue AS RcvTemperValue,VendRcvdDetail_2.RcvdQty,CASE WHEN VendRcvdDetail_2.ReqAuth = 1 THEN 0 ELSE VendRcvdDetail_2.RcvdQty END AS PassQty, 
                                                   dbo.VendReceived.VendID,dbo.VendReceived.DT AS RcvDT,VendRcvdDetail_2.Wastage,VendRcvdDetail_2.ReWorkQty, 
                                                   dbo.VendReceived.EntryID AS ReceivedEntryID, dbo.VendReceived.UserName, dbo.VendReceived.MachineName,VendRcvdDetail_2.EntryID AS VRD_EntryID,VendIssued.DT AS VI_DT,VendIssdDetail.Batch_No AS VID_Batch_No
                             FROM dbo.VendRcvdDetail AS VendRcvdDetail_2 
							 INNER JOIN dbo.VendReceived ON dbo.VendReceived.EntryID = VendRcvdDetail_2.RefID
							 LEFT JOIN VendIssdDetail ON VendRcvdDetail_2.Issue_RefID=VendIssdDetail.EntryID
							 LEFT JOIN VendIssued ON VendIssdDetail.RefID=VendIssued.EntryID
								WHERE VendRcvdDetail_2.LotNo=@LotNo) AS Tab1 ON Tab2.LotNo = Tab1.LotNo AND 
                      dbo.ItemProcesses.ProcessID = Tab1.ProcessID LEFT OUTER JOIN
                          (SELECT     dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID,
                                                   dbo.VendIssued.SpecialInstructions AS IssSpecialInstructions, MIN(dbo.VendIssued.DT) AS IssDT,MIN(VendIssued.VendID) AS Iss_VendID,MIN(Makers.VenderName) AS Iss_MakerName
                             FROM         dbo.VendIssued INNER JOIN
                                                   dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                                                   dbo.VendIssdDetail_MoreDetails ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_MoreDetails.VID_RefID
												   INNER JOIN Makers ON dbo.VendIssued.VendID=Makers.VendID
                             GROUP BY dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssued.SpecialInstructions) AS TabIss ON 
                      Tab2.LotNo = TabIss.LotNo AND dbo.ItemProcesses.ProcessID = TabIss.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_1.LotNo, MIN(VendReceived_1.ProcessID) AS MinProcessID
                             FROM         dbo.VendReceived AS VendReceived_1 INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON VendReceived_1.EntryID = VendRcvdDetail_1.RefID  WHERE VendRcvdDetail_1.LotNo=@LotNo
                             GROUP BY VendRcvdDetail_1.LotNo) AS TabMin ON Tab2.LotNo = TabMin.LotNo LEFT OUTER JOIN
                      dbo.Makers ON Tab1.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                      dbo.Employees ON TabIss.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                      dbo.Employees AS EmpRcv ON Tab1.EmpID = EmpRcv.empid LEFT OUTER JOIN
                          (SELECT     TNest1.LotNo, VendIssued_2.EntryID, VendIssued_2.MasterPONo, VendIssued_2.RecieptID
                             FROM         dbo.VendIssued AS VendIssued_2 INNER JOIN
                                                   dbo.VendIssdDetail AS VendIssdDetail_2 ON VendIssued_2.EntryID = VendIssdDetail_2.RefID INNER JOIN
                                                       (SELECT     LotNo, MIN(Issue_RefID) AS Issue_RefID
                                                          FROM         dbo.VendRcvdDetail AS VendRcvdDetail_7 WHERE LotNo=@LotNo
                                                          GROUP BY LotNo) AS TNest1 ON TNest1.Issue_RefID = VendIssdDetail_2.EntryID) AS TMasterPO ON 
                      Tab2.LotNo = TMasterPO.LotNo LEFT OUTER JOIN
                          (SELECT     dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS SteelBatchNo,MAX(VendRcvdDetailPO.RcvID) AS ForgeBatchNo
								,MAX(MaterialLocationwiseStatus.Mill_Certificate_No) AS Mill_Certificate_No_From_RM
                             FROM         dbo.RawMaterialIssuance INNER JOIN
                                                   dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                   dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
												   INNER JOIN RMID_MLS_Details ON RawMaterialIssuanceDetail.EntryID=RMID_MLS_Details.RMID_RefID
												   INNER JOIN MaterialLocationwiseStatus ON RMID_MLS_Details.MLS_RefID=MaterialLocationwiseStatus.EntryID
												   INNER JOIN VendRcvdDetailPO ON MaterialLocationwiseStatus.Rcvd_RefID=VendRcvdDetailPO.EntryID
                             WHERE     (dbo.RM.GroupID = 1)
                             GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TSteelBatch ON TMasterPO.EntryID = TSteelBatch.VI_RefID LEFT OUTER JOIN
                          /*(SELECT     RawMaterialIssuance_1.VI_RefID, MAX(RawMaterialIssuanceDetail_1.PORefNo) AS ForgeBatchNo
                             FROM         dbo.RawMaterialIssuance AS RawMaterialIssuance_1 INNER JOIN
                                                   dbo.RawMaterialIssuanceDetail AS RawMaterialIssuanceDetail_1 ON RawMaterialIssuance_1.IssNo = RawMaterialIssuanceDetail_1.IssNo INNER JOIN
                                                   dbo.RM AS RM_1 ON RawMaterialIssuanceDetail_1.RMID1 = RM_1.RMID1
                             WHERE     (RM_1.GroupID IN (25, 27, 28, 29, 30))
                             GROUP BY RawMaterialIssuance_1.VI_RefID) AS TForgeBatch ON TMasterPO.EntryID = TForgeBatch.VI_RefID LEFT OUTER JOIN*/
						
                          (SELECT     VendRcvdDetail_6.ProcessID, VendRcvdDetail_6.LotNo, '' AS SFRemarks
                             FROM         dbo.VendRcvdDetail AS VendRcvdDetail_6 INNER JOIN
                                                       (SELECT     VID_RefID
                                                          FROM         dbo.StockOrderOpening_Issuance
                                                          GROUP BY VID_RefID) AS TSOO_I ON TSOO_I.VID_RefID = VendRcvdDetail_6.Issue_RefID) AS TSFRemarks ON Tab2.LotNo = TSFRemarks.LotNo AND
                       Tab1.ProcessID = TSFRemarks.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_5.LotNo, VendRcvdDetail_5.ProcessID, dbo.LotTransferDetails.SplitQty, dbo.LotTransferDetails.Type, 
                                                   dbo.LotTransferDetails.ToOrderNo, VendRcvdDetail_1.LotNo AS ToLotNo, dbo.LotTransferDetails.FromItemCode, dbo.LotTransferDetails.ToItemCode, 
                                                   dbo.LotTransferDetails.LotTransferRemarks
                             FROM         dbo.LotTransferDetails INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_5 ON dbo.LotTransferDetails.VRD_From_RefID = VendRcvdDetail_5.EntryID LEFT OUTER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplit ON 
                      Tab2.LotNo = TSplit.LotNo AND Tab1.ProcessID = TSplit.ProcessID LEFT OUTER JOIN
                          (SELECT     VendRcvdDetail_4.LotNo AS FromLotNo, VendRcvdDetail_4.ProcessID, LotTransferDetails_1.SplitQty AS SplitQtyFrom, 
                                                   LotTransferDetails_1.Type AS SplitTypeFrom, LotTransferDetails_1.FromOrderNo, VendRcvdDetail_1.LotNo, 
                                                   LotTransferDetails_1.LotTransferRemarks
                             FROM         dbo.LotTransferDetails AS LotTransferDetails_1 INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_4 ON LotTransferDetails_1.VRD_From_RefID = VendRcvdDetail_4.EntryID INNER JOIN
                                                   dbo.VendRcvdDetail AS VendRcvdDetail_1 ON LotTransferDetails_1.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplitFrom ON 
                      Tab2.LotNo = TSplitFrom.LotNo AND Tab1.ProcessID = TSplitFrom.ProcessID LEFT OUTER JOIN
                          (SELECT     VendIssued_1.ProcessID, VendIssdDetail_1.LotNo, '' AS IssSFRemarks, VendIssdDetail_1.IssQty AS IssSFQty,TSOO_I_1.StoreName,TSOO_I_1.Location
                             FROM         dbo.VendIssdDetail AS VendIssdDetail_1 INNER JOIN
                                                       (SELECT     VID_RefID,StoreName,Location
                                                          FROM         dbo.StockOrderOpening_Issuance AS StockOrderOpening_Issuance_1
														  LEFT JOIN StockOrderOpening ON StockOrderOpening_Issuance_1.SOO_RefID=StockOrderOpening.EntryID
														  LEFT JOIN VStoreShelfs ON StockOrderOpening.Shelf_RefID=VStoreShelfs.EntryID
                                                          GROUP BY VID_RefID,StoreName,Location) AS TSOO_I_1 ON VendIssdDetail_1.EntryID = TSOO_I_1.VID_RefID INNER JOIN
                                                   dbo.VendIssued AS VendIssued_1 ON VendIssdDetail_1.RefID = VendIssued_1.EntryID) AS TIssFromSF ON Tab2.LotNo = TIssFromSF.LotNo AND 
                      Tab1.ProcessID = TIssFromSF.ProcessID LEFT OUTER JOIN
                          (SELECT     LotNo, MAX(EntryID) AS LotLastEntryID
                             FROM         dbo.VendRcvdDetail AS VendRcvdDetail_3 WHERE LotNo=@LotNo
                             GROUP BY LotNo) AS TLastRcv ON Tab2.LotNo = TLastRcv.LotNo LEFT OUTER JOIN
                      dbo.VLotWithPolishingMaker ON TSplitFrom.FromLotNo = dbo.VLotWithPolishingMaker.LotNo LEFT OUTER JOIN
                      dbo.VLotWithFirstProcessOfIssuance ON TSplitFrom.FromLotNo = dbo.VLotWithFirstProcessOfIssuance.LotNo
					  LEFT OUTER JOIN VLotsWithMasterPONo ON Tab2.LotNo=VLotsWithMasterPONo.LotNO
					  LEFT OUTER JOIN Lots_List ON Tab2.LotNo=Lots_List.LotNo
					  LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, SUM(dbo.TransferredToReadyFinishLotsDetail.Qty) AS TTRFQty
                                FROM            dbo.TransferredToReadyFinishLotsDetail INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.VendRcvdDetail.EntryID
                                WHERE VendRcvdDetail.LotNo=@LotNo GROUP BY dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo ) AS Tab_TTRF ON Tab1.ProcessID = Tab_TTRF.ProcessID AND Tab2.LotNo = Tab_TTRF.LotNo
	WHERE Tab2.LotNo=@LotNo
	
	END
/*ELSE
	BEGIN
	
	SET @RepairGeneratedFrom=dbo.RepairLot_OriginalLots_F(@LotNo)
	SELECT        TFOrderItems.OrderNo, TFOrderItems.ItemCode, TFOrderItems.Qty, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.FCustomerOrders.DT, 
                         dbo.Items.ItemName, dbo.Items.ItemSize, dbo.Items.SizeUnit, dbo.Items.Type, dbo.FCustomerOrders.Packaging, dbo.FCustomerOrders.DeliveryDT, 
                         dbo.RepairTypeProcesses.SeqNo AS SNO, dbo.RepairTypeProcesses.ProcessID, dbo.Processes.Description, Tab1.RcvdQty, Tab2.LotNo, Tab1.VendID, 
                         dbo.Makers.VenderName, Tab1.RcvDT, TabIss.IssDT, TabMin.MinProcessID, Tab1.Wastage, Tab1.PassQty, dbo.Employees.empid, dbo.Employees.name, 
                         Tab1.ReWorkQty, TFOrderItems.CompItemCode, dbo.Processes.Code, dbo.Processes.ProcessNameUrdu, dbo.Items.ItemNameUrdu, 
                         EmpRcv.name AS RcvEmpName, Tab1.Rate, TMasterPO.MasterPONo, TSteelBatch.SteelBatchNo, TForgeBatch.ForgeBatchNo, TSFRemarks.SFRemarks, 
                         TSplit.SplitQty, ISNULL(TSplit.Type, TSplitFrom.SplitTypeFrom) AS SplitType, TSplit.ToOrderNo, TSplit.ToLotNo, TSplitFrom.FromOrderNo, TSplitFrom.FromLotNo, 
                         TSplitFrom.SplitQtyFrom, @RepairGeneratedFrom AS RepairGeneratedFrom, dbo.RepairTypes.RepairType, TLastRcv.LotLastEntryID, 
                         Tab_TTRF.TTRFQty, Tab1.ReceivedEntryID, dbo.VendReceived_Employees_F(Tab1.ReceivedEntryID) AS Employees,'' AS IssEmpID,'' AS IssEmpName,dbo.GetMainLots_Repair_F(@LotNo) AS RepairLotsGenerated
FROM            (SELECT        OrderNo, ItemCode, CompItemCode, SUM(Qty) AS Qty
                           FROM            dbo.FOrderItems
                           GROUP BY OrderNo, ItemCode, CompItemCode) AS TFOrderItems INNER JOIN
                         dbo.Items ON TFOrderItems.CompItemCode = dbo.Items.ItemID INNER JOIN
                         dbo.FCustomerOrders ON TFOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo LEFT OUTER JOIN
                             (SELECT DISTINCT OrderNo, ItemCode, LotNo, Repair_RefID
                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo) AS Tab2 ON TFOrderItems.OrderNo = Tab2.OrderNo AND TFOrderItems.CompItemCode = Tab2.ItemCode INNER JOIN
                         dbo.RepairTypeProcesses ON dbo.RepairTypeProcesses.Repair_RefID = Tab2.Repair_RefID INNER JOIN
                         dbo.Processes ON dbo.RepairTypeProcesses.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         dbo.RepairTypes ON Tab2.Repair_RefID = dbo.RepairTypes.EntryID LEFT OUTER JOIN
                             (SELECT        VendRcvdDetail_2.ProcessID, VendRcvdDetail_2.LotNo, VendRcvdDetail_2.Rate, dbo.VendReceived.EmpID, VendRcvdDetail_2.RcvdQty, 
                                                         CASE WHEN ReqAuth = 1 THEN 0 ELSE RcvdQty END AS PassQty, dbo.VendReceived.VendID, dbo.VendReceived.DT AS RcvDT, 
                                                         VendRcvdDetail_2.Wastage, VendRcvdDetail_2.ReWorkQty, dbo.VendReceived.EntryID AS ReceivedEntryID
                                FROM            dbo.VendRcvdDetail AS VendRcvdDetail_2 INNER JOIN
                                                         dbo.VendReceived ON dbo.VendReceived.EntryID = VendRcvdDetail_2.RefID) AS Tab1 ON Tab2.LotNo = Tab1.LotNo AND 
                         dbo.RepairTypeProcesses.ProcessID = Tab1.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssdDetail.Repair_RefID, 
                                                         MIN(dbo.VendIssued.DT) AS IssDT
                                FROM            dbo.VendIssued INNER JOIN
                                                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                                                         dbo.VendIssdDetail_MoreDetails ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_MoreDetails.VID_RefID WHERE dbo.VendIssdDetail.LotNo=@LotNo
                                GROUP BY dbo.VendIssued.ProcessID, dbo.VendIssdDetail.LotNo, dbo.VendIssdDetail_MoreDetails.EmpID, dbo.VendIssdDetail.Repair_RefID) AS TabIss ON 
                         Tab2.LotNo = TabIss.LotNo AND dbo.RepairTypeProcesses.ProcessID = TabIss.ProcessID LEFT OUTER JOIN
                             (SELECT        VendRcvdDetail_1.LotNo, MIN(VendReceived_1.ProcessID) AS MinProcessID
                                FROM            dbo.VendReceived AS VendReceived_1 INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON VendReceived_1.EntryID = VendRcvdDetail_1.RefID WHERE VendRcvdDetail_1.LotNo=@LotNo
                                GROUP BY VendRcvdDetail_1.LotNo) AS TabMin ON Tab2.LotNo = TabMin.LotNo LEFT OUTER JOIN
                         dbo.Makers ON Tab1.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                         dbo.Employees ON TabIss.EmpID = dbo.Employees.empid LEFT OUTER JOIN
                         dbo.Employees AS EmpRcv ON Tab1.EmpID = EmpRcv.empid LEFT OUTER JOIN
                             (SELECT        TNest1.LotNo, dbo.VendIssued.EntryID, dbo.VendIssued.MasterPONo
                                FROM            dbo.VendIssued INNER JOIN
                                                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID INNER JOIN
                                                             (SELECT        LotNo, MIN(Issue_RefID) AS Issue_RefID
                                                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo
                                                                GROUP BY LotNo) AS TNest1 ON TNest1.Issue_RefID = dbo.VendIssdDetail.EntryID) AS TMasterPO ON 
                         Tab1.LotNo = TMasterPO.LotNo LEFT OUTER JOIN
                             (SELECT        dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS SteelBatchNo
                                FROM            dbo.RawMaterialIssuance INNER JOIN
                                                         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                         dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
                                WHERE        (dbo.RM.GroupID = 20)
                                GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TSteelBatch ON TMasterPO.EntryID = TSteelBatch.VI_RefID LEFT OUTER JOIN
                             (SELECT        dbo.RawMaterialIssuance.VI_RefID, MAX(dbo.RawMaterialIssuanceDetail.PORefNo) AS ForgeBatchNo
                                FROM            dbo.RawMaterialIssuance INNER JOIN
                                                         dbo.RawMaterialIssuanceDetail ON dbo.RawMaterialIssuance.IssNo = dbo.RawMaterialIssuanceDetail.IssNo INNER JOIN
                                                         dbo.RM ON dbo.RawMaterialIssuanceDetail.RMID1 = dbo.RM.RMID1
                                WHERE        (dbo.RM.GroupID IN (25, 27, 28, 29, 30))
                                GROUP BY dbo.RawMaterialIssuance.VI_RefID) AS TForgeBatch ON TMasterPO.EntryID = TForgeBatch.VI_RefID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, dbo.StockOrderOpening.Remarks AS SFRemarks
                                FROM            dbo.StockOrderOpening INNER JOIN
                                                         dbo.StockOrderOpening_Issuance ON dbo.StockOrderOpening.EntryID = dbo.StockOrderOpening_Issuance.SOO_RefID INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.StockOrderOpening_Issuance.VID_RefID = dbo.VendRcvdDetail.Issue_RefID) AS TSFRemarks ON 
                         Tab2.LotNo = TSFRemarks.LotNo AND Tab1.ProcessID = TSFRemarks.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.LotNo, dbo.VendRcvdDetail.ProcessID, dbo.LotTransferDetails.SplitQty, dbo.LotTransferDetails.Type, 
                                                         dbo.LotTransferDetails.ToOrderNo, VendRcvdDetail_1.LotNo AS ToLotNo
                                FROM            dbo.LotTransferDetails INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.LotTransferDetails.VRD_From_RefID = dbo.VendRcvdDetail.EntryID INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplit ON 
                         Tab2.LotNo = TSplit.LotNo AND Tab1.ProcessID = TSplit.ProcessID LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.LotNo AS FromLotNo, dbo.VendRcvdDetail.ProcessID, dbo.LotTransferDetails.SplitQty AS SplitQtyFrom, 
                                                         dbo.LotTransferDetails.Type AS SplitTypeFrom, dbo.LotTransferDetails.FromOrderNo, VendRcvdDetail_1.LotNo
                                FROM            dbo.LotTransferDetails INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.LotTransferDetails.VRD_From_RefID = dbo.VendRcvdDetail.EntryID INNER JOIN
                                                         dbo.VendRcvdDetail AS VendRcvdDetail_1 ON dbo.LotTransferDetails.VRD_To_RefID = VendRcvdDetail_1.EntryID) AS TSplitFrom ON 
                         Tab2.LotNo = TSplitFrom.LotNo AND Tab1.ProcessID = TSplitFrom.ProcessID LEFT OUTER JOIN
                             (SELECT        LotNo, MAX(EntryID) AS LotLastEntryID
                                FROM            dbo.VendRcvdDetail WHERE LotNo=@LotNo
                                GROUP BY LotNo) AS TLastRcv ON Tab2.LotNo = TLastRcv.LotNo LEFT OUTER JOIN
                             (SELECT        dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo, SUM(dbo.TransferredToReadyFinishLotsDetail.Qty) AS TTRFQty
                                FROM            dbo.TransferredToReadyFinishLotsDetail INNER JOIN
                                                         dbo.VendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.VendRcvdDetail.EntryID
                                WHERE VendRcvdDetail.LotNo=@LotNo GROUP BY dbo.VendRcvdDetail.ProcessID, dbo.VendRcvdDetail.LotNo ) AS Tab_TTRF ON Tab1.ProcessID = Tab_TTRF.ProcessID AND 
                         Tab2.LotNo = Tab_TTRF.LotNo
							WHERE Tab2.LotNo=@LotNo
		END	*/
--SET ANSI_WARNINGS ON
END
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF EXISTS (SELECT 1 FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Track_Remaining_Qty_SP]') AND type IN (N'P'))
BEGIN
    DROP PROCEDURE [dbo].[Track_Remaining_Qty_SP];
END
GO
-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE PROCEDURE [dbo].[Track_Remaining_Qty_SP] (@OrderNo VARCHAR(50))
AS
BEGIN
	-- SET NOCOUNT ON added to prevent extra result sets from
	-- interfering with SELECT statements.
	SET NOCOUNT ON;

SELECT FCO.CustCode,FCO.Country,FCO.OrderNO,FOI.CompItemCode,FOI.ItemCode,VItems.ItemName,FOI.Qty AS OrderQty
	,TSOA.SOA_Qty,TRcv.Received_Qty,TShipped.Shipped_Qty,FOI.Qty-ISNULL(TShipped.Shipped_Qty,0) AS Remaining_Qty
	,TMTS.Move_To_Stock_Qty
	,TRR.Rework_Qty,TRR.Rejection_Qty
	,FCO.DT AS OrderDT
	,VItems.InHand
	,TShipped.Shipped_Qty AS ItemShippedQty
	FROM FCustomerOrders FCO
	INNER JOIN FOrderItems FOI ON FCO.OrderNo=FOI.OrderNo
	INNER JOIN VItems ON FOI.CompItemCode=VItems.ItemID

	LEFT JOIN (SELECT OrderNo,ItemID,SUM(Qty) AS SOA_Qty FROM StockOrderAdjustments WHERE OrderNo=@OrderNo GROUP BY OrderNo,ItemID) TSOA ON FOI.OrderNo=TSOA.OrderNo AND FOI.CompItemCode=TSOA.ItemID
	LEFT JOIN (SELECT OrderNo,ItemCode,SUM(RcvdQty) AS Received_Qty FROM VendRcvdDetail 
					INNER JOIN VendReceived ON VendReceived.EntryID=VendRcvdDetail.RefID 
					INNER JOIN VendIssued ON VendReceived.Issuance_RefID=VendIssued.EntryID
					WHERE OrderNo=@OrderNo AND MasterPONo IS NULL GROUP BY OrderNo,ItemCode) TRcv ON FOI.OrderNo=TRcv.OrderNo AND FOI.CompItemCode=TRcv.ItemCode

	LEFT JOIN (SELECT OrderNo,ItemID,SUM(Qty) AS Shipped_Qty FROM VCustomInvoiceItems WHERE OrderNo=@OrderNO GROUP BY OrderNo,ItemID) TShipped ON FOI.OrderNo=TShipped.OrderNo AND FOI.CompItemCode=TShipped.ItemID
	LEFT JOIN (SELECT OrderNo,ItemCode,SUM(TTRFLD.Qty) AS Move_To_Stock_Qty FROM TransferredToReadyFinishLotsDetail TTRFLD
					INNER JOIN vendRcvdDetail VRD ON TTRFLD.VRD_RefID=VRD.EntryID WHERE OrderNo=@OrderNo GROUP BY OrderNo,ItemCode) TMTS ON FOI.OrderNo=TMTS.OrderNo AND FOI.CompItemCode=TMTS.ItemCode
	LEFT JOIN (SELECT OrderNo,ItemCode,SUM(ReWorkQty) AS Rework_Qty,SUM(Wastage) AS Rejection_Qty FROM VendRcvdDetail WHERE OrderNo=@OrderNo GROUP BY OrderNo,ItemCode) TRR ON FOI.OrderNo=TRR.OrderNo AND FOI.CompItemCode=TRR.ItemCode
	WHERE FCO.OrderNo=@OrderNo


    
END
GO
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO



-- =====================================================================
-- Add HalfDayType column to dbo.Leaves (1 = First Half, 2 = Second Half)
-- =====================================================================
IF OBJECT_ID('dbo.Leaves', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('dbo.Leaves', 'HalfDayType') IS NULL
    BEGIN
        ALTER TABLE [dbo].[Leaves] ADD [HalfDayType] TINYINT NULL;
    END
END
GO

-- =====================================================================
-- Add AttendanceMachineReadLog table for IFace machine read auditing
-- =====================================================================
IF OBJECT_ID('dbo.AttendanceMachineReadLog', 'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[AttendanceMachineReadLog] (
        [EntryID]          INT IDENTITY(1,1) NOT NULL CONSTRAINT [PK_AttendanceMachineReadLog] PRIMARY KEY,
        [UserName]         VARCHAR(100) NULL,
        [ClientIPAddress]  VARCHAR(50)  NULL,
        [MachineIPAddress] VARCHAR(50)  NULL,
        [MachineNo]        INT          NULL,
        [ReadStartTime]    DATETIME     NOT NULL,
        [ReadEndTime]      DATETIME     NOT NULL,
        [TotalRecordsRead] INT          NOT NULL CONSTRAINT [DF_AttMachineReadLog_Read] DEFAULT (0),
        [TotalTransferred] INT          NOT NULL CONSTRAINT [DF_AttMachineReadLog_Trans] DEFAULT (0),
        [Remarks]          VARCHAR(500) NULL
    );
END
GO

-- =====================================================================
-- RM Stock Integrity Fixes: VStockRcvd, VStockLedger, VMaterialsForPlacement,
-- UpdateMaterialLocation, and UpdateMaterialLocation_Deletion_SP
-- =====================================================================

CREATE OR ALTER VIEW [dbo].[VStockRcvd]
AS
SELECT
    dbo.VendRcvd.RcvID,
    dbo.VendRcvd.RcvDate,
    dbo.VendRcvdDetailPO.MaterialID,
    dbo.VendRcvd.Description,
    dbo.VVendersAndMakers.AccTitle AS Name,
    ISNULL(dbo.VendRcvdDetailPO.QtyRcvd, 0) - ISNULL(dbo.VendRcvdDetailPO.QtyReturned, 0) + ISNULL(dbo.VendRcvdDetailPO.ExtraQtyRcvd, 0) AS NetQtyRcvd,
    1 AS TransactionType,
    dbo.VendRcvdDetailPO.Rate,
    '' AS StoreRcvdUserName,
    '' AS GateRcvdUserName,
    ISNULL(dbo.VendOrders.IssuanceType, 0) AS IssuanceType,
    ISNULL(dbo.VendOrders.OrderNo, dbo.VendRcvdDetailPO.PORefNo) AS OrderNo,
    dbo.VendRcvdDetailPO.Sheets
FROM dbo.VendRcvdDetailPO
INNER JOIN dbo.VendRcvd
    ON dbo.VendRcvdDetailPO.RcvID = dbo.VendRcvd.RcvID
LEFT OUTER JOIN dbo.VendOrders
    ON dbo.VendRcvdDetailPO.PORefNo = dbo.VendOrders.OrderNo
LEFT OUTER JOIN dbo.VVendersAndMakers
    ON dbo.VendRcvd.VendID = dbo.VVendersAndMakers.AccNo
WHERE (dbo.VendRcvdDetailPO.Checked = 1);
GO

CREATE OR ALTER VIEW [dbo].[VStockLedger]
AS
SELECT
    TransactionID,
    TransactionDate,
    MaterialID,
    Description,
    Reference,
    Quantity,
    TransactionType,
    Rate,
    UserName,
    RecieptID,
    IssuanceType,
    POIssuance,
    Sheets
FROM (
    SELECT
        IssNo AS TransactionID,
        DT AS TransactionDate,
        RMID1 AS MaterialID,
        'Issued to ' + ISNULL(IssdToEmpID, '') + CASE WHEN ISNULL(Remarks, '') <> '' THEN ' ' + Remarks ELSE '' END AS Description,
        CASE
            WHEN ISNULL(VO_OrderNo, '') <> '' THEN AccTitle
            ELSE CASE WHEN ISNULL(IssdToEmpID, '') = '' THEN VenderName ELSE EmpName END
        END AS Reference,
        -Qty AS Quantity,
        0 AS TransactionType,
        0 AS Rate,
        UserName,
        CASE WHEN VI_RefID = 0 THEN VO_OrderNo ELSE RecieptID END AS RecieptID,
        CASE WHEN ForgingGroupID IS NOT NULL THEN CASE WHEN RequiresMaleGrinding = 1 THEN 3 ELSE 2 END ELSE 0 END AS IssuanceType,
        0 AS POIssuance,
        Sheets
    FROM dbo.VMaterialIssued

    UNION ALL

    SELECT
        RcvID,
        RcvDate AS TransactionDate,
        MaterialID,
        Description,
        Name,
        NetQtyRcvd,
        TransactionType,
        Rate,
        StoreRcvdUserName AS UserName,
        OrderNo AS RecieptID,
        IssuanceType,
        0 AS POIssuance,
        Sheets
    FROM dbo.VStockRcvd

    UNION ALL

    SELECT
        OrderNo,
        DT AS TransactionDate,
        RMID1 AS MaterialID,
        'PO Issuance @ ' + CASE IssuanceType WHEN 1 THEN 'Annealing' WHEN 2 THEN 'Machining' WHEN 3 THEN 'Male Grinding' END AS Expr1,
        AccTitle,
        -Qty AS Expr2,
        0 AS TransactionType,
        Rate,
        '' AS UserName,
        OrderNo AS RecieptID,
        IssuanceType,
        1 AS POIssuance,
        0 AS Sheets
    FROM dbo.VVendOrders
    WHERE (IssuanceType <> 0)

    UNION ALL

    SELECT
        OrderNo,
        DT AS TransactionDate,
        MaterialID,
        'Rejection ' AS Description,
        AccTitle,
        -QtyRejected AS Qty,
        0 AS TransactionType,
        Rate,
        UserName,
        RcvID,
        0 AS IssuanceType,
        0 AS POIssuance,
        SheetsRejected
    FROM dbo.VVendRcvdDetailPO_Rejection_Detail
) AS StockLedger;
GO

CREATE OR ALTER VIEW [dbo].[VMaterialsForPlacement]
AS
SELECT
    dbo.VendRcvd.VendID,
    dbo.VendRcvdDetailPO.RcvID,
    dbo.VendRcvdDetailPO.MaterialID,
    dbo.VRMAndItemsUnioned.RMName,
    dbo.VRMAndItemsUnioned.Unit,
    dbo.VendRcvdDetailPO.EntryID,
    ISNULL(TabPlaced.QtyPlaced, 0) AS QtyPlaced,
    dbo.VVendersAndMakers.AccTitle,
    dbo.VendRcvd.RcvDate,
    ISNULL(dbo.VendRcvdDetailPO.QtyRcvd, 0) - ISNULL(TabRej.QtyRejected, 0) + ISNULL(dbo.VendRcvdDetailPO.ExtraQtyRcvd, 0) AS QtyPassed,
    dbo.VendOrderDetail.Qty * dbo.VendOrderDetail.Rate AS Rate,
    dbo.VendRcvdDetailPO.PORefNo,
    dbo.VRMAndItemsUnioned.RMID1,
    dbo.VendRcvdDetailPO.Sheets - ISNULL(TabRej.SheetsRejected, 0) AS Sheets,
    ISNULL(TabPlaced.SheetsPlaced, 0) AS SheetsPlaced,
    TabRej.QtyRejected,
    TabRej.SheetsRejected,
    dbo.VRMAndItemsUnioned.Sample,
    dbo.VendOrderDetail.CCItem,
    dbo.RcvItemsSimpleDetail.EntryID AS RISD_EntryID
FROM dbo.VendRcvd
INNER JOIN dbo.VendRcvdDetailPO
    ON dbo.VendRcvd.RcvID = dbo.VendRcvdDetailPO.RcvID
INNER JOIN dbo.VRMAndItemsUnioned
    ON dbo.VendRcvdDetailPO.MaterialID = dbo.VRMAndItemsUnioned.RMID1
INNER JOIN dbo.VendOrderDetail
    ON dbo.VendRcvdDetailPO.PORefNo = dbo.VendOrderDetail.OrderNo
   AND dbo.VendRcvdDetailPO.MaterialID = dbo.VendOrderDetail.RMID
   AND dbo.VRMAndItemsUnioned.CCItem = dbo.VendOrderDetail.CCItem
INNER JOIN dbo.VendOrders
    ON dbo.VendOrderDetail.OrderNo = dbo.VendOrders.OrderNo
INNER JOIN dbo.VVendersAndMakers
    ON dbo.VendRcvd.VendID = dbo.VVendersAndMakers.AccNo
LEFT OUTER JOIN dbo.RcvItemsSimpleDetail
    ON dbo.VendRcvdDetailPO.EntryID = dbo.RcvItemsSimpleDetail.VRDPO_RefID
LEFT OUTER JOIN (
    SELECT
        m.Rcvd_RefID,
        SUM(ISNULL(m.QtyPlaced, 0)) AS QtyPlaced,
        SUM(ISNULL(m.SheetsPlaced, 0)) AS SheetsPlaced
    FROM dbo.MaterialLocationwiseStatus m
    WHERE NOT EXISTS (
        SELECT 1
        FROM dbo.MaterialMovements mm
        WHERE mm.MLS_To_RefID = m.EntryID
    )
    GROUP BY m.Rcvd_RefID
) AS TabPlaced
    ON dbo.VendRcvdDetailPO.EntryID = TabPlaced.Rcvd_RefID
LEFT OUTER JOIN (
    SELECT
        VRDPO_RefID,
        SUM(QtyRejected) AS QtyRejected,
        SUM(SheetsRejected) AS SheetsRejected
    FROM dbo.VendRcvdDetailPO_Rejection_Detail
    GROUP BY VRDPO_RefID
) AS TabRej
    ON dbo.VendRcvdDetailPO.EntryID = TabRej.VRDPO_RefID
WHERE (dbo.VendRcvd.RcvID NOT IN (SELECT RcvID FROM dbo.RcvIDsToIgnoreForPlacement));
GO

CREATE OR ALTER PROCEDURE [dbo].[UpdateMaterialLocation]
(
    @MaterialID    VARCHAR(50),
    @LocationID    INT,
    @Qty           REAL,
    @Access        BIT         = 0,
    @NewLocationID INT         = 0,
    @UserName      VARCHAR(50) = '',
    @MachineName   VARCHAR(50) = '',
    @Sheets        INT         = 0,
    @PORefNo       VARCHAR(50) = '',
    @DetailEntryID INT         = 0,
    @BatchNo       VARCHAR(50) = '',
    @LotNo         VARCHAR(50) = ''
)
AS
BEGIN
    SET NOCOUNT ON;

    SET @BatchNo       = ISNULL(@BatchNo, '');
    SET @LotNo         = ISNULL(@LotNo, '');
    SET @PORefNo       = ISNULL(@PORefNo, '');
    SET @Sheets        = ISNULL(@Sheets, 0);
    SET @Access        = ISNULL(@Access, 0);
    SET @NewLocationID = ISNULL(@NewLocationID, 0);
    SET @DetailEntryID = ISNULL(@DetailEntryID, 0);

    DECLARE @TargetQty DECIMAL(18, 4) = ROUND(CAST(ISNULL(@Qty, 0) AS DECIMAL(18, 4)), 4);
    DECLARE @TempQty   DECIMAL(18, 4) = 0;
    DECLARE @TempTot   DECIMAL(18, 4) = 0;
    DECLARE @EntryID   INT;
    DECLARE @CurrQty   DECIMAL(18, 4);
    DECLARE @Rcvd_RefID INT;
    DECLARE @RowBatchNo VARCHAR(50);
    DECLARE @RowLotNo   VARCHAR(50);
    DECLARE @RefID     INT;

    IF @TargetQty > 0
    BEGIN
        DECLARE @Cursor_UpdateLocation CURSOR;

        IF @BatchNo = '' AND @LotNo = ''
            SET @Cursor_UpdateLocation = CURSOR LOCAL FAST_FORWARD FOR
                SELECT
                    mls.EntryID,
                    ROUND(CAST(ISNULL(mls.QtyPlaced, 0) AS DECIMAL(18, 4)) - CAST(ISNULL(mls.QtyIssued, 0) AS DECIMAL(18, 4)), 4) AS AvailQty,
                    mls.Rcvd_RefID,
                    ISNULL(mls.BatchNo, ''),
                    ISNULL(mls.LotNo, '')
                FROM dbo.MaterialLocationwiseStatus AS mls WITH (UPDLOCK, ROWLOCK)
                INNER JOIN dbo.VendRcvdDetailPO AS vrdp ON mls.Rcvd_RefID = vrdp.EntryID
                WHERE vrdp.MaterialID = @MaterialID
                  AND mls.Shelf_RefID = @LocationID
                  AND (CAST(ISNULL(mls.QtyPlaced, 0) AS DECIMAL(18, 4)) - CAST(ISNULL(mls.QtyIssued, 0) AS DECIMAL(18, 4))) > 0.0001
                ORDER BY mls.EntryID ASC;
        ELSE
            SET @Cursor_UpdateLocation = CURSOR LOCAL FAST_FORWARD FOR
                SELECT
                    mls.EntryID,
                    ROUND(CAST(ISNULL(mls.QtyPlaced, 0) AS DECIMAL(18, 4)) - CAST(ISNULL(mls.QtyIssued, 0) AS DECIMAL(18, 4)), 4) AS AvailQty,
                    mls.Rcvd_RefID,
                    ISNULL(mls.BatchNo, ''),
                    ISNULL(mls.LotNo, '')
                FROM dbo.MaterialLocationwiseStatus AS mls WITH (UPDLOCK, ROWLOCK)
                INNER JOIN dbo.VendRcvdDetailPO AS vrdp ON mls.Rcvd_RefID = vrdp.EntryID
                WHERE vrdp.MaterialID = @MaterialID
                  AND mls.Shelf_RefID = @LocationID
                  AND ISNULL(mls.BatchNo, '') = @BatchNo
                  AND ISNULL(mls.LotNo, '') = @LotNo
                  AND (CAST(ISNULL(mls.QtyPlaced, 0) AS DECIMAL(18, 4)) - CAST(ISNULL(mls.QtyIssued, 0) AS DECIMAL(18, 4))) > 0.0001
                ORDER BY mls.EntryID ASC;

        OPEN @Cursor_UpdateLocation;
        FETCH NEXT FROM @Cursor_UpdateLocation INTO @EntryID, @CurrQty, @Rcvd_RefID, @RowBatchNo, @RowLotNo;

        WHILE @@FETCH_STATUS = 0 AND @TempTot < @TargetQty
        BEGIN
            IF (@CurrQty > (@TargetQty - @TempTot))
                SET @TempQty = @TargetQty - @TempTot;
            ELSE
                SET @TempQty = @CurrQty;

            IF @TempQty <= 0
                BREAK;

            UPDATE dbo.MaterialLocationwiseStatus
            SET QtyIssued = CAST(ROUND(CAST(ISNULL(QtyIssued, 0) AS DECIMAL(18, 4)) + @TempQty, 4) AS REAL)
            WHERE EntryID = @EntryID;

            IF @DetailEntryID > 0
                INSERT INTO dbo.RMID_MLS_Details (RMID_RefID, MLS_RefID, Qty)
                VALUES (@DetailEntryID, @EntryID, CAST(@TempQty AS REAL));

            IF @Access = 1
            BEGIN
                INSERT INTO dbo.MaterialLocationwiseStatus (Rcvd_RefID, Shelf_RefID, QtyPlaced, QtyIssued, UserName, MachineName, BatchNo, LotNo)
                VALUES (@Rcvd_RefID, @NewLocationID, CAST(@TempQty AS REAL), 0, @UserName, @MachineName, @RowBatchNo, @RowLotNo);

                SET @RefID = CAST(SCOPE_IDENTITY() AS INT);

                INSERT INTO dbo.MaterialMovements (MLS_From_RefID, MLS_To_RefID, UserName, MachineName, QtyMoved)
                VALUES (@EntryID, @RefID, @UserName, @MachineName, CAST(@TempQty AS REAL));
            END

            SET @TempTot = @TempTot + @TempQty;
            FETCH NEXT FROM @Cursor_UpdateLocation INTO @EntryID, @CurrQty, @Rcvd_RefID, @RowBatchNo, @RowLotNo;
        END

        CLOSE @Cursor_UpdateLocation;
        DEALLOCATE @Cursor_UpdateLocation;

        IF (@TargetQty - @TempTot) > 0.001
        BEGIN
            DECLARE @ErrMsg NVARCHAR(400) =
                'Insufficient shelf stock for material ' + ISNULL(@MaterialID, '') +
                ' on location #' + CAST(ISNULL(@LocationID, 0) AS VARCHAR(20)) +
                '. Requested: ' + CAST(@TargetQty AS VARCHAR(30)) +
                ', Available: ' + CAST(@TempTot AS VARCHAR(30)) + '.';
            THROW 51001, @ErrMsg, 1;
        END
    END

    IF @Sheets > 0
    BEGIN
        DECLARE @Cursor_UpdateLocationSheets CURSOR;
        DECLARE @CurrSheets INT;
        DECLARE @TempSheets INT = 0;
        DECLARE @TempSheetsTot INT = 0;

        IF @PORefNo = ''
            SET @Cursor_UpdateLocationSheets = CURSOR LOCAL FAST_FORWARD FOR
                SELECT
                    mls.EntryID,
                    ISNULL(mls.SheetsPlaced, 0) - ISNULL(mls.SheetsIssued, 0),
                    mls.Rcvd_RefID,
                    ISNULL(mls.BatchNo, ''),
                    ISNULL(mls.LotNo, '')
                FROM dbo.MaterialLocationwiseStatus AS mls WITH (UPDLOCK, ROWLOCK)
                INNER JOIN dbo.VendRcvdDetailPO AS vrdp ON mls.Rcvd_RefID = vrdp.EntryID
                WHERE (ISNULL(mls.SheetsPlaced, 0) - ISNULL(mls.SheetsIssued, 0)) > 0
                  AND vrdp.MaterialID = @MaterialID
                  AND mls.Shelf_RefID = @LocationID
                ORDER BY mls.EntryID ASC;
        ELSE
            SET @Cursor_UpdateLocationSheets = CURSOR LOCAL FAST_FORWARD FOR
                SELECT
                    mls.EntryID,
                    ISNULL(mls.SheetsPlaced, 0) - ISNULL(mls.SheetsIssued, 0),
                    mls.Rcvd_RefID,
                    ISNULL(mls.BatchNo, ''),
                    ISNULL(mls.LotNo, '')
                FROM dbo.MaterialLocationwiseStatus AS mls WITH (UPDLOCK, ROWLOCK)
                INNER JOIN dbo.VendRcvdDetailPO AS vrdp ON mls.Rcvd_RefID = vrdp.EntryID
                WHERE (ISNULL(mls.SheetsPlaced, 0) - ISNULL(mls.SheetsIssued, 0)) > 0
                  AND vrdp.MaterialID = @MaterialID
                  AND mls.Shelf_RefID = @LocationID
                  AND vrdp.PORefNo = @PORefNo
                ORDER BY mls.EntryID ASC;

        OPEN @Cursor_UpdateLocationSheets;
        FETCH NEXT FROM @Cursor_UpdateLocationSheets INTO @EntryID, @CurrSheets, @Rcvd_RefID, @RowBatchNo, @RowLotNo;

        WHILE @@FETCH_STATUS = 0 AND @TempSheetsTot < @Sheets
        BEGIN
            IF (@CurrSheets > (@Sheets - @TempSheetsTot))
                SET @TempSheets = @Sheets - @TempSheetsTot;
            ELSE
                SET @TempSheets = @CurrSheets;

            IF @TempSheets <= 0
                BREAK;

            UPDATE dbo.MaterialLocationwiseStatus
            SET SheetsIssued = ISNULL(SheetsIssued, 0) + @TempSheets
            WHERE EntryID = @EntryID;

            IF @DetailEntryID > 0
                INSERT INTO dbo.RMID_MLS_Sheets_Details (RMID_RefID, MLS_RefID, Sheets)
                VALUES (@DetailEntryID, @EntryID, @TempSheets);

            IF @Access = 1
            BEGIN
                INSERT INTO dbo.MaterialLocationwiseStatus (Rcvd_RefID, Shelf_RefID, SheetsPlaced, SheetsIssued, UserName, MachineName, BatchNo, LotNo)
                VALUES (@Rcvd_RefID, @NewLocationID, @TempSheets, 0, @UserName, @MachineName, @RowBatchNo, @RowLotNo);

                SET @RefID = CAST(SCOPE_IDENTITY() AS INT);

                INSERT INTO dbo.MaterialMovements (MLS_From_RefID, MLS_To_RefID, UserName, MachineName)
                VALUES (@EntryID, @RefID, @UserName, @MachineName);
            END

            SET @TempSheetsTot = @TempSheetsTot + @TempSheets;
            FETCH NEXT FROM @Cursor_UpdateLocationSheets INTO @EntryID, @CurrSheets, @Rcvd_RefID, @RowBatchNo, @RowLotNo;
        END

        CLOSE @Cursor_UpdateLocationSheets;
        DEALLOCATE @Cursor_UpdateLocationSheets;
    END
END
GO

CREATE OR ALTER PROCEDURE [dbo].[UpdateMaterialLocation_Deletion_SP]
(
    @IssNo VARCHAR(255)
)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @StartedTran BIT = 0;
    IF @@TRANCOUNT = 0
    BEGIN
        BEGIN TRAN;
        SET @StartedTran = 1;
    END

    BEGIN TRY
        -- 1. Restore MaterialLocationwiseStatus.QtyIssued (aggregated per MLS row)
        UPDATE mls
        SET mls.QtyIssued = CASE
            WHEN ROUND(CAST(ISNULL(mls.QtyIssued, 0) AS DECIMAL(18, 4)) - Agg.TotalQty, 4) < 0 THEN 0
            ELSE CAST(ROUND(CAST(ISNULL(mls.QtyIssued, 0) AS DECIMAL(18, 4)) - Agg.TotalQty, 4) AS REAL)
        END
        FROM dbo.MaterialLocationwiseStatus AS mls
        INNER JOIN (
            SELECT d.MLS_RefID, SUM(CAST(ISNULL(d.Qty, 0) AS DECIMAL(18, 4))) AS TotalQty
            FROM dbo.RMID_MLS_Details AS d
            INNER JOIN dbo.RawMaterialIssuanceDetail AS rmid ON d.RMID_RefID = rmid.EntryID
            WHERE rmid.IssNo = @IssNo
            GROUP BY d.MLS_RefID
        ) AS Agg ON mls.EntryID = Agg.MLS_RefID;

        -- 2. Restore MaterialLocationwiseStatus.SheetsIssued (aggregated per MLS row)
        UPDATE mls
        SET mls.SheetsIssued = CASE
            WHEN ISNULL(mls.SheetsIssued, 0) - Agg.TotalSheets < 0 THEN 0
            ELSE ISNULL(mls.SheetsIssued, 0) - Agg.TotalSheets
        END
        FROM dbo.MaterialLocationwiseStatus AS mls
        INNER JOIN (
            SELECT d.MLS_RefID, SUM(ISNULL(d.Sheets, 0)) AS TotalSheets
            FROM dbo.RMID_MLS_Sheets_Details AS d
            INNER JOIN dbo.RawMaterialIssuanceDetail AS rmid ON d.RMID_RefID = rmid.EntryID
            WHERE rmid.IssNo = @IssNo
            GROUP BY d.MLS_RefID
        ) AS Agg ON mls.EntryID = Agg.MLS_RefID;

        -- 3. Restore RM.QtyInStock (+ Qty, aggregated per RMID1)
        UPDATE rm
        SET rm.QtyInStock = ISNULL(rm.QtyInStock, 0) + Agg.TotalQty
        FROM dbo.RM AS rm
        INNER JOIN (
            SELECT rmid.RMID1, SUM(ISNULL(rmid.Qty, 0)) AS TotalQty
            FROM dbo.RawMaterialIssuanceDetail AS rmid
            WHERE rmid.IssNo = @IssNo
            GROUP BY rmid.RMID1
        ) AS Agg ON rm.RMID1 = Agg.RMID1;

        -- 4. Delete link, detail, and header records
        DELETE FROM dbo.RMID_MLS_Details
        WHERE RMID_RefID IN (SELECT EntryID FROM dbo.RawMaterialIssuanceDetail WHERE IssNo = @IssNo);

        DELETE FROM dbo.RMID_MLS_Sheets_Details
        WHERE RMID_RefID IN (SELECT EntryID FROM dbo.RawMaterialIssuanceDetail WHERE IssNo = @IssNo);

        DELETE FROM dbo.RawMaterialIssuanceDetail WHERE IssNo = @IssNo;
        DELETE FROM dbo.RawMaterialIssuance WHERE IssNo = @IssNo;

        IF @StartedTran = 1
            COMMIT TRAN;
    END TRY
    BEGIN CATCH
        IF @StartedTran = 1 AND @@TRANCOUNT > 0
            ROLLBACK TRAN;
        THROW;
    END CATCH
END
GO

-- ============================================================================
-- Maker Billing (Receiving-Wise): Configurable Include-Rejected-Qty Support
-- & Per-Row TBillQtyDirect / Not_Available_For_Billing Accuracy Fixes
-- Controlled per database via dbo.GeneralData (DataName = 'MakerBilling_IncludeRejectedQty')
-- Default is 'False' (standard behavior: excludes rejected/wastage qty).
-- Set DataValue = 'True' ONLY on client databases that include rejected qty in Maker Billing.
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'MakerBilling_IncludeRejectedQty')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue, PasswordEncrypted)
    VALUES ('MakerBilling_IncludeRejectedQty', 'False', 0);
END
GO

IF COL_LENGTH('dbo.VendRcvdDetail', 'Not_Available_For_Billing') IS NULL
BEGIN
    ALTER TABLE dbo.VendRcvdDetail
        ADD Not_Available_For_Billing BIT NULL
        CONSTRAINT DF_VendRcvdDetail_NotAvailableForBilling DEFAULT (0);
END
GO

SET ANSI_NULLS OFF;
SET QUOTED_IDENTIFIER ON;
GO

CREATE OR ALTER PROCEDURE [dbo].[MakerBilling_RcvingWise_SP] (
    @MakerID AS INT = 0,
    @DTFrom AS DATETIME,
    @DTTo AS DATETIME,
    @CatID AS VARCHAR(255),
    @ProcessID AS INT = 0,
    @MasterPONo VARCHAR(50) = ''
)
AS
BEGIN

DECLARE @IncludeRejected BIT = 0;
SELECT TOP 1 @IncludeRejected =
    CASE
        WHEN UPPER(LTRIM(RTRIM(ISNULL(DataValue, '')))) IN ('TRUE', '1', 'YES') THEN 1
        ELSE 0
    END
FROM dbo.GeneralData
WHERE DataName = 'MakerBilling_IncludeRejectedQty';

CREATE TABLE #myTBL (CatID VARCHAR(50))
CREATE TABLE #Processes(ProcessID INT)
IF @ProcessID=0 
	INSERT INTO #Processes SELECT ProcessID FROM Processes
ELSE
	INSERT INTO #Processes SELECT ProcessID FROM Processes WHERE ProcessID=@ProcessID
	
DECLARE @myQuery AS VARCHAR(1000)

IF @CatID='0' 
	INSERT INTO #myTBL SELECT CatID FROM ItemCatagories
ELSE
	BEGIN	
		SET @myQuery='INSERT INTO #myTBL(CatID) SELECT CatID FROM ItemCatagories WHERE CatID IN(' + @CatID +')'
		EXEC(@myQuery)
	END
	
SELECT Makers.VendID,Makers.VendID1,Makers.VenderName,VendIssued.EntryID,VendIssued.RecieptID,Vendissued.DT,VendIssued.ItemID,TabIssd.IssQty,TabIssd.Rate,TempAdvance,TabRcvd.RcvdQty ,RcvdQtyUnAuth,RcvdWeight,
RcvdWeightUnAuth,RcvdValue,RcvdValueUnAuth
--,(TabRcvd.RcvdQty+RcvdQtyUnAuth)/CAST(TabIssd.IssQty AS FLOAT)*100 AS PercentRcvd
,100 AS PercentRcvd
,TabRcvd.RepairAmt,ItemName,ItemNameUrdu,Wastage,Accounts.Balance As AccBalance,TabRcvd.OrderNo,
Issue_RefID,TabRcvd.EntryID AS RcvDetailEntryID,TabRcvd.RecieptID AS RcvRecieptID,TabRcvd.LotNo,
BillingProcRcvdQty - CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(WastageQtyFromRepair,0) END AS BillingProcRcvdQty,
BillingProcAmount - (CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(WastageQtyFromRepair,0) END * TabIssd.Rate) AS BillingProcAmount
--BillingProcRcvdQty-ISNULL(WastageQtyFromRepair,0) AS BillingProcRcvdQty,BillingProcAmount-ISNULL(WastageQtyFromRepair*Rate,0) AS BillingProcAmount
--TabRcvd.RcvdQty-ISNULL(ReWorkQty,0)-ISNULL(WastageQtyFromRepair,0) AS BillingProcRcvdQty,((TabRcvd.RcvdQty-ISNULL(ReWorkQty,0)-ISNULL(WastageQtyFromRepair,0))*Rate) AS BillingProcAmount
,OnlyDT,TabRcvd.ProcessID,Processes.Description,
CatID,TabRcvd.MasterPONo,MasterRecieptID,MainIssuanceEntryID,LotClearDT
,WastageQtyFromRepair,WastageQtyFromRepair*VendAssItems.Rate AS WastageValueFromRepair,RcvDT,ItemGroups.Description AS ItemGroupName,Audited,BillQtyDirect,BillQtyInDirect,FCustomerOrders.CustCode
,VendIssued.BillingDays,TRunningLots.Lot_Current_Process
,FCustomerOrders.InternalRefNo
FROM VendIssued
LEFT OUTER JOIN VendIssdDetail TabIssd ON VendIssued.EntryID=TabIssd.RefID
LEFT OUTER JOIN (SELECT VVendRcvdDetail.EntryID,Issuance_RefID,VVendRcvdDetail.Issue_RefID,VVendRcvdDetail.OrderNo,ISNULL(VRD_Base.Not_Available_For_Billing, 0) AS Not_Available_For_Billing
					--,CASE WHEN VVendRcvdDetail.ReqAuth=0 THEN VVendRcvdDetail.RcvdQty ELSE 0 END +ISNULL(SplitQtyForRcvdQty,0) AS RcvdQty
					,CASE WHEN VVendRcvdDetail.ReqAuth=0 THEN VVendRcvdDetail.RcvdQty ELSE 0 END AS RcvdQty
					,CASE WHEN VVendRcvdDetail.ReqAuth=1 THEN VVendRcvdDetail.RcvdQty ELSE 0 END AS RcvdQtyUnAuth,
					CASE WHEN VVendRcvdDetail.ReqAuth=0 THEN VVendRcvdDetail.RcvdWeight ELSE 0 END AS RcvdWeight,CASE WHEN VVendRcvdDetail.ReqAuth=1 THEN VVendRcvdDetail.RcvdWeight ELSE 0 END AS RcvdWeightUnAuth,
					CASE WHEN VVendRcvdDetail.ReqAuth=0 THEN RcvdValue_For_Billing ELSE 0 END AS RcvdValue,CASE WHEN VVendRcvdDetail.ReqAuth=1 THEN RcvdValue_For_Billing ELSE 0 END AS RcvdValueUnAuth,VVendRcvdDetail.RepairAmt AS RepairAmt
,VVendRcvdDetail.Wastage,VVendRcvdDetail.LotNo,VVendRcvdDetail.RecieptID,ISNULL(CalcDirect.BillQtyDirect,0)+ISNULL(BillQtyInDirect,0) AS BillingProcRcvdQty,(ISNULL(CalcDirect.BillQtyDirect,0)+ISNULL(BillQtyInDirect,0))*IssRate AS BillingProcAmount,OnlyDT,VVendRcvdDetail.ProcessID,MasterPONo,TMasters.RecieptID AS MasterRecieptID,MainIssuanceEntryID,LotClearDT,VVendRcvdDetail.DT AS RcvDT,VVendRcvdDetail.ReWorkQty,VVendRcvdDetail.Audited,CalcDirect.BillQtyDirect,BillQtyInDirect
FROM VVendRcvdDetail 
INNER JOIN dbo.VendRcvdDetail VRD_Base ON VRD_Base.EntryID = VVendRcvdDetail.EntryID
LEFT OUTER JOIN(SELECT VRD_From_RefID,SUM(SplitQty) AS SplitQtyForRcvdQty FROM LotTransferDetails GROUP BY VRD_From_RefID) TSplitQtyForRcvdQty ON VVendRcvdDetail.EntryID=TSplitQtyForRcvdQty.VRD_From_RefID

INNER JOIN(
	SELECT LotNo,
	       VendRcvdDetail.ProcessID,
	       MAX(DT) AS LotClearDT,
	       SUM(CASE WHEN VendRcvdDetail.ReqAuth = 0
	                THEN RcvdQty - ISNULL(ReWorkQty,0) - CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(Wastage,0) END
	                ELSE 0 END) AS BillQtyDirect
	FROM VendRcvdDetail
	INNER JOIN VendReceived ON VendReceived.EntryID=VendRcvdDetail.RefID
	GROUP BY LotNo,VendRcvdDetail.ProcessID
) TBillQtyDirect ON VVendRcvdDetail.LotNo=TBillQtyDirect.LotNo AND VVendRcvdDetail.BillingProcessID=TBillQtyDirect.ProcessID
CROSS APPLY (
	SELECT CASE
	    WHEN (VVendRcvdDetail.RcvdQty - ISNULL(VVendRcvdDetail.ReWorkQty,0) - CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(VVendRcvdDetail.Wastage,0) END) > 0
	         THEN (VVendRcvdDetail.RcvdQty - ISNULL(VVendRcvdDetail.ReWorkQty,0) - CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(VVendRcvdDetail.Wastage,0) END)
	    ELSE 0
	END AS OwnRowNetQty
) OwnRow
CROSS APPLY (
	SELECT CASE
	    WHEN VVendRcvdDetail.ProcessID = VVendRcvdDetail.BillingProcessID THEN
	        CASE WHEN VVendRcvdDetail.ReqAuth = 0 THEN OwnRow.OwnRowNetQty ELSE 0 END
	    ELSE
	        CASE WHEN ISNULL(TBillQtyDirect.BillQtyDirect, 0) > OwnRow.OwnRowNetQty
	             THEN OwnRow.OwnRowNetQty
	             ELSE CASE WHEN ISNULL(TBillQtyDirect.BillQtyDirect, 0) < 0 THEN 0 ELSE ISNULL(TBillQtyDirect.BillQtyDirect, 0) END
	        END
	END AS BillQtyDirect
) CalcDirect
LEFT OUTER JOIN(SELECT VRD_From.LotNo,VRD_Lots.ProcessID,SNo,SUM(VRD_Lots.RcvdQty-ISNULL(VRD_Lots.ReWorkQty,0)) AS BillQtyInDirect FROM LotTransferDetails
	INNER JOIN VendRcvdDetail VRD_From ON LotTransferDetails.VRD_From_RefID=VRD_From.EntryID
	INNER JOIN VendRcvdDetail VRD_To ON LotTransferDetails.VRD_To_RefID=VRD_To.EntryID
	INNER JOIN VendRcvdDetail VRD_Lots ON VRD_To.LotNo=VRD_Lots.LotNo
	INNER JOIN VendReceived ON VRD_Lots.RefID=VendReceived.EntryID
	INNER JOIN ItemProcesses ON VRD_From.ProcessID=ItemProcesses.ProcessID AND ItemProcesses.ItemID=VRD_From.ItemCode 
	WHERE VRD_Lots.ReqAuth=0 AND Type=1 GROUP BY VRD_From.LotNo,VRD_Lots.ProcessID,SNo) TBillQtyInDirect ON VVendRcvdDetail.LotNo=TBillQtyInDirect.LotNo AND VVendRcvdDetail.BillingProcessID=TBillQtyInDirect.ProcessID AND (TBillQtyInDirect.SNo>VVendRcvdDetail.ItemSNo)

LEFT OUTER JOIN (SELECT LotNo,MIN(EntryID) AS MinEntryID FROM VendRcvdDetail GROUP BY LotNo) TMinLot ON VVendRcvdDetail.LotNo=TMinLot.LotNo
LEFT OUTER JOIN (SELECT VendIssued.EntryID AS MainIssuanceEntryID,VendRcvdDetail.EntryID,MasterPONo,VendIssued.RecieptID FROM VendIssued INNER JOIN VendIssdDetail ON VendIssdDetail.RefID=VendIssued.EntryID INNER JOIN VendRcvdDetail ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID) TMasters
	ON TMinLot.MinEntryID=TMasters.EntryID

WHERE (VVendRcvdDetail.VendID=@MakerID OR @MakerID=0) AND OnlyDT BETWEEN @DTFrom AND @DTTo  --AND ReWorkLot=0
			) TabRcvd ON VendIssued.EntryID=TabRcvd.Issuance_RefID AND TabIssd.EntryID=TabRcvd.Issue_RefID
LEFT OUTER JOIN (SELECT Issuance_RefID,SUM(Amount) AS TempAdvance FROM MakerTemporaryLoans WHERE ISNULL(GroupID,0)=0 OR GroupID IN(SELECT EntryID FROM MakerTemporaryLoansGroup WHERE Active=1) 
																	GROUP BY Issuance_RefID) TabTemp ON VendIssued.EntryID=TabTemp.Issuance_RefID

LEFT OUTER JOIN (SELECT VRD_RefID_ChargeTo,SUM(Qty) AS WastageQtyFromRepair FROM VMakerRepair_BIlling WHERE ShowInBilling=0 AND ItemSNo>BillingProcessSNo AND BillingProcessSNo IS NOT NULL GROUP BY VRD_RefID_ChargeTo) TMakerWastage ON TabRcvd.EntryID=TMakerWastage.VRD_RefID_ChargeTo
INNER JOIN Items ON VendIssued.ItemID=Items.ItemID
INNER JOIN ItemGroups ON Items.GroupID=ItemGroups.ID
INNER JOIN Makers ON VendIssued.VendID=Makers.VendID
INNER JOIN Accounts ON Makers.AccNo=Accounts.AccNo
INNER JOIN Processes ON TabRcvd.ProcessID=Processes.ProcessID
INNER JOIN #Processes ON #Processes.ProcessID=TabRcvd.ProcessID
INNER JOIN FCustomerOrders ON TabIssd.OrderNo=FCustomerOrders.OrderNo
OUTER APPLY (
    SELECT TOP 1 vai.Rate
    FROM VendAssItems vai
    WHERE vai.VendID = VendIssued.VendID
      AND vai.ProcessID = VendIssued.ProcessID
      AND vai.ItemID = TabIssd.ItemCode
    ORDER BY
        CASE
            WHEN vai.CustCode = FCustomerOrders.CustCode THEN 0
            WHEN ISNULL(vai.CustCode, '') = '' THEN 1
            ELSE 2
        END
) VendAssItems
LEFT JOIN (SELECT LotNo,MAX(Description) AS Lot_Current_Process FROM VRunningLots_Simple GROUP BY LotNo) TRunningLots ON TabRcvd.LotNo=TRunningLots.LotNo
WHERE (VendIssued.VendID=@MakerID OR @MakerID=0) AND Issue_RefID IS NOT NULL
AND TabRcvd.EntryID NOT IN(SELECT VRD_RefID FROM MakerPostedBillsDetail_Receivings WHERE VRD_RefID IS NOT NULL)
AND Items.CatID IN(SELECT CatID FROM #myTBL)
AND TabRcvd.EntryID NOT IN(SELECT VRD_RefID FROM MakerBilling_Receivings_Hidden WHERE VRD_RefID IS NOT NULL)
AND TabRcvd.Not_Available_For_Billing=0
AND ((TabRcvd.MasterPONo LIKE '%'+@MasterPONo+'%') OR @MasterPONo='')
AND OnlyDT>='12/1/2019'
--ORDER BY RcvDT
ORDER BY FCustomerOrders.InternalRefNo
--ORDER BY (RcvdQty+RcvdQtyUnAuth)/CAST(TabIssd.IssQty AS FLOAT) *100 DESC
END
GO

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

-- =============================================================================
-- Salary Sheet Refresh Performance Optimization (100% Idempotent, DB-Independent)
-- 1. Covering nonclustered indexes on AttendanceSheet & EmpTimes for date-range seeks
-- 2. Set-based rewrite of dbo.FSandwichLeaves_Frgz (eliminates 1,200+ row cursor)
-- =============================================================================

SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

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

-- =============================================================================
-- Customer Order: Allow Manual Internal Order / Ref No (100% Idempotent)
-- Default 'False' (auto-generated read-only); set 'True' for clients like Wrangler.
-- =============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'AllowManualInternalRefNo')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue)
    VALUES ('AllowManualInternalRefNo', 'False');
END
GO

-- =============================================================================
-- Unified Maker & Vendor Short-Term Loan Balance Views (100% Idempotent, DB-Independent)
-- 1. Fixes Cartesian SUM(T1.AmountCleared) multiplier bug in VVenderAdvancesShortDeduction
-- 2. Combines BOTH MakerPostedBills_STDeductions AND VenderPostedBills_STDeductions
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

-- =============================================================================
-- PPC Order Planning: Optional Start Date Cutoff (GeneralData)
-- Blank ('') = show all authorized orders; set e.g. '2026-12-02' per client.
-- =============================================================================
IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'PPC_OrderPlanning_StartDate')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue)
    VALUES ('PPC_OrderPlanning_StartDate', '');
END
GO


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


-- ============================================================================
-- Receiving List Closing Process Config & VVendReceivingList.IsClosingProcessReceived
-- Safe, idempotent, database-independent (no USE statement).
-- Default GeneralData 'ReceivingList_ClosingProcessID' is '' (disabled / hidden).
-- On Wrangler, set DataValue = '19' (Code 94 - Final Packaging / Final Packing Lhr).
-- ============================================================================

IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'ReceivingList_ClosingProcessID')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue)
    VALUES ('ReceivingList_ClosingProcessID', '');
END
GO

CREATE OR ALTER VIEW [dbo].[VVendReceivingList]
AS
SELECT
    dbo.VendReceived.EntryID,
    dbo.VendReceived.VendID,
    dbo.VendReceived.DT,
    dbo.VendReceived.UserID,
    dbo.VendReceived.ProcessID,
    dbo.vendRcvdDetail.RecieptID,
    dbo.vendRcvdDetail.ItemCode,
    dbo.vendRcvdDetail.RcvdQty,
    dbo.vendRcvdDetail.Wastage,
    dbo.vendRcvdDetail.LostQty,
    dbo.Makers.VenderName,
    dbo.Makers.VendID1,
    CAST(CONVERT(varchar(10), dbo.VendReceived.DT, 1) AS datetime) AS OnlyDT,
    dbo.vendRcvdDetail.ReqAuth,
    dbo.VendReceived.Issuance_RefID,
    dbo.Processes.Description,
    dbo.ItemProcesses.Scanning,
    dbo.vendRcvdDetail.LotNo,
    dbo.vendRcvdDetail.NextProcessID,
    dbo.vendRcvdDetail.IssQty,
    dbo.vendRcvdDetail.EntryID AS VRD_EntryID,
    dbo.vendRcvdDetail.Opening_RefID,
    dbo.Items.CatID,
    dbo.vendRcvdDetail.OrderNo,
    dbo.VendIssued.MasterPONo,
    dbo.vendRcvdDetail.ReWorkLot,
    FOrderItems.CompItemCode,
    dbo.vendRcvdDetail.ReWorkQty,
    dbo.FCustomerOrders.CustCode,
    dbo.Items.ItemName,
    dbo.Items.ItemSize,
    dbo.Items.SizeUnit,
    dbo.Items.Type,
    dbo.Items.GroupID,
    dbo.ItemGroups.Description AS ItemGroup,
    dbo.VendReceived.EmpID,
    T1.VRD_From_RefID,
    dbo.VendIssued.DT AS IssDT,
    dbo.VendIssdDetail.IssQty AS Issuance_IssQty,
    dbo.VendIssdDetail.RcvdQty AS Issuance_RcvdQty,
    TEmp.Empoloyees,
    TDL.VRD_RefID,
    dbo.VendIssdDetail.ReturnDT,
    dbo.MakerPostedBillsDetail_Receivings.EntryID AS MPB_D_EntryID,
    dbo.MakerPostedBills.BillNo,
    dbo.FCustomerOrders.InternalRefNo,
    FOrderItems.OrderQty,
    dbo.VendIssued.Closed,
    dbo.VItems_Complaints.ItemID AS ComplaintItemID,
    dbo.Lots_List.Batch_No,
    dbo.Lots_List.Mill_Certificate_No,
    dbo.Items.TipSize,
    dbo.VendReceived.EntryDT,
    dbo.Employees.Phone1,
    dbo.VHubSupervisors.Hub_Name,
    dbo.VHubSupervisors.Supervisors,
    ISNULL(TDL.DispatchQty, 0) AS DispatchQty,
    ISNULL(TTRF.StoreTransferQty, 0) AS StoreTransferQty,
    CASE WHEN TLC.LotNo IS NOT NULL THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsLotClosed,
    dbo.VendIssued.BillingDays,
    dbo.VendIssdDetail.Rate,
    TLotDispatch.DispatchListNo,
    TTRFLD.TTRFD_EntryID,
    TRunLot.Lot_Current_Process,
    TTotalRcvd.Total_Rcvd_Qty,
    TTRFLD.Shelf_RefID,
    TTRFLD.StoreName,
    TTRFLD.RackNo,
    TTRFLD.ShelfNo,
    CASE WHEN TCloseProc.HasClosedProc = 1 THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsClosingProcessReceived
FROM dbo.VendReceived
INNER JOIN dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID
INNER JOIN dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID
INNER JOIN dbo.Processes ON dbo.VendReceived.ProcessID = dbo.Processes.ProcessID
INNER JOIN dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID
LEFT OUTER JOIN dbo.Employees ON dbo.VendReceived.EmpID = dbo.Employees.empid
LEFT OUTER JOIN dbo.Lots_List ON dbo.vendRcvdDetail.LotNo = dbo.Lots_List.LotNo
LEFT OUTER JOIN dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo
LEFT OUTER JOIN dbo.VItems_Complaints ON dbo.Items.ItemID = dbo.VItems_Complaints.ItemID
LEFT OUTER JOIN dbo.MakerPostedBillsDetail_Receivings ON dbo.vendRcvdDetail.EntryID = dbo.MakerPostedBillsDetail_Receivings.VRD_RefID
LEFT OUTER JOIN dbo.MakerPostedBills ON dbo.MakerPostedBillsDetail_Receivings.MPB_RefID = dbo.MakerPostedBills.EntryID
LEFT OUTER JOIN dbo.VendIssdDetail ON dbo.vendRcvdDetail.Issue_RefID = dbo.VendIssdDetail.EntryID
LEFT OUTER JOIN dbo.VendIssued ON dbo.VendIssdDetail.RefID = dbo.VendIssued.EntryID
LEFT OUTER JOIN dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID
LEFT OUTER JOIN dbo.ItemProcesses
    ON dbo.Processes.ProcessID = dbo.ItemProcesses.ProcessID
   AND dbo.vendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID
   AND dbo.VendReceived.ProcessID = dbo.ItemProcesses.ProcessID
LEFT OUTER JOIN dbo.Lots_Closed AS TLC ON dbo.vendRcvdDetail.LotNo = TLC.LotNo
LEFT OUTER JOIN dbo.ItemProcessGroups ON dbo.vendRcvdDetail.ItemCode = dbo.ItemProcessGroups.ItemID
LEFT OUTER JOIN dbo.ProcessGroupsProcesses
    ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID
   AND dbo.VendReceived.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID
LEFT OUTER JOIN dbo.VHubSupervisors
    ON dbo.ProcessGroupsProcesses.Group_RefID = dbo.VHubSupervisors.GroupID
   AND dbo.ProcessGroupsProcesses.Hub_Name = dbo.VHubSupervisors.Hub_Name
OUTER APPLY (
    SELECT ISNULL(STUFF((
        SELECT ', ' + E.Name
        FROM dbo.VendReceived_Employees AS VRE
        INNER JOIN dbo.Employees AS E ON VRE.EmpID = E.empid
        WHERE VRE.VR_RefID = dbo.VendReceived.EntryID
        FOR XML PATH(''), TYPE
    ).value('.', 'NVARCHAR(MAX)'), 1, 2, ''), '') AS Empoloyees
) AS TEmp
OUTER APPLY (
    SELECT foi.CompItemCode, SUM(foi.Qty) AS OrderQty
    FROM dbo.VFOrderItems AS foi
    WHERE foi.OrderNo = dbo.vendRcvdDetail.OrderNo
      AND foi.CompItemCode = dbo.vendRcvdDetail.ItemCode
    GROUP BY foi.CompItemCode
) AS FOrderItems
OUTER APPLY (
    SELECT TOP (1) ltd.VRD_From_RefID
    FROM dbo.LotTransferDetails AS ltd
    WHERE ltd.Type = 1
      AND ltd.VRD_From_RefID = dbo.vendRcvdDetail.EntryID
) AS T1
OUTER APPLY (
    SELECT dld.VRD_RefID, SUM(dld.Qty) AS DispatchQty
    FROM dbo.DispatchListDetail_VRD AS dld
    WHERE dld.VRD_RefID = dbo.vendRcvdDetail.EntryID
    GROUP BY dld.VRD_RefID
) AS TDL
OUTER APPLY (
    SELECT MAX(dl.DispatchListNo) AS DispatchListNo
    FROM dbo.vendRcvdDetail AS vrd2
    INNER JOIN dbo.DispatchListDetail_VRD AS dld2 ON vrd2.EntryID = dld2.VRD_RefID
    INNER JOIN dbo.DispatchListDetail_Inners AS dldi ON dld2.DLDC_RefID = dldi.EntryID
    INNER JOIN dbo.DispatchListDetails_Adv AS dlda ON dldi.RefID = dlda.EntryID
    INNER JOIN dbo.DispatchList AS dl ON dlda.RefID = dl.EntryID
    WHERE vrd2.LotNo = dbo.vendRcvdDetail.LotNo
) AS TLotDispatch
OUTER APPLY (
    SELECT
        MAX(trf.EntryID) AS TTRFD_EntryID,
        MAX(pl.Shelf_RefID) AS Shelf_RefID,
        MAX(pl.StoreName) AS StoreName,
        MAX(pl.ShelfNo) AS ShelfNo,
        MAX(pl.RackNo) AS RackNo
    FROM dbo.vendRcvdDetail AS vrd3
    INNER JOIN dbo.TransferredToReadyFinishLotsDetail AS trf ON vrd3.EntryID = trf.VRD_RefID
    INNER JOIN dbo.TransferredToReadyFinishLots AS trfh ON trf.RefID = trfh.EntryID
    LEFT OUTER JOIN dbo.VRcvItemsSimpleDetail_Placement AS pl ON trfh.EntryID = pl.TTRFLD_RefID
    WHERE vrd3.LotNo = dbo.vendRcvdDetail.LotNo
) AS TTRFLD
OUTER APPLY (
    SELECT SUM(trf2.Qty) AS StoreTransferQty
    FROM dbo.TransferredToReadyFinishLotsDetail AS trf2
    WHERE trf2.VRD_RefID = dbo.vendRcvdDetail.EntryID
) AS TTRF
OUTER APPLY (
    SELECT SUM(vrd4.RcvdQty) AS Total_Rcvd_Qty
    FROM dbo.vendRcvdDetail AS vrd4
    WHERE dbo.vendRcvdDetail.Issue_RefID <> 0
      AND vrd4.Issue_RefID = dbo.vendRcvdDetail.Issue_RefID
) AS TTotalRcvd
OUTER APPLY (
    SELECT TOP (1) rl.Description AS Lot_Current_Process
    FROM dbo.VRunningLots_Simple_Main AS rl
    WHERE TLC.LotNo IS NULL
      AND dbo.vendRcvdDetail.LotNo <> '0'
      AND rl.LotNo = dbo.vendRcvdDetail.LotNo
    ORDER BY rl.SNO DESC
) AS TRunLot
OUTER APPLY (
    SELECT TOP (1) 1 AS HasClosedProc
    FROM dbo.vendRcvdDetail AS vrdClose
    INNER JOIN dbo.GeneralData AS gdClose
        ON gdClose.DataName = 'ReceivingList_ClosingProcessID'
       AND LTRIM(RTRIM(ISNULL(gdClose.DataValue, ''))) <> ''
       AND PATINDEX('%[^0-9]%', LTRIM(RTRIM(gdClose.DataValue))) = 0
       AND vrdClose.ProcessID = CAST(LTRIM(RTRIM(gdClose.DataValue)) AS INT)
    WHERE dbo.vendRcvdDetail.LotNo IS NOT NULL
      AND dbo.vendRcvdDetail.LotNo <> '0'
      AND vrdClose.LotNo = dbo.vendRcvdDetail.LotNo
) AS TCloseProc
GO


-- ============================================================================
-- Fix OrderPlanningReport_SP: Exclude dbo.Lots_Closed in TabLots subqueries
-- Safe, idempotent, database-independent (no USE statement).
-- Ensures manually closed lots are not counted in InProcessLotsQty / InProcessLotsQtyB4.
-- ============================================================================
CREATE OR ALTER PROCEDURE [dbo].[OrderPlanningReport_SP] (@OrderNo AS VARCHAR(255)=NULL,@FromItems AS BIT=0,@DTFrom AS DATETIME=NULL,@DTTo AS DATETIME=NULL,@CustCode AS VARCHAR(50)=NULL,@Country AS VARCHAR(50)=NULL,@NoDelivery AS BIT=0,@Both AS BIT=0,@ItemCode AS VARCHAR(4000)='0',@Urgent AS BIT=0,@GroupID AS INT=0,@templist_refid AS int=0,@OrdersList AS VARCHAR(4000)='') AS

BEGIN
SET ANSI_WARNINGS OFF

DECLARE @myTBL TABLE(ItemID VARCHAR(255),ItemName VARCHAR(1000),Qty INT,OrderNo VARCHAR(255),CompItemCode VARCHAR(1000),InHand INT,SFQty INT,ForgingStock INT,QtyToRcv INT,TotalOrdersQty INT,MinLevel INT,InProcessLotsQty INT,InProcessLotsQtyB4 INT,OpenPOQty INT,RMID INT,Description VARCHAR(255),RMID1 VARCHAR(255),ItemFrequency INT,ItemCode VARCHAR(255),OrderDT DATETIME,OrderDeliveryDT DATETIME,OrderFinishing VARCHAR(255),SpecialInstructions VARCHAR(1000),TotalCurrentOrderQty INT,InternalRefNo VARCHAR(255),ItemQuality VARCHAR(255),CustItemCode VARCHAR(255),CustCode VARCHAR(255),DeliveryDTItem DATETIME,DeliveryStatus INT,ItemSize VARCHAR(255),SizeUnit VARCHAR(255),ItemGroup VARCHAR(255),Remarks VARCHAR(255),CustomerHits INT,CustomerQty INT,AllHits INT,AllQty INT,InProcessLotsQtyStock INT,InProcessLotsQtyB4Stock INT,OpenPOQtyStock INT,Plan_Qty INT,Plan_PONO VARCHAR(50),Plan_Vendor VARCHAR(255),Plan_Process VARCHAR(255),Plan_TargetDT DATETIME,Plan_Rate REAL,AdjQty INT,DispatchedQty INT,TotalPlannedQty INT)

IF @ItemCode<>'0'
		
	BEGIN
	CREATE TABLE #myTBL (ItemCode VARCHAR(50))
	DECLARE @myQuery AS VARCHAR(1000)
	SET @myQuery='INSERT INTO #myTBL(ItemCode) SELECT ItemID FROM Items WHERE ItemID IN(' + @ItemCode  +')'
	EXEC(@myQuery)
	INSERT INTO @myTBL 

	SELECT VItems.ItemID,VItems.ItemName,Qty,VFOrderItems.OrderNo,VFOrderItems.CompItemCode,VItems.InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,'' AS ItemCode,NULL AS OrderDT,NULL AS OrderDeliveryDT,'' AS FinQuality,'' AS Packaging,0,'' AS InternalRefNo,'' AS OrderFinishing,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty FROM VItems
		LEFT OUTER JOIN (SELECT VFOrderItems.CustCode,VFOrderItems.ItemCode,VFOrderItems.OrderNo,Qty,CompItemCode,ShippedQty,DeliveryDT,DeliveryStatus,Remarks FROM VFOrderItems INNER JOIN VUnshippedOrderList ON VFOrderItems.OrderNo=VUnshippedOrderList.OrderNo WHERE (Qty>ShippedQty)) VFOrderItems ON VItems.ItemID=VFOrderItems.CompItemCode
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT VFOrderItems.ItemID,VFOrderItems.ItemName,VFOrderItems.Qty,VFOrderItems.OrderNo,VFOrderItems.CompItemCode, VFOrderItems.InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,ItemFrequency,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,VFOrderItems.DeliveryDT,DeliveryStatus,VFOrderItems.ItemSize,VFOrderItems.SizeUnit,ItemGroup,Remarks,CustomerHits,CustomerQty,AllHits,AllQty,InProcessLotsQtyStock,InProcessLotsQtyB4Stock,OpenPOQtyStock,TPlan.Qty,TPlan.PONo,TPlan.VenderName,TPlan.Description,TPlan.DeliveryDT,TPlan.Rate,TAdj.AdjQty,DispatchedQty,TotalPlannedQty FROM VrptOrders_ForProduction AS VFOrderItems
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

				
FROM 
		(SELECT CustCode,VVendIssdDetail.ItemCode,VVendIssdDetail.OrderNo,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode,CustCode,VVendIssdDetail.OrderNo
					UNION ALL
		SELECT CustCode,VVendRcvdDetail_Simple.ItemCode,VVendRcvdDetail_Simple.OrderNo,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode,CustCode,VVendRcvdDetail_Simple.OrderNo) Tab1 GROUP BY OrderNo,ItemCode) TabLots ON VFOrderItems.OrderNo=TabLots.OrderNo AND VFOrderItems.CompItemCode=TabLots.ItemCode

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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty    FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode, InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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

-- ============================================================================
-- Seed Security Password Setting: Delete_RM_Receiving (Stock Vendor Receiving Delete)
-- ============================================================================
IF OBJECT_ID('dbo.Security', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.Security WHERE SettingName = 'Delete_RM_Receiving')
    BEGIN
        INSERT INTO dbo.Security (SettingName, Password, PasswordEncrypted)
        VALUES ('Delete_RM_Receiving', '1234', 0);
    END
END
GO

-- ============================================================================
-- Fix dbo.VendReceived_Employees_F: Remove XML .value() for ANSI_WARNINGS OFF compatibility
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

-- ============================================================================
-- Seed GeneralData Setting: SalarySheet_Profile ('Default' | 'Metro' | 'Wrangler' | 'Tecno')
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'SalarySheet_Profile')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('SalarySheet_Profile', 'Default');
    END
END
GO

-- ============================================================================
-- Seed GeneralData Setting: HideCustomerName ('False' default; 'True' for Metro)
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'HideCustomerName')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('HideCustomerName', 'False');
    END
END
GO

-- ============================================================================
-- IntraOffice Task Board: LinkedCustCodes, LinkedOrders & OfficeCreateTask Right
-- ============================================================================
IF OBJECT_ID('dbo.TaskItems', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('dbo.TaskItems', 'LinkedCustCodes') IS NULL
    BEGIN
        ALTER TABLE dbo.TaskItems ADD LinkedCustCodes NVARCHAR(MAX) NULL;
    END

    IF COL_LENGTH('dbo.TaskItems', 'LinkedOrders') IS NULL
    BEGIN
        ALTER TABLE dbo.TaskItems ADD LinkedOrders NVARCHAR(MAX) NULL;
    END
END
GO

IF OBJECT_ID('dbo.MenuOptions', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.MenuOptions WHERE OptionID = 'OfficeCreateTask')
    BEGIN
        INSERT INTO dbo.MenuOptions (OptionID, OptionName, ModuleName, FormName)
        VALUES ('OfficeCreateTask', 'Create New Task (Task Board)', 'IntraOffice', NULL);
    END
END
GO


-- ============================================================================
-- Seed GeneralData Setting: RestrictByUserCustomers ('False' default; 'True' for Metro)
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'RestrictByUserCustomers')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('RestrictByUserCustomers', 'False');
    END
END
GO


-- ============================================================================
-- Seed GeneralData Setting: SystemKillSwitch ('False' default; 'True' when locked)
-- ============================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'SystemKillSwitch')
    BEGIN
        INSERT INTO dbo.GeneralData (DataName, DataValue)
        VALUES ('SystemKillSwitch', 'False');
    END
END
GO


-- ============================================================================
-- Seed Executive Morning Briefing Permission & GeneralData Config
-- ============================================================================
IF OBJECT_ID('dbo.MenuOptions', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.MenuOptions WHERE OptionID = 'OfficeExecutiveBriefing')
    BEGIN
        INSERT INTO dbo.MenuOptions (OptionID, OptionName, ModuleName, FormName)
        VALUES ('OfficeExecutiveBriefing', 'Executive Morning Briefing (WhatsApp)', 'IntraOffice', NULL);
    END
END
GO

IF OBJECT_ID('dbo.ExecutiveBriefingSettings', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ExecutiveBriefingSettings (
        Id INT NOT NULL PRIMARY KEY,
        ConfigJson NVARCHAR(MAX) NOT NULL,
        LastSentDate DATE NULL,
        UpdatedBy NVARCHAR(100) NULL,
        UpdatedAt DATETIME NOT NULL DEFAULT GETDATE()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.ExecutiveBriefingSettings WHERE Id = 1)
BEGIN
    INSERT INTO dbo.ExecutiveBriefingSettings (Id, ConfigJson)
    VALUES (1, '{"Enabled":false,"SendTime":"08:30","SkipSunday":true,"SendVisualImage":true,"MonthlyShipmentTargetUsd":0,"IncludeOrders":true,"IncludeShipments":true,"IncludeAttendance":true,"IncludeProduction":true,"IncludeApprovals":true,"IncludeCheques":true,"Recipients":[]}');
END
GO

-- ====================================================================================================
-- PPC Order Planning: Default Maker PO Excess Qty % (GeneralData)
-- ====================================================================================================
IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'PPC_DefaultExcessQtyPercentage')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue)
    VALUES ('PPC_DefaultExcessQtyPercentage', '50');
END
GO

-- ====================================================================================================
-- Dispatch List Performance Indexes & Primary Key on DispatchListDetail_VRD (Idempotent)
-- ====================================================================================================
IF OBJECT_ID('dbo.DispatchListDetails_Adv', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1 FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.DispatchListDetails_Adv')
         AND name = 'IX_DispatchListDetails_Adv_RefID'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_DispatchListDetails_Adv_RefID
        ON dbo.DispatchListDetails_Adv (RefID)
        INCLUDE (ItemCode, Qty, ProcessID);
END
GO

IF OBJECT_ID('dbo.DispatchListDetail_Inners', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1 FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.DispatchListDetail_Inners')
         AND name = 'IX_DispatchListDetail_Inners_RefID'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_DispatchListDetail_Inners_RefID
        ON dbo.DispatchListDetail_Inners (RefID)
        INCLUDE (Qty, InnerNo, CartonNo);
END
GO

IF OBJECT_ID('dbo.DispatchListDetail_VRD', 'U') IS NOT NULL
BEGIN
    -- Add Clustered Primary Key on EntryID if missing and EntryID is non-null & unique
    IF NOT EXISTS (
        SELECT 1 FROM sys.key_constraints
        WHERE type = 'PK' AND parent_object_id = OBJECT_ID('dbo.DispatchListDetail_VRD')
    )
    AND EXISTS (
        SELECT 1 FROM sys.columns
        WHERE object_id = OBJECT_ID('dbo.DispatchListDetail_VRD')
          AND name = 'EntryID' AND is_nullable = 0
    )
    AND NOT EXISTS (
        SELECT EntryID FROM dbo.DispatchListDetail_VRD GROUP BY EntryID HAVING COUNT(*) > 1
    )
    BEGIN
        ALTER TABLE dbo.DispatchListDetail_VRD
            ADD CONSTRAINT PK_DispatchListDetail_VRD PRIMARY KEY CLUSTERED (EntryID);
    END

    IF NOT EXISTS (
        SELECT 1 FROM sys.indexes
        WHERE object_id = OBJECT_ID('dbo.DispatchListDetail_VRD')
          AND name = 'IX_DispatchListDetail_VRD_DLDC_RefID'
    )
    BEGIN
        CREATE NONCLUSTERED INDEX IX_DispatchListDetail_VRD_DLDC_RefID
            ON dbo.DispatchListDetail_VRD (DLDC_RefID)
            INCLUDE (VRD_RefID, Qty, DLD_RefID);
    END
END
GO

-- ====================================================================================================
-- Fix duplicate item rows in ProductionOrderReportPHF_SP when VItemSFStock has multiple shelves per item
-- ====================================================================================================
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE [dbo].[ProductionOrderReportPHF_SP] (@OrderNo AS VARCHAR(255)) AS

BEGIN
	SET ANSI_NULLS ON
	
	SET ARITHABORT ON
	

	SELECT     dbo.VrptOrders.OrderNo, dbo.VrptOrders.DT, dbo.VrptOrders.TradeTerms, dbo.VrptOrders.CustCode, dbo.VrptOrders.Country, dbo.VrptOrders.PartialShipment, 
                      dbo.VrptOrders.PaymentTerms, dbo.VrptOrders.TransShipment, dbo.VrptOrders.Packaging, dbo.VrptOrders.DeliveryDT, dbo.VrptOrders.BatchNo, 
                      dbo.VrptOrders.CompanyRefID, dbo.VrptOrders.StampDT, dbo.VrptOrders.Quality, dbo.VrptOrders.InternalRefNo, dbo.VrptOrders.OrderRcvdVia, dbo.VrptOrders.ID, 
                      dbo.VrptOrders.ItemCode, dbo.VrptOrders.Price, dbo.VrptOrders.Qty, dbo.VrptOrders.InvQty, dbo.VrptOrders.ItemName, dbo.VrptOrders.Description, 
                      dbo.VrptOrders.ItemID, dbo.VrptOrders.CompItemID, dbo.VrptOrders.Curr, dbo.VrptOrders.Unit, dbo.VrptOrders.Name, dbo.VrptOrders.Address, 
                      dbo.VrptOrders.CustomPrice, dbo.VrptOrders.CustomDescription, dbo.VrptOrders.ItemSize, dbo.VrptOrders.SizeUnit, dbo.VrptOrders.SteelType, dbo.VrptOrders.Gage, 
                      dbo.VrptOrders.ItemColor, dbo.VrptOrders.BarcodeNo, dbo.VrptOrders.PackingMode, dbo.VrptOrders.MasterCartonL, dbo.VrptOrders.MasterCartonW, 
                      dbo.VrptOrders.MasterCartonH, dbo.VrptOrders.SmallCartonL, dbo.VrptOrders.SmallCartonW, dbo.VrptOrders.SmallCartonH, dbo.VrptOrders.PolyBag, 
                      dbo.VrptOrders.SpecialInstructions, dbo.VrptOrders.StampInstructions, dbo.VrptOrders.PackingInstructions, dbo.VrptOrders.UnitItems, dbo.VrptOrders.CustomerColor, 
                      dbo.VrptOrders.ShippedQty, dbo.VrptOrders.ItemNameUrdu, dbo.VrptOrders.InHand, dbo.VrptOrders.SortNo, dbo.VrptOrders.MaxLotSize, dbo.VrptOrders.FinQuality
                      ,dbo.VrptOrders.Type, TabPO.RecieptID, TabPO.IssQty, TabAdj.AdjQty
                      ,TPTC.PTC
                      ,TProcesses.Processes
                      ,TPOQty.POQty
                      ,TPONo.PONos
                      ,TabPacked.PackQty
                      ,TCartons.Cartons
                      ,TabQC.RcvdQtyQC,TabQC.WastageQC,TabQC.ReWorkQtyQC,TabInsp.RcvdQtyInsp,TabInsp.WastageInsp,TabInsp.ReWorkQtyInsp,ReWorkQtyQCBalance,TotalQtyRcvd,TotalTransferred,ReWorkQtyInspBalance
                      ,TIMR.InitialMakerRcvings
                      ,DeliveryDTItem,DeliveryStatus,StampsItem,QualityItem,Remarks
					  ,TPOMN.POMakerName
					  ,VenderName,ReturnDT,GroupDescription,GroupID,CompanyName,FinishedWeight,SmallBoxPcs,MasterCartonSmallBoxes
					  --,dbo.VrptOrders.EmpID,dbo.VrptOrders.EmpName
					  ,VItemSFStock.Qty AS SFQty
					  ,VrptOrders.Item_Edited
					  ,VrptOrders.OrderRevisionNo
					  ,VrptOrders.ShippingMode
					  ,VrptOrders.Item_Finishing_Type_Text
					  ,ISNULL(TRunningLots.RunningLots_Qty,0) AS RunningLots_Qty
					  ,ISNULL(TOpenPOs.OpenPOs_Qty,0) AS OpenPOs_Qty
					  ,ISNULL(VItemWithStocks.TotalSFStock,0) AS TotalSFStock,VrptOrders.IW_BatchNo,VrptOrders.IW_OrderNo,VrptOrders.FinishedWeight
					  --,TLotClosed.LotClosed
					  ,VrptOrders.Weight AS OrderitemWeight,ReadyFinishPrice,Fillingprice,PriceForCost,Packaging_Weight,VrptOrders.OrderType,VrptOrders.ItemPic,
					  TCurr.Currency,ISNULL(TCurr.ExchRate,0) AS ExchRate,
					  ISNULL(TRunningLots_All.RunningLots_Qty,0) AS RunningLots_Qty_All,
					  ISNULL(TOpenPOs_All.OpenPOs_Qty,0) AS OpenPOs_Qty_All
FROM         dbo.VrptOrders WITH (NOLOCK) 
LEFT OUTER JOIN (
    SELECT ItemID, SUM(Qty) AS Qty
    FROM VItemSFStock
    GROUP BY ItemID
) VItemSFStock ON dbo.VrptOrders.CompItemCode=VItemSFStock.ItemID
LEFT OUTER JOIN Companies WITH (NOLOCK)ON VrptOrders.CompanyRefID=Companies.EntryID LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, RecieptID, IssQty,VenderName,ReturnDT
                            FROM          dbo.VVendIssdDetail WITH (NOLOCK) INNER JOIN
                            (SELECT     MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo AND VendID<>653 GROUP BY OrderNo, ItemCode) TI1 ON dbo.VVendIssdDetail.EntryID=TI1.MinEntryID) TabPO ON dbo.VrptOrders.OrderNo = TabPO.OrderNo AND 
                      dbo.VrptOrders.CompItemID = TabPO.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemID, SUM(Qty) AS AdjQty
                            FROM          StockOrderAdjustments WITH (NOLOCK) WHERE OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemID) TabAdj ON dbo.VrptOrders.OrderNo = TabAdj.OrderNo AND dbo.VrptOrders.CompItemID = TabAdj.ItemID LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(Qty) AS PackQty
                            FROM          VDispatchListDetail  WITH (NOLOCK) WHERE OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabPacked ON dbo.VrptOrders.OrderNo = TabPacked.OrderNo AND 
                      dbo.VrptOrders.CompItemID = TabPacked.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(RcvdQty) AS RcvdQtyQC, SUM(Wastage + LostQty) AS WastageQC, SUM(VendRcvdDetailReWorkDetail.Qty) AS ReWorkQtyQC, 
                                                   SUM(VendRcvdDetailReWorkDetail.Qty - VendRcvdDetailReWorkDetail.IssQty) AS ReWorkQtyQCBalance
                            FROM          VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN
                                                   VendRcvdDetailReWorkDetail  WITH (NOLOCK) ON VendRcvdDetail.EntryID = VendRcvdDetailReWorkDetail.VRD_RefID
                            WHERE      ProcessID = 69 AND ReqAuth = 0 AND ReWorkLot=0 AND OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabQC ON dbo.VrptOrders.OrderNo = TabQC.OrderNo AND dbo.VrptOrders.CompItemID = TabQC.ItemCode LEFT OUTER JOIN
                          (SELECT     OrderNo, ItemCode, SUM(RcvdQty) AS RcvdQtyInsp, SUM(Wastage + LostQty) AS WastageInsp, SUM(VendRcvdDetailReWorkDetail.Qty) AS ReWorkQtyInsp,
			SUM(VendRcvdDetailReWorkDetail.Qty - VendRcvdDetailReWorkDetail.IssQty) AS ReWorkQtyInspBalance
                            FROM          VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN
                                                   VendRcvdDetailReWorkDetail  WITH (NOLOCK) ON VendRcvdDetail.EntryID = VendRcvdDetailReWorkDetail.VRD_RefID
                            WHERE      ProcessID = 65 AND ReqAuth = 0 AND ReWorkLot=0 AND OrderNo=@OrderNo
                            GROUP BY OrderNo, ItemCode) TabInsp ON dbo.VrptOrders.OrderNo = TabInsp.OrderNo AND dbo.VrptOrders.CompItemID = TabInsp.ItemCode LEFT OUTER JOIN
		(SELECT VendRcvdDetail.OrderNo,VendRcvdDetail.ItemCode,SUM(VendRcvdDetail.RcvdQty) AS TotalQtyRcvd FROM VendRcvdDetail  WITH (NOLOCK) LEFT OUTER JOIN VendIssdDetail  WITH (NOLOCK) ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID 
			WHERE ISNULL(VendIssdDetail.LotNo,'0')='0' AND VendRcvdDetail.OrderNo=@OrderNo--VendRcvdDetail.EntryID IN(SELECT MIN(EntryID) FROM VendRcvdDetail WHERE ReWorkLot=0)  
			GROUP BY VendRcvdDetail.OrderNo,VendRcvdDetail.ItemCode) TTotalRcvd ON dbo.VrptOrders.OrderNo = TTotalRcvd.OrderNo AND dbo.VrptOrders.CompItemID = TTotalRcvd.ItemCode LEFT OUTER JOIN
		(SELECT OrderNo,ItemCode,SUM(Qty) AS TotalTransferred FROM TransferredToReadyFinishLotsDetail  WITH (NOLOCK) INNER JOIN VendRcvdDetail  WITH (NOLOCK) ON TransferredToReadyFinishLotsDetail.VRD_RefID=VendRcvdDetail.EntryID WHERE OrderNo=@OrderNo
			GROUP BY OrderNo,ItemCode) TTTRF ON dbo.VrptOrders.OrderNo = TTTRF.OrderNo AND dbo.VrptOrders.CompItemID = TTTRF.ItemCode 
			
			
		LEFT OUTER JOIN (SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT ','+LotNo + ' ('+CAST(RcvdQty AS VARCHAR(5)) +')' FROM VendRcvdDetail WITH (NOLOCK) 
	INNER JOIN (SELECT MAX(EntryID) AS MAXEntryID FROM VendRcvdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo GROUP BY LotNo) T1 ON VendRcvdDetail.EntryID=T1.MaxEntryID
	WHERE OrderNo=@OrderNo AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=FOrderItems.CompItemCode  ORDER BY LotNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS PTC
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPTC ON VrptOrders.OrderNo=TPTC.OrderNo AND VrptOrders.ItemID=TPTC.ItemCode
		

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+Description + + ' (' + CONVERT(VARCHAR(50),DT,5) + ') ('  + CAST(RcvdQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) AS VARCHAR(10)) + ')' FROM VendRcvdDetail WITH (NOLOCK) INNER JOIN VendReceived WITH (NOLOCK) ON VendReceived.EntryID=VendRcvdDetail.RefID 
	INNER JOIN Processes ON VendReceived.ProcessID=Processes.ProcessID
	INNER JOIN (SELECT MAX(EntryID) AS MAXEntryID FROM VendRcvdDetail WITH (NOLOCK) WHERE OrderNo=@OrderNo AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=FOrderItems.CompItemCode GROUP BY LotNo) T1 ON VendRcvdDetail.EntryID=T1.MAXEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Processes
	FROM FOrderItems WHERE OrderNo=@OrderNo) TProcesses ON VrptOrders.OrderNo=TProcesses.OrderNo AND VrptOrders.ItemID=TProcesses.ItemCode

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,	
(STUFF((SELECT CHAR(13) + CHAR(10)+CAST(IssQty AS VARCHAR(5)) FROM VVendIssdDetail_Simple WITH (NOLOCK) INNER JOIN 
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND MasterPONo<>''
	AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VVendIssdDetail_Simple.EntryID=T1.MINEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POQty
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOQty ON VrptOrders.OrderNo=TPOQty.OrderNo AND VrptOrders.ItemID=TPOQty.ItemCode
	
	
	
LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,	
(STUFF((SELECT CHAR(13) + CHAR(10)+RecieptID FROM VVendIssdDetail_Simple WITH (NOLOCK) INNER JOIN 
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND ProcessID IN(172,212) 
	AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VVendIssdDetail_Simple.EntryID=T1.MINEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS PONos
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPONo ON VrptOrders.OrderNo=TPONo.OrderNo AND VrptOrders.ItemID=TPONo.ItemCode
	
LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+CAST(CartonNo AS VARCHAR(10)) + '(' + CAST(SUM(Qty) AS VARCHAR(10)) + ')' FROM VDispatchListDetail_Adv WITH (NOLOCK) WHERE OrderNo=@OrderNo
	AND VDispatchListDetail_Adv.OrderNo=FOrderItems.OrderNo AND VDispatchListDetail_Adv.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,CartonNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Cartons
	FROM FOrderItems WHERE OrderNo=@OrderNo) TCartons ON VrptOrders.OrderNo=TCartons.OrderNo AND VrptOrders.ItemID=TCartons.ItemCode

LEFT OUTER JOIN (
SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+VendRcvdDetail.LotNo+ ' (' + CAST(SUM(VendRcvdDetail.RcvdQty) AS VARCHAR(10)) + ')' FROM VendRcvdDetail WITH (NOLOCK) 
	INNER JOIN VendIssdDetail ON VendRcvdDetail.Issue_RefID=VendIssdDetail.EntryID WHERE VendIssdDetail.LotNo='0' AND VendRcvdDetail.ReWorkLot=0 AND VendRcvdDetail.EntryID NOT IN(SELECT EntryID FROM LotTransferDetails)
		AND VendRcvdDetail.OrderNo=@OrderNo	
		AND VendRcvdDetail.OrderNo=FOrderItems.OrderNo AND VendRcvdDetail.ItemCode=ForderItems.CompItemCode
		GROUP BY VendRcvdDetail.LotNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS InitialMakerRcvings
	FROM FOrderItems WHERE OrderNo=@OrderNo) TIMR ON VrptOrders.OrderNo=TIMR.OrderNo AND VrptOrders.ItemID=TIMR.ItemCode
	
LEFT OUTER JOIN (SELECT DISTINCT OrderNo,ItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+VenderName FROM VendIssdDetail WITH (NOLOCK) INNER JOIN VendIssued WITH (NOLOCK) ON VendIssued.EntryID=VendIssdDetail.RefID INNER JOIN Makers WITH (NOLOCK) ON Makers.VendID=VendIssued.VendID INNER JOIN
	(SELECT MIN(EntryID) MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE MasterPONo<>'' AND VVendIssdDetail_Simple.OrderNo=@OrderNo AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=ForderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VendIssdDetail.EntryID=T1.MinEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POMakerName
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOMN ON VrptOrders.OrderNo=TPOMN.OrderNo AND VrptOrders.ItemID=TPOMN.ItemCode
	
LEFT JOIN VItemWithStocks ON VrptOrders.CompItemCode=VItemWithStocks.ItemID
LEFT JOIN (SELECT ItemCode,SUM(Qty) AS RunningLots_Qty FROM VRunningLots_Simple 
	WHERE OrderNo IN ('Stock-Order','Stock-OrderIss') GROUP BY ItemCode) TRunningLots 
	ON VrptOrders.CompItemCode=TRunningLots.ItemCode
	LEFT JOIN (SELECT ItemCode,SUM(VItemOpenPOs.Qty) AS OpenPOs_Qty FROM VItemOpenPOs WHERE OrderNo IN ('Stock-Order','Stock-OrderIss') GROUP BY ItemCode) 
	TOpenPOs ON VrptOrders.CompItemCode=TOpenPOs.ItemCode

	LEFT JOIN 
	(SELECT Currency,ExchRate FROM CurrencyExchangeRates WHERE DT IN (SELECT MAX(DT) FROM CurrencyExchangeRates) AND 
	ISNULL(Currency,'')<>'' GROUP BY Currency,ExchRate) TCurr ON 
	VrptOrders.Curr=TCurr.Currency

	LEFT JOIN (SELECT ItemCode,SUM(Qty) AS RunningLots_Qty FROM VRunningLots_Simple 
	--WHERE OrderNo IN ('Stock-Order','Stock-OrderIss') 
	GROUP BY ItemCode) TRunningLots_All
	ON VrptOrders.CompItemCode=TRunningLots_All.ItemCode
	LEFT JOIN (SELECT ItemCode,SUM(VItemOpenPOs.Qty) AS OpenPOs_Qty FROM VItemOpenPOs 
	--WHERE OrderNo IN ('Stock-Order','Stock-OrderIss') 
	GROUP BY ItemCode) 
	TOpenPOs_All ON VrptOrders.CompItemCode=TOpenPOs_All.ItemCode


WHERE VrptOrders.OrderNo=@OrderNo

END
GO

-- ============================================================================
-- Update OrderPlanningReport_SP: Optional GeneralData toggle to exclude ReWork
-- lots in the `ELSE IF @FromItems=0` branch (Order_Planning_Report_Multiple_Orders.rpt).
-- GeneralData key: 'OrderPlanningReport_ExcludeReWorkLots' ('True' / '1' / 'Yes')
-- Default when missing/False: includes ReWork lots (unchanged for all clients).
-- Safe, idempotent, database-independent (no USE statement).
-- ============================================================================
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE [dbo].[OrderPlanningReport_SP] (@OrderNo AS VARCHAR(255)=NULL,@FromItems AS BIT=0,@DTFrom AS DATETIME=NULL,@DTTo AS DATETIME=NULL,@CustCode AS VARCHAR(50)=NULL,@Country AS VARCHAR(50)=NULL,@NoDelivery AS BIT=0,@Both AS BIT=0,@ItemCode AS VARCHAR(4000)='0',@Urgent AS BIT=0,@GroupID AS INT=0,@templist_refid AS int=0,@OrdersList AS VARCHAR(4000)='') AS

BEGIN
SET ANSI_WARNINGS OFF

DECLARE @myTBL TABLE(ItemID VARCHAR(255),ItemName VARCHAR(1000),Qty INT,OrderNo VARCHAR(255),CompItemCode VARCHAR(1000),InHand INT,SFQty INT,ForgingStock INT,QtyToRcv INT,TotalOrdersQty INT,MinLevel INT,InProcessLotsQty INT,InProcessLotsQtyB4 INT,OpenPOQty INT,RMID INT,Description VARCHAR(255),RMID1 VARCHAR(255),ItemFrequency INT,ItemCode VARCHAR(255),OrderDT DATETIME,OrderDeliveryDT DATETIME,OrderFinishing VARCHAR(255),SpecialInstructions VARCHAR(1000),TotalCurrentOrderQty INT,InternalRefNo VARCHAR(255),ItemQuality VARCHAR(255),CustItemCode VARCHAR(255),CustCode VARCHAR(255),DeliveryDTItem DATETIME,DeliveryStatus INT,ItemSize VARCHAR(255),SizeUnit VARCHAR(255),ItemGroup VARCHAR(255),Remarks VARCHAR(255),CustomerHits INT,CustomerQty INT,AllHits INT,AllQty INT,InProcessLotsQtyStock INT,InProcessLotsQtyB4Stock INT,OpenPOQtyStock INT,Plan_Qty INT,Plan_PONO VARCHAR(50),Plan_Vendor VARCHAR(255),Plan_Process VARCHAR(255),Plan_TargetDT DATETIME,Plan_Rate REAL,AdjQty INT,DispatchedQty INT,TotalPlannedQty INT)

IF @ItemCode<>'0'
		
	BEGIN
	CREATE TABLE #myTBL (ItemCode VARCHAR(50))
	DECLARE @myQuery AS VARCHAR(1000)
	SET @myQuery='INSERT INTO #myTBL(ItemCode) SELECT ItemID FROM Items WHERE ItemID IN(' + @ItemCode  +')'
	EXEC(@myQuery)
	INSERT INTO @myTBL 

	SELECT VItems.ItemID,VItems.ItemName,Qty,VFOrderItems.OrderNo,VFOrderItems.CompItemCode,VItems.InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,'' AS ItemCode,NULL AS OrderDT,NULL AS OrderDeliveryDT,'' AS FinQuality,'' AS Packaging,0,'' AS InternalRefNo,'' AS OrderFinishing,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty FROM VItems
		LEFT OUTER JOIN (SELECT VFOrderItems.CustCode,VFOrderItems.ItemCode,VFOrderItems.OrderNo,Qty,CompItemCode,ShippedQty,DeliveryDT,DeliveryStatus,Remarks FROM VFOrderItems INNER JOIN VUnshippedOrderList ON VFOrderItems.OrderNo=VUnshippedOrderList.OrderNo WHERE (Qty>ShippedQty)) VFOrderItems ON VItems.ItemID=VFOrderItems.CompItemCode
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT VFOrderItems.ItemID,VFOrderItems.ItemName,VFOrderItems.Qty,VFOrderItems.OrderNo,VFOrderItems.CompItemCode, VFOrderItems.InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,ItemFrequency,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,VFOrderItems.DeliveryDT,DeliveryStatus,VFOrderItems.ItemSize,VFOrderItems.SizeUnit,ItemGroup,Remarks,CustomerHits,CustomerQty,AllHits,AllQty,InProcessLotsQtyStock,InProcessLotsQtyB4Stock,OpenPOQtyStock,TPlan.Qty,TPlan.PONo,TPlan.VenderName,TPlan.Description,TPlan.DeliveryDT,TPlan.Rate,TAdj.AdjQty,DispatchedQty,TotalPlannedQty FROM VrptOrders_ForProduction AS VFOrderItems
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

				
FROM 
		(SELECT CustCode,VVendIssdDetail.ItemCode,VVendIssdDetail.OrderNo,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN IssQty-RcvdQty ELSE 0 END) AS Qty FROM VVendIssdDetail LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendIssdDetail.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendIssdDetail.LotNo) AND (@ExcludeReWorkLots = 0 OR ISNULL(VVendIssdDetail.ReWorkLot, 0) = 0) AND IssQty-RcvdQty>0 AND EntryID NOT IN(SELECT Issue_RefID FROM VendRcvdDetail)  GROUP BY VVendIssdDetail.ItemCode,CustCode,VVendIssdDetail.OrderNo
					UNION ALL
		SELECT CustCode,VVendRcvdDetail_Simple.ItemCode,VVendRcvdDetail_Simple.OrderNo,SUM(CASE WHEN SNo<=ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS QtyB4,SUM(CASE WHEN SNo>ISNULL(PolishingItemSNo,0) THEN RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0) ELSE 0 END) AS Qty FROM VVendRcvdDetail_Simple LEFT OUTER JOIN VItemPolishingProcessSNo ON VItemPolishingProcessSNo.ItemCode=VVendRcvdDetail_Simple.ItemCode WHERE LotNo<>'0' AND NOT EXISTS (SELECT 1 FROM dbo.Lots_Closed lc WHERE lc.LotNo = VVendRcvdDetail_Simple.LotNo) AND (@ExcludeReWorkLots = 0 OR ISNULL(VVendRcvdDetail_Simple.ReWorkLot, 0) = 0) AND RcvdQty-IssQty-ISNULL(Wastage,0)-ISNULL(ReWorkQty,0)>0 AND EntryID NOT IN(SELECT Rcvd_RefID FROM VendIssdDetail) AND ISNULL(Opening_RefID,0)=0 GROUP BY VVendRcvdDetail_Simple.ItemCode,CustCode,VVendRcvdDetail_Simple.OrderNo) Tab1 GROUP BY OrderNo,ItemCode) TabLots ON VFOrderItems.OrderNo=TabLots.OrderNo AND VFOrderItems.CompItemCode=TabLots.ItemCode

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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty    FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode, InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
	SELECT Items.ItemID,Items.ItemName,Qty,OrderNo,VFOrderItems.CompItemCode,InHand,TabSF.SFQty,ForgingStock,QtyToRcv,TotalOrdersQty,MinLevel,InProcessLotsQty,InProcessLotsQtyB4,OpenPOQty,TabForgingStock.RMID,TabForgingStock.Description,RMID1,0,VFOrderItems.ItemCode,DT AS OrderDT,OrderDeliveryDT,Quality,Packaging,TotalCurrentOrderQty,InternalRefNo,ItemQuality,VFOrderItems.ItemCode,CustCode,DeliveryDT,DeliveryStatus,ItemSize,SizeUnit,ItemGroup,Remarks,0,0,0,0,0,0,0,0,'','','',NULL,0,0,0,0 AS TotalPlannedQty     FROM VFOrderItems
		INNER JOIN VItems_WithFinishedStock_Simple Items ON VFOrderItems.CompItemCode=Items.ItemID
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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


-- ====================================================================================================
-- Centralized Application Audit Trail (dbo.AppAuditLog) & MenuOptions Permission (Idempotent)
-- ====================================================================================================
IF OBJECT_ID('dbo.AppAuditLog', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.AppAuditLog (
        Id            BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_AppAuditLog PRIMARY KEY CLUSTERED,
        ChangedAt     DATETIME2(0) NOT NULL CONSTRAINT DF_AppAuditLog_ChangedAt DEFAULT (GETDATE()),
        UserName      NVARCHAR(100) NOT NULL,
        MachineName   NVARCHAR(100) NULL,
        Module        NVARCHAR(50) NOT NULL,
        TableName     NVARCHAR(128) NOT NULL,
        RecordKey     NVARCHAR(150) NOT NULL,
        Action        NVARCHAR(20) NOT NULL,
        Summary       NVARCHAR(500) NULL,
        OldValuesJson NVARCHAR(MAX) NULL,
        NewValuesJson NVARCHAR(MAX) NULL
    );
END
GO

IF OBJECT_ID('dbo.AppAuditLog', 'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.AppAuditLog') AND name = 'IX_AppAuditLog_ChangedAt')
BEGIN
    CREATE NONCLUSTERED INDEX IX_AppAuditLog_ChangedAt
        ON dbo.AppAuditLog (ChangedAt DESC)
        INCLUDE (UserName, Module, TableName, RecordKey, Action);
END
GO

IF OBJECT_ID('dbo.AppAuditLog', 'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.AppAuditLog') AND name = 'IX_AppAuditLog_UserName_ChangedAt')
BEGIN
    CREATE NONCLUSTERED INDEX IX_AppAuditLog_UserName_ChangedAt
        ON dbo.AppAuditLog (UserName, ChangedAt DESC);
END
GO

IF OBJECT_ID('dbo.AppAuditLog', 'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.AppAuditLog') AND name = 'IX_AppAuditLog_Table_RecordKey')
BEGIN
    CREATE NONCLUSTERED INDEX IX_AppAuditLog_Table_RecordKey
        ON dbo.AppAuditLog (TableName, RecordKey);
END
GO

IF OBJECT_ID('dbo.MenuOptions', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.MenuOptions WHERE OptionID = 'SetupAuditLog')
    BEGIN
        INSERT INTO dbo.MenuOptions (OptionID, OptionName, ModuleName, FormName)
        VALUES ('SetupAuditLog', 'System Audit Trail', 'Setup', NULL);
    END
END
GO


-- ====================================================================================================
-- Idle Auto-Logout Configuration (GeneralData + Users.ExemptIdleTimeout) — Idempotent
-- ====================================================================================================
IF OBJECT_ID('dbo.GeneralData', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'IdleTimeoutEnabled')
        INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES ('IdleTimeoutEnabled', 'True');

    IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'IdleTimeoutMinutes')
        INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES ('IdleTimeoutMinutes', '30');
END
GO

IF OBJECT_ID('dbo.Users', 'U') IS NOT NULL
   AND COL_LENGTH('dbo.Users', 'ExemptIdleTimeout') IS NULL
BEGIN
    ALTER TABLE dbo.Users
        ADD ExemptIdleTimeout BIT NOT NULL
            CONSTRAINT DF_Users_ExemptIdleTimeout DEFAULT (0);
END
GO


-- ====================================================================================================
-- VVendRcvdDetailWastageDetail: Use cumulative SUM(Rate) from VMakerRepair grouped by Rcvd_RefID
-- (falls back to vendRcvdDetail.Rate when no VMakerRepair rows exist; preserves real data type)
-- ====================================================================================================
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVendRcvdDetailWastageDetail]
AS
SELECT dbo.VendRcvdDetailWastageDetail.EntryID, dbo.VendRcvdDetailWastageDetail.VRD_RefID, dbo.VendRcvdDetailWastageDetail.Wastage_RefID, dbo.VendRcvdDetailWastageDetail.Qty, dbo.VendReceived.VendID, dbo.vendRcvdDetail.ItemCode, dbo.vendRcvdDetail.OrderNo,
         CAST(ISNULL(MR.TotalRate, dbo.vendRcvdDetail.Rate) AS real) AS Rate,
         dbo.Makers.VendID1, dbo.Makers.VenderName, dbo.Items.ItemName,
         dbo.WastageTypes.WastageType, dbo.vendRcvdDetail.LotNo, CAST(CONVERT(Varchar(50), dbo.VendReceived.DT, 6) AS DATETIME) AS OnlyDT, dbo.WastageTypes.WastageName, dbo.vendRcvdDetail.Opening_RefID, dbo.Items.GroupID, dbo.vendRcvdDetail.ProcessID, dbo.VendIssued.MasterPONo, dbo.vendRcvdDetail.ReWorkQty, dbo.vendRcvdDetail.ReWorkLot,
         dbo.vendRcvdDetail.Wastage, dbo.FCustomerOrders.CustCode, dbo.Items.CatID, dbo.VendReceived.DT, Processes_1.Description, Makers_1.VendID AS ChargeTo_VendID, Makers_1.VendID1 AS ChargeTo_VendID1, Makers_1.VenderName AS ChargeTo_VenderName, dbo.VendRcvdDetailWastageDetail.HandlingBy, Processes_1.Description AS Process_ChargeTo,
         Makers_1.VendID1 AS VendID1_ChargeTo, Makers_1.VenderName AS VenderName_ChargeTo, Makers_1.VendID AS VendID_ChargeTo
FROM  dbo.Processes RIGHT OUTER JOIN
         dbo.VendReceived AS VendReceived_1 ON dbo.Processes.ProcessID = VendReceived_1.ProcessID LEFT OUTER JOIN
         dbo.Makers AS Makers_2 ON VendReceived_1.VendID = Makers_2.VendID RIGHT OUTER JOIN
         dbo.vendRcvdDetail AS vendRcvdDetail_1 RIGHT OUTER JOIN
         dbo.VendRcvdDetailWastageDetail INNER JOIN
         dbo.vendRcvdDetail ON dbo.VendRcvdDetailWastageDetail.VRD_RefID = dbo.vendRcvdDetail.EntryID INNER JOIN
         dbo.VendReceived ON dbo.vendRcvdDetail.RefID = dbo.VendReceived.EntryID INNER JOIN
         dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID INNER JOIN
         dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID INNER JOIN
         dbo.WastageTypes ON dbo.VendRcvdDetailWastageDetail.Wastage_RefID = dbo.WastageTypes.EntryID INNER JOIN
         dbo.VendIssued ON dbo.VendReceived.Issuance_RefID = dbo.VendIssued.EntryID INNER JOIN
         dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo INNER JOIN
         dbo.Processes AS Processes_1 ON dbo.vendRcvdDetail.ProcessID = Processes_1.ProcessID ON vendRcvdDetail_1.EntryID = dbo.VendRcvdDetailWastageDetail.ReturnTo_VRD_RefID LEFT OUTER JOIN
         dbo.Makers AS Makers_1 ON dbo.VendRcvdDetailWastageDetail.VendID = Makers_1.VendID ON VendReceived_1.EntryID = vendRcvdDetail_1.RefID LEFT OUTER JOIN
         (SELECT Rcvd_RefID, SUM(Rate) AS TotalRate FROM dbo.VMakerRepair GROUP BY Rcvd_RefID) AS MR ON dbo.VendRcvdDetailWastageDetail.VRD_RefID = MR.Rcvd_RefID
GO


-- ====================================================================================================
-- ProcessMaturityMapping table + VVendReceivingList.IsMaturityProcessReceived (Non-Billed / Mature)
-- ====================================================================================================
IF OBJECT_ID('dbo.ProcessMaturityMapping', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ProcessMaturityMapping (
        EntryID           INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ProcessMaturityMapping PRIMARY KEY,
        ProcessID         INT NOT NULL,
        MaturityProcessID INT NOT NULL,
        CONSTRAINT UQ_ProcessMaturityMapping_ProcessID UNIQUE (ProcessID)
    );
END
GO

IF OBJECT_ID('dbo.ProcessMaturityMapping', 'U') IS NOT NULL
   AND OBJECT_ID('dbo.Processes', 'U') IS NOT NULL
BEGIN
    ;WITH DesiredMappings AS (
        SELECT 'Forging' AS SrcDesc, '101' AS SrcCode, '77' AS MatCode
        UNION ALL SELECT 'Filing', '03', '62'
        UNION ALL SELECT 'First Polishing', '79', '62'
        UNION ALL SELECT 'Filling + F-Polishing', '101', '62'
        UNION ALL SELECT 'Ready Finish', '32', '94'
    )
    INSERT INTO dbo.ProcessMaturityMapping (ProcessID, MaturityProcessID)
    SELECT src.ProcessID, mat.ProcessID
    FROM DesiredMappings dm
    CROSS APPLY (
        SELECT TOP (1) p.ProcessID
        FROM dbo.Processes p
        WHERE LTRIM(RTRIM(p.Description)) = dm.SrcDesc
           OR (LTRIM(RTRIM(p.Code)) = dm.SrcCode AND dm.SrcCode <> '101')
        ORDER BY CASE WHEN LTRIM(RTRIM(p.Description)) = dm.SrcDesc THEN 0 ELSE 1 END, p.ProcessID
    ) src
    CROSS APPLY (
        SELECT TOP (1) p.ProcessID
        FROM dbo.Processes p
        WHERE LTRIM(RTRIM(p.Code)) = dm.MatCode
        ORDER BY p.ProcessID
    ) mat
    WHERE NOT EXISTS (
        SELECT 1 FROM dbo.ProcessMaturityMapping existing WHERE existing.ProcessID = src.ProcessID
    );
END
GO

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVendReceivingList]
AS
SELECT
    dbo.VendReceived.EntryID,
    dbo.VendReceived.VendID,
    dbo.VendReceived.DT,
    dbo.VendReceived.UserID,
    dbo.VendReceived.ProcessID,
    dbo.vendRcvdDetail.RecieptID,
    dbo.vendRcvdDetail.ItemCode,
    dbo.vendRcvdDetail.RcvdQty,
    dbo.vendRcvdDetail.Wastage,
    dbo.vendRcvdDetail.LostQty,
    dbo.Makers.VenderName,
    dbo.Makers.VendID1,
    CAST(CONVERT(varchar(10), dbo.VendReceived.DT, 1) AS datetime) AS OnlyDT,
    dbo.vendRcvdDetail.ReqAuth,
    dbo.VendReceived.Issuance_RefID,
    dbo.Processes.Description,
    dbo.ItemProcesses.Scanning,
    dbo.vendRcvdDetail.LotNo,
    dbo.vendRcvdDetail.NextProcessID,
    dbo.vendRcvdDetail.IssQty,
    dbo.vendRcvdDetail.EntryID AS VRD_EntryID,
    dbo.vendRcvdDetail.Opening_RefID,
    dbo.Items.CatID,
    dbo.vendRcvdDetail.OrderNo,
    dbo.VendIssued.MasterPONo,
    dbo.vendRcvdDetail.ReWorkLot,
    FOrderItems.CompItemCode,
    dbo.vendRcvdDetail.ReWorkQty,
    dbo.FCustomerOrders.CustCode,
    dbo.Items.ItemName,
    dbo.Items.ItemSize,
    dbo.Items.SizeUnit,
    dbo.Items.Type,
    dbo.Items.GroupID,
    dbo.ItemGroups.Description AS ItemGroup,
    dbo.VendReceived.EmpID,
    T1.VRD_From_RefID,
    dbo.VendIssued.DT AS IssDT,
    dbo.VendIssdDetail.IssQty AS Issuance_IssQty,
    dbo.VendIssdDetail.RcvdQty AS Issuance_RcvdQty,
    TEmp.Empoloyees,
    TDL.VRD_RefID,
    dbo.VendIssdDetail.ReturnDT,
    dbo.MakerPostedBillsDetail_Receivings.EntryID AS MPB_D_EntryID,
    dbo.MakerPostedBills.BillNo,
    dbo.FCustomerOrders.InternalRefNo,
    FOrderItems.OrderQty,
    dbo.VendIssued.Closed,
    dbo.VItems_Complaints.ItemID AS ComplaintItemID,
    dbo.Lots_List.Batch_No,
    dbo.Lots_List.Mill_Certificate_No,
    dbo.Items.TipSize,
    dbo.VendReceived.EntryDT,
    dbo.Employees.Phone1,
    dbo.VHubSupervisors.Hub_Name,
    dbo.VHubSupervisors.Supervisors,
    ISNULL(TDL.DispatchQty, 0) AS DispatchQty,
    ISNULL(TTRF.StoreTransferQty, 0) AS StoreTransferQty,
    CASE WHEN TLC.LotNo IS NOT NULL THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsLotClosed,
    dbo.VendIssued.BillingDays,
    dbo.VendIssdDetail.Rate,
    TLotDispatch.DispatchListNo,
    TTRFLD.TTRFD_EntryID,
    TRunLot.Lot_Current_Process,
    TTotalRcvd.Total_Rcvd_Qty,
    TTRFLD.Shelf_RefID,
    TTRFLD.StoreName,
    TTRFLD.RackNo,
    TTRFLD.ShelfNo,
    CASE WHEN TCloseProc.HasClosedProc = 1 THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsClosingProcessReceived,
    CASE WHEN TMatureProc.HasMatureProc = 1 THEN CAST(1 AS bit) ELSE CAST(0 AS bit) END AS IsMaturityProcessReceived
FROM dbo.VendReceived
INNER JOIN dbo.vendRcvdDetail ON dbo.VendReceived.EntryID = dbo.vendRcvdDetail.RefID
INNER JOIN dbo.Makers ON dbo.VendReceived.VendID = dbo.Makers.VendID
INNER JOIN dbo.Processes ON dbo.VendReceived.ProcessID = dbo.Processes.ProcessID
INNER JOIN dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID
LEFT OUTER JOIN dbo.Employees ON dbo.VendReceived.EmpID = dbo.Employees.empid
LEFT OUTER JOIN dbo.Lots_List ON dbo.vendRcvdDetail.LotNo = dbo.Lots_List.LotNo
LEFT OUTER JOIN dbo.FCustomerOrders ON dbo.vendRcvdDetail.OrderNo = dbo.FCustomerOrders.OrderNo
LEFT OUTER JOIN dbo.VItems_Complaints ON dbo.Items.ItemID = dbo.VItems_Complaints.ItemID
LEFT OUTER JOIN dbo.MakerPostedBillsDetail_Receivings ON dbo.vendRcvdDetail.EntryID = dbo.MakerPostedBillsDetail_Receivings.VRD_RefID
LEFT OUTER JOIN dbo.MakerPostedBills ON dbo.MakerPostedBillsDetail_Receivings.MPB_RefID = dbo.MakerPostedBills.EntryID
LEFT OUTER JOIN dbo.VendIssdDetail ON dbo.vendRcvdDetail.Issue_RefID = dbo.VendIssdDetail.EntryID
LEFT OUTER JOIN dbo.VendIssued ON dbo.VendIssdDetail.RefID = dbo.VendIssued.EntryID
LEFT OUTER JOIN dbo.ItemGroups ON dbo.Items.GroupID = dbo.ItemGroups.ID
LEFT OUTER JOIN dbo.ItemProcesses
    ON dbo.Processes.ProcessID = dbo.ItemProcesses.ProcessID
   AND dbo.vendRcvdDetail.ItemCode = dbo.ItemProcesses.ItemID
   AND dbo.VendReceived.ProcessID = dbo.ItemProcesses.ProcessID
LEFT OUTER JOIN dbo.Lots_Closed AS TLC ON dbo.vendRcvdDetail.LotNo = TLC.LotNo
LEFT OUTER JOIN dbo.ItemProcessGroups ON dbo.vendRcvdDetail.ItemCode = dbo.ItemProcessGroups.ItemID
LEFT OUTER JOIN dbo.ProcessGroupsProcesses
    ON dbo.ItemProcessGroups.PG_RefID = dbo.ProcessGroupsProcesses.Group_RefID
   AND dbo.VendReceived.ProcessID = dbo.ProcessGroupsProcesses.Process_RefID
LEFT OUTER JOIN dbo.VHubSupervisors
    ON dbo.ProcessGroupsProcesses.Group_RefID = dbo.VHubSupervisors.GroupID
   AND dbo.ProcessGroupsProcesses.Hub_Name = dbo.VHubSupervisors.Hub_Name
OUTER APPLY (
    SELECT CAST(ISNULL(STRING_AGG(CAST(E.Name AS VARCHAR(1000)), ', '), '') AS VARCHAR(1000)) AS Empoloyees
    FROM dbo.VendReceived_Employees AS VRE
    INNER JOIN dbo.Employees AS E ON VRE.EmpID = E.empid
    WHERE VRE.VR_RefID = dbo.VendReceived.EntryID
) AS TEmp
OUTER APPLY (
    SELECT foi.CompItemCode, SUM(foi.Qty) AS OrderQty
    FROM dbo.VFOrderItems AS foi
    WHERE foi.OrderNo = dbo.vendRcvdDetail.OrderNo
      AND foi.CompItemCode = dbo.vendRcvdDetail.ItemCode
    GROUP BY foi.CompItemCode
) AS FOrderItems
OUTER APPLY (
    SELECT TOP (1) ltd.VRD_From_RefID
    FROM dbo.LotTransferDetails AS ltd
    WHERE ltd.Type = 1
      AND ltd.VRD_From_RefID = dbo.vendRcvdDetail.EntryID
) AS T1
OUTER APPLY (
    SELECT dld.VRD_RefID, SUM(dld.Qty) AS DispatchQty
    FROM dbo.DispatchListDetail_VRD AS dld
    WHERE dld.VRD_RefID = dbo.vendRcvdDetail.EntryID
    GROUP BY dld.VRD_RefID
) AS TDL
OUTER APPLY (
    SELECT MAX(dl.DispatchListNo) AS DispatchListNo
    FROM dbo.vendRcvdDetail AS vrd2
    INNER JOIN dbo.DispatchListDetail_VRD AS dld2 ON vrd2.EntryID = dld2.VRD_RefID
    INNER JOIN dbo.DispatchListDetail_Inners AS dldi ON dld2.DLDC_RefID = dldi.EntryID
    INNER JOIN dbo.DispatchListDetails_Adv AS dlda ON dldi.RefID = dlda.EntryID
    INNER JOIN dbo.DispatchList AS dl ON dlda.RefID = dl.EntryID
    WHERE vrd2.LotNo = dbo.vendRcvdDetail.LotNo
) AS TLotDispatch
OUTER APPLY (
    SELECT
        MAX(trf.EntryID) AS TTRFD_EntryID,
        MAX(pl.Shelf_RefID) AS Shelf_RefID,
        MAX(pl.StoreName) AS StoreName,
        MAX(pl.ShelfNo) AS ShelfNo,
        MAX(pl.RackNo) AS RackNo
    FROM dbo.vendRcvdDetail AS vrd3
    INNER JOIN dbo.TransferredToReadyFinishLotsDetail AS trf ON vrd3.EntryID = trf.VRD_RefID
    INNER JOIN dbo.TransferredToReadyFinishLots AS trfh ON trf.RefID = trfh.EntryID
    LEFT OUTER JOIN dbo.VRcvItemsSimpleDetail_Placement AS pl ON trfh.EntryID = pl.TTRFLD_RefID
    WHERE vrd3.LotNo = dbo.vendRcvdDetail.LotNo
) AS TTRFLD
OUTER APPLY (
    SELECT SUM(trf2.Qty) AS StoreTransferQty
    FROM dbo.TransferredToReadyFinishLotsDetail AS trf2
    WHERE trf2.VRD_RefID = dbo.vendRcvdDetail.EntryID
) AS TTRF
OUTER APPLY (
    SELECT SUM(vrd4.RcvdQty) AS Total_Rcvd_Qty
    FROM dbo.vendRcvdDetail AS vrd4
    WHERE dbo.vendRcvdDetail.Issue_RefID <> 0
      AND vrd4.Issue_RefID = dbo.vendRcvdDetail.Issue_RefID
) AS TTotalRcvd
OUTER APPLY (
    SELECT TOP (1) rl.Description AS Lot_Current_Process
    FROM dbo.VRunningLots_Simple_Main AS rl
    WHERE TLC.LotNo IS NULL
      AND dbo.vendRcvdDetail.LotNo <> '0'
      AND rl.LotNo = dbo.vendRcvdDetail.LotNo
    ORDER BY rl.SNO DESC
) AS TRunLot
OUTER APPLY (
    SELECT TOP (1) 1 AS HasClosedProc
    FROM dbo.vendRcvdDetail AS vrdClose
    INNER JOIN dbo.GeneralData AS gdClose
        ON gdClose.DataName = 'ReceivingList_ClosingProcessID'
       AND LTRIM(RTRIM(ISNULL(gdClose.DataValue, ''))) <> ''
       AND PATINDEX('%[^0-9]%', LTRIM(RTRIM(gdClose.DataValue))) = 0
       AND vrdClose.ProcessID = CAST(LTRIM(RTRIM(gdClose.DataValue)) AS INT)
    WHERE dbo.vendRcvdDetail.LotNo IS NOT NULL
      AND dbo.vendRcvdDetail.LotNo <> '0'
      AND vrdClose.LotNo = dbo.vendRcvdDetail.LotNo
) AS TCloseProc
OUTER APPLY (
    SELECT TOP (1) 1 AS HasMatureProc
    FROM dbo.ProcessMaturityMapping AS pmm
    INNER JOIN dbo.vendRcvdDetail AS vrdMat
        ON vrdMat.ProcessID = pmm.MaturityProcessID
    WHERE pmm.ProcessID = dbo.VendReceived.ProcessID
      AND dbo.vendRcvdDetail.LotNo IS NOT NULL
      AND dbo.vendRcvdDetail.LotNo <> '0'
      AND vrdMat.LotNo = dbo.vendRcvdDetail.LotNo
) AS TMatureProc
GO

IF OBJECT_ID('dbo.vendRcvdDetail', 'U') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1
       FROM sys.indexes
       WHERE object_id = OBJECT_ID('dbo.vendRcvdDetail')
         AND name = 'IX_VendRcvdDetail_LotNo_ProcessID'
   )
BEGIN
    CREATE NONCLUSTERED INDEX IX_VendRcvdDetail_LotNo_ProcessID
        ON dbo.vendRcvdDetail (LotNo, ProcessID);
END
GO


-- ====================================================================================================
-- Scheduled WhatsApp Alerts (Wrangler / Multi-Client) â€” Database-Independent & Idempotent
-- ====================================================================================================
IF OBJECT_ID('dbo.ScheduledWhatsAppAlerts', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ScheduledWhatsAppAlerts (
        AlertID        INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ScheduledWhatsAppAlerts PRIMARY KEY,
        AlertKey       VARCHAR(64)       NOT NULL CONSTRAINT UQ_ScheduledWhatsAppAlerts_Key UNIQUE,
        AlertName      NVARCHAR(150)     NOT NULL,
        Category       NVARCHAR(50)      NOT NULL,
        Description    NVARCHAR(300)     NULL,
        DeliveryFormat VARCHAR(20)       NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_Format DEFAULT ('PDF'),
        ScheduleTime   VARCHAR(5)        NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_Time DEFAULT ('18:00'),
        SkipSunday     BIT               NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_SkipSun DEFAULT (1),
        SkipIfEmpty    BIT               NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_SkipEmpty DEFAULT (1),
        Enabled        BIT               NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_Enabled DEFAULT (0),
        Recipients     NVARCHAR(MAX)     NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_Recipients DEFAULT (''),
        LastSentDate   DATE              NULL,
        LastRunAt      DATETIME          NULL,
        LastStatus     NVARCHAR(400)     NULL,
        DisplayOrder   INT               NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlerts_Order DEFAULT (0)
    );
END
GO

IF OBJECT_ID('dbo.ScheduledWhatsAppAlertLog', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.ScheduledWhatsAppAlertLog (
        LogID           BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ScheduledWhatsAppAlertLog PRIMARY KEY,
        AlertKey        VARCHAR(64)          NOT NULL,
        RunAt           DATETIME             NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlertLog_RunAt DEFAULT (GETDATE()),
        TriggeredBy     NVARCHAR(100)        NOT NULL,
        RecipientsCount INT                  NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlertLog_RecipCnt DEFAULT (0),
        SuccessCount    INT                  NOT NULL CONSTRAINT DF_ScheduledWhatsAppAlertLog_SuccCnt DEFAULT (0),
        Status          NVARCHAR(30)         NOT NULL,
        Details         NVARCHAR(1000)       NULL
    );

    CREATE NONCLUSTERED INDEX IX_ScheduledWhatsAppAlertLog_Key_RunAt
        ON dbo.ScheduledWhatsAppAlertLog (AlertKey, RunAt DESC);
END
GO

IF OBJECT_ID('dbo.ScheduledWhatsAppAlerts', 'U') IS NOT NULL
BEGIN
    ;WITH SeedAlerts AS (
        SELECT 'BANK_VOUCHER' AS AlertKey, N'Bank Vouchers (BPV)' AS AlertName, N'Accounts' AS Category, N'Daily Bank Payment Vouchers (VoucherList.rpt)' AS Description, 'PDF' AS DeliveryFormat, '18:00' AS ScheduleTime, 1 AS DisplayOrder
        UNION ALL SELECT 'DAILY_CASH_BOOK', N'Daily Cash Book', N'Accounts', N'Daily Cash Book summary & entries (CashBookReport.rpt)', 'PDF', '18:00', 2
        UNION ALL SELECT 'NEW_PO', N'New Master POs', N'Production', N'Master POs issued today (IssuanceList.rpt)', 'PDF', '18:00', 3
        UNION ALL SELECT 'DAILY_MASTER_RECEIVING', N'Daily Master Receiving', N'Production', N'Master PO receivings recorded today (ReceivingList.rpt)', 'PDF', '18:00', 4
        UNION ALL SELECT 'DAILY_CLOSED_LOTS', N'Daily Closed Lots (Dispatch)', N'Production', N'Lots added to Dispatch List today with quantities', 'HTMLCard', '18:00', 5
        UNION ALL SELECT 'OPEN_LOTS_HT_IQC', N'Open Lots: 05-Heat Treatment & 62-IQC Sialkot', N'Production', N'Issued but not received lots at 05-Heat Treatment and 62-iqc 100% @ sialkot', 'HTMLCard', '18:00', 6
        UNION ALL SELECT 'OVERDUE_1DAY_DULL_SETTING', N'> 1 Day Open: 19-Dull Brush & 86-Setting (Final)', N'Production', N'Issued > 1 day ago and not received at 19-Final - Dull Brush and 86-Setting (Final)', 'HTMLCard', '18:00', 7
        UNION ALL SELECT 'OVERDUE_1DAY_CLOSED_POS', N'> 1 Day Past Target Date (POs)', N'Production', N'Maker POs overdue by more than 1 day past target/return date', 'HTMLCard', '18:00', 8
        UNION ALL SELECT 'LOTS_DELAYED_PROCESS', N'Lots Delayed at Process (Delivery Date)', N'Production', N'Lots delayed at process based on delivery date (Lots_Delayed.rpt)', 'PDF', '18:00', 9
        UNION ALL SELECT 'LOTS_DELAYED_PO', N'Lots Delayed at PO (Delivery Date)', N'Production', N'Open PO lots past customer order delivery date', 'HTMLCard', '18:00', 10
        UNION ALL SELECT 'ORDER_CLOSING_DISPATCH', N'Order Closing â€” Dispatch & Closing Report', N'Export', N'Orders dispatched/closed today with ordered vs dispatched qty', 'HTMLCard', '18:00', 11
        UNION ALL SELECT 'FINALIZED_DISPATCH', N'Updated Dispatch List (Finalized)', N'Export', N'Dispatch lists finalized today (DispatchListFinal.rpt)', 'PDF', '18:00', 12
        UNION ALL SELECT 'DAILY_ATTENDANCE_LATE', N'Daily Attendance & Late Coming', N'Payroll', N'Late coming & absent summary reports (LateAttReportDeptwise + Absent Sheet)', 'PDF', '09:30', 13
        UNION ALL SELECT 'NEW_HIRE', N'New Hire in System', N'Payroll', N'Employees hired today (NewHiredEmployees.rpt)', 'PDF', '18:00', 14
        UNION ALL SELECT 'TERMINATED_EMP', N'Terminated in System', N'Payroll', N'Employees marked inactive/terminated today (TerminatedEmployees.rpt)', 'PDF', '18:00', 15
    )
    INSERT INTO dbo.ScheduledWhatsAppAlerts (AlertKey, AlertName, Category, Description, DeliveryFormat, ScheduleTime, DisplayOrder)
    SELECT s.AlertKey, s.AlertName, s.Category, s.Description, s.DeliveryFormat, s.ScheduleTime, s.DisplayOrder
    FROM SeedAlerts s
    WHERE NOT EXISTS (
        SELECT 1 FROM dbo.ScheduledWhatsAppAlerts existing WHERE existing.AlertKey = s.AlertKey
    );
END
GO


IF OBJECT_ID('dbo.ScheduledWhatsAppAlerts', 'U') IS NOT NULL
   AND COL_LENGTH('dbo.ScheduledWhatsAppAlerts', 'DeliveryChannel') IS NULL
BEGIN
    ALTER TABLE dbo.ScheduledWhatsAppAlerts
        ADD DeliveryChannel VARCHAR(20) NOT NULL
            CONSTRAINT DF_ScheduledWhatsAppAlerts_Channel DEFAULT ('WhatsApp');
END
GO

IF OBJECT_ID('dbo.ScheduledWhatsAppAlerts', 'U') IS NOT NULL
   AND COL_LENGTH('dbo.ScheduledWhatsAppAlerts', 'EmailRecipients') IS NULL
BEGIN
    ALTER TABLE dbo.ScheduledWhatsAppAlerts
        ADD EmailRecipients NVARCHAR(MAX) NOT NULL
            CONSTRAINT DF_ScheduledWhatsAppAlerts_EmailRecip DEFAULT ('');
END
GO


-- ====================================================================================================
-- Financial Voucher Creation Approval Workflow (PendingVoucherApprovals + WorkflowConfigurations seed)
-- Database-independent & 100% Idempotent
-- ====================================================================================================
IF OBJECT_ID('dbo.PendingVoucherApprovals', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.PendingVoucherApprovals (
        RequestID      INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_PendingVoucherApprovals PRIMARY KEY,
        TaskItemId     INT               NULL,
        VoucherType    VARCHAR(20)       NOT NULL,
        VDate          DATETIME          NOT NULL,
        TotalAmount    DECIMAL(18,2)     NOT NULL CONSTRAINT DF_PendingVoucherApprovals_TotalAmt DEFAULT (0),
        Summary        NVARCHAR(500)     NOT NULL CONSTRAINT DF_PendingVoucherApprovals_Summary DEFAULT (''),
        PayloadJson    NVARCHAR(MAX)     NOT NULL,
        ChqBookNo      NVARCHAR(50)      NULL,
        ChequeNo       NVARCHAR(50)      NULL,
        Status         VARCHAR(20)       NOT NULL CONSTRAINT DF_PendingVoucherApprovals_Status DEFAULT ('Pending'),
        RequestedBy    NVARCHAR(100)     NOT NULL,
        RequestedAt    DATETIME          NOT NULL CONSTRAINT DF_PendingVoucherApprovals_ReqAt DEFAULT (GETDATE()),
        ReviewedBy     NVARCHAR(100)     NULL,
        ReviewedAt     DATETIME          NULL,
        ReviewRemarks  NVARCHAR(500)     NULL,
        PostedVchrNo   VARCHAR(50)       NULL
    );

    CREATE NONCLUSTERED INDEX IX_PendingVoucherApprovals_Status_ReqAt
        ON dbo.PendingVoucherApprovals (Status, RequestedAt DESC);
END
GO

IF OBJECT_ID('dbo.WorkflowConfigurations', 'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM dbo.WorkflowConfigurations WHERE WorkflowCode = 'VoucherCreation')
BEGIN
    INSERT INTO dbo.WorkflowConfigurations
        (WorkflowCode, WorkflowName, Module, Description, IsEnabled, ApproverRole, UpdatedDate, UpdatedBy)
    VALUES
        (
            'VoucherCreation',
            'Financial Voucher Approval',
            'Accounts',
            'Require approval before posting financial vouchers (BPV, BRV, CPV, CRV, JV, OPV, ADJ) into the ledger.',
            0,
            'Director',
            GETDATE(),
            'System'
        );
END
GO

IF OBJECT_ID('dbo.WorkflowExemptRoles', 'U') IS NOT NULL
BEGIN
    IF NOT EXISTS (SELECT 1 FROM dbo.WorkflowExemptRoles WHERE WorkflowCode = 'VoucherCreation' AND RoleName = 'Director')
        INSERT INTO dbo.WorkflowExemptRoles (WorkflowCode, RoleName) VALUES ('VoucherCreation', 'Director');

    IF NOT EXISTS (SELECT 1 FROM dbo.WorkflowExemptRoles WHERE WorkflowCode = 'VoucherCreation' AND RoleName = 'Admin')
        INSERT INTO dbo.WorkflowExemptRoles (WorkflowCode, RoleName) VALUES ('VoucherCreation', 'Admin');

    IF NOT EXISTS (SELECT 1 FROM dbo.WorkflowExemptRoles WHERE WorkflowCode = 'VoucherCreation' AND RoleName = 'Administrator')
        INSERT INTO dbo.WorkflowExemptRoles (WorkflowCode, RoleName) VALUES ('VoucherCreation', 'Administrator');
END
GO



-- ============================================================================
-- Order Status Valuation & Customer-wise Booked Inventory Valuation Reports
-- 4 Stored Procedures for Crystal Reports (database-independent & idempotent)
-- Uses dbo.GeneralData (DataName = 'PackingProcessID') instead of hardcoded ProcessID.
-- ============================================================================

IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'PackingProcessID')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES ('PackingProcessID', '22');
END
GO

-- ============================================================================
-- 1. Order Status Valuation â€” Shipped / Un-Shipped (Finalized Dispatch)
--    Crystal Report: OrderStatusValuation_Shipped.rpt
-- ============================================================================
CREATE OR ALTER PROCEDURE dbo.SP_OrderStatusValuation_Shipped
    @DTFrom   DATETIME,
    @DTTo     DATETIME,
    @CustCode VARCHAR(50) = '',
    @OrderNo  VARCHAR(50) = '',
    @ItemCode VARCHAR(50) = '',
    @Status   VARCHAR(20) = 'ALL'
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @FromDate DATE = CAST(@DTFrom AS DATE);
    DECLARE @ToDate   DATE = CAST(@DTTo AS DATE);
    SET @CustCode = LTRIM(RTRIM(ISNULL(@CustCode, '')));
    SET @OrderNo  = LTRIM(RTRIM(ISNULL(@OrderNo, '')));
    SET @ItemCode = LTRIM(RTRIM(ISNULL(@ItemCode, '')));
    SET @Status   = UPPER(LTRIM(RTRIM(ISNULL(@Status, 'ALL'))));

    ;WITH OrderLines AS (
        SELECT
            o.CustCode,
            ISNULL(fc.Name, o.CustCode) AS CustomerName,
            o.OrderNo,
            ISNULL(o.InternalRefNo, '') AS InternalRefNo,
            o.DT AS OrderDate,
            COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')) AS TargetDate,
            oi.CompItemCode AS ArticleCode,
            ISNULL(oi.ItemCode, oi.CompItemCode) AS CustArticleCode,
            ISNULL(i.ItemName, '') AS Description,
            SUM(ISNULL(oi.Qty, 0)) AS OrderQty,
            CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 2)) AS UnitPrice,
            CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 2)) AS SemiFinishRate
        FROM dbo.FCustomerOrders o
        INNER JOIN dbo.FOrderItems oi ON oi.OrderNo = o.OrderNo
        INNER JOIN dbo.Items i ON i.ItemID = oi.CompItemCode
        LEFT JOIN dbo.ForeignCustomers fc ON fc.CustCode = o.CustCode AND fc.Country = o.Country
        WHERE CAST(o.DT AS DATE) BETWEEN @FromDate AND @ToDate
          AND (@CustCode = '' OR @CustCode = '0' OR o.CustCode = @CustCode)
          AND (@OrderNo = '' OR o.OrderNo LIKE '%' + @OrderNo + '%')
          AND (@ItemCode = '' OR oi.CompItemCode LIKE '%' + @ItemCode + '%' OR oi.ItemCode LIKE '%' + @ItemCode + '%')
        GROUP BY
            o.CustCode, ISNULL(fc.Name, o.CustCode), o.OrderNo, ISNULL(o.InternalRefNo, ''),
            o.DT, COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')),
            oi.CompItemCode, ISNULL(oi.ItemCode, oi.CompItemCode), ISNULL(i.ItemName, ''),
            ISNULL(i.ReadyFinishPrice, 0), ISNULL(i.FillingPrice, 0)
    ),
    ShippedAgg AS (
        SELECT
            d.OrderNo,
            d.ItemCode AS ArticleCode,
            SUM(ISNULL(d.Qty, 0)) AS ShippedQty
        FROM dbo.VDispatchListDetail_Adv d
        INNER JOIN dbo.DispatchList dl ON dl.EntryID = d.RefID
        WHERE ISNULL(dl.Finalyzed, 0) = 1
        GROUP BY d.OrderNo, d.ItemCode
    ),
    FinishStockAgg AS (
        SELECT ItemID, SUM(ISNULL(InHand, 0)) AS FinishStockQty
        FROM dbo.VItems_WithFinishedStock_Simple
        GROUP BY ItemID
    ),
    SFStockAgg AS (
        SELECT ItemID, SUM(ISNULL(Qty, 0)) AS SFStockQty
        FROM dbo.VItemSFStock
        GROUP BY ItemID
    ),
    NextShipDate AS (
        SELECT
            sd.OrderNo,
            COALESCE(
                NULLIF(sd.DT5, '1900-01-01'),
                NULLIF(sd.DT4, '1900-01-01'),
                NULLIF(sd.DT3, '1900-01-01'),
                NULLIF(sd.DT2, '1900-01-01'),
                NULLIF(sd.DT1, '1900-01-01'),
                NULLIF(sd.OriginalDelivery, '1900-01-01')
            ) AS ExpectedDispatchDate
        FROM dbo.FCustomerOrders_ShippingDates sd
    ),
    FinalData AS (
        SELECT
            ol.CustCode,
            ol.CustomerName,
            ol.OrderNo,
            ol.InternalRefNo,
            ol.OrderDate,
            ol.TargetDate,
            ISNULL(nsd.ExpectedDispatchDate, ol.TargetDate) AS ExpectedDispatchDate,
            ol.ArticleCode,
            ol.CustArticleCode,
            ol.Description,
            ol.OrderQty,
            ISNULL(sa.ShippedQty, 0) AS ShippedQty,
            CASE WHEN ol.OrderQty - ISNULL(sa.ShippedQty, 0) > 0 THEN ol.OrderQty - ISNULL(sa.ShippedQty, 0) ELSE 0 END AS UnShippedQty,
            ol.UnitPrice,
            CAST(ol.OrderQty * ol.UnitPrice AS DECIMAL(18, 2)) AS OrderValue,
            CAST(ISNULL(sa.ShippedQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS ShippedValue,
            CAST((CASE WHEN ol.OrderQty - ISNULL(sa.ShippedQty, 0) > 0 THEN ol.OrderQty - ISNULL(sa.ShippedQty, 0) ELSE 0 END) * ol.UnitPrice AS DECIMAL(18, 2)) AS UnShippedValue,
            CASE
                WHEN ISNULL(sa.ShippedQty, 0) >= ol.OrderQty AND ol.OrderQty > 0 THEN 'Shipped'
                WHEN ISNULL(sa.ShippedQty, 0) > 0 THEN 'Partial'
                ELSE 'Un-Shipped'
            END AS OrderStatus,
            ISNULL(fs.FinishStockQty, 0) AS FinishStockQty,
            CAST(ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS FinishStockValue,
            ISNULL(sf.SFStockQty, 0) AS SFStockQty,
            CAST(ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate AS DECIMAL(18, 2)) AS SFStockValue,
            CAST((ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice) + (ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate) AS DECIMAL(18, 2)) AS TotalInventoryValue
        FROM OrderLines ol
        LEFT JOIN ShippedAgg sa ON sa.OrderNo = ol.OrderNo AND sa.ArticleCode = ol.ArticleCode
        LEFT JOIN FinishStockAgg fs ON fs.ItemID = ol.ArticleCode
        LEFT JOIN SFStockAgg sf ON sf.ItemID = ol.ArticleCode
        LEFT JOIN NextShipDate nsd ON nsd.OrderNo = ol.OrderNo
    )
    SELECT *
    FROM FinalData
    WHERE @Status = 'ALL'
       OR (@Status = 'SHIPPED' AND OrderStatus = 'Shipped')
       OR (@Status = 'PARTIAL' AND OrderStatus = 'Partial')
       OR (@Status IN ('UNSHIPPED', 'UN-SHIPPED') AND OrderStatus = 'Un-Shipped')
    ORDER BY CustCode, OrderDate, OrderNo, ArticleCode;
END
GO

-- ============================================================================
-- 2. Order Status Valuation â€” Packed / Un-Packed (GeneralData: PackingProcessID)
--    Crystal Report: OrderStatusValuation_Packed.rpt
-- ============================================================================
CREATE OR ALTER PROCEDURE dbo.SP_OrderStatusValuation_Packed
    @DTFrom   DATETIME,
    @DTTo     DATETIME,
    @CustCode VARCHAR(50) = '',
    @OrderNo  VARCHAR(50) = '',
    @ItemCode VARCHAR(50) = '',
    @Status   VARCHAR(20) = 'ALL'
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @FromDate DATE = CAST(@DTFrom AS DATE);
    DECLARE @ToDate   DATE = CAST(@DTTo AS DATE);
    SET @CustCode = LTRIM(RTRIM(ISNULL(@CustCode, '')));
    SET @OrderNo  = LTRIM(RTRIM(ISNULL(@OrderNo, '')));
    SET @ItemCode = LTRIM(RTRIM(ISNULL(@ItemCode, '')));
    SET @Status   = UPPER(LTRIM(RTRIM(ISNULL(@Status, 'ALL'))));

    DECLARE @PackedProcessID INT = 0;
    SELECT TOP 1 @PackedProcessID = TRY_CAST(LTRIM(RTRIM(DataValue)) AS INT)
    FROM dbo.GeneralData
    WHERE DataName = 'PackingProcessID';
    SET @PackedProcessID = ISNULL(@PackedProcessID, 0);

    DECLARE @PackedProcessName VARCHAR(150) = '';
    SELECT TOP 1 @PackedProcessName = ISNULL(Description, '')
    FROM dbo.Processes
    WHERE ProcessID = @PackedProcessID;

    ;WITH OrderLines AS (
        SELECT
            o.CustCode,
            ISNULL(fc.Name, o.CustCode) AS CustomerName,
            o.OrderNo,
            ISNULL(o.InternalRefNo, '') AS InternalRefNo,
            o.DT AS OrderDate,
            COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')) AS TargetDate,
            oi.CompItemCode AS ArticleCode,
            ISNULL(oi.ItemCode, oi.CompItemCode) AS CustArticleCode,
            ISNULL(i.ItemName, '') AS Description,
            SUM(ISNULL(oi.Qty, 0)) AS OrderQty,
            CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 2)) AS UnitPrice,
            CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 2)) AS SemiFinishRate
        FROM dbo.FCustomerOrders o
        INNER JOIN dbo.FOrderItems oi ON oi.OrderNo = o.OrderNo
        INNER JOIN dbo.Items i ON i.ItemID = oi.CompItemCode
        LEFT JOIN dbo.ForeignCustomers fc ON fc.CustCode = o.CustCode AND fc.Country = o.Country
        WHERE CAST(o.DT AS DATE) BETWEEN @FromDate AND @ToDate
          AND (@CustCode = '' OR @CustCode = '0' OR o.CustCode = @CustCode)
          AND (@OrderNo = '' OR o.OrderNo LIKE '%' + @OrderNo + '%')
          AND (@ItemCode = '' OR oi.CompItemCode LIKE '%' + @ItemCode + '%' OR oi.ItemCode LIKE '%' + @ItemCode + '%')
        GROUP BY
            o.CustCode, ISNULL(fc.Name, o.CustCode), o.OrderNo, ISNULL(o.InternalRefNo, ''),
            o.DT, COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')),
            oi.CompItemCode, ISNULL(oi.ItemCode, oi.CompItemCode), ISNULL(i.ItemName, ''),
            ISNULL(i.ReadyFinishPrice, 0), ISNULL(i.FillingPrice, 0)
    ),
    PackedAgg AS (
        SELECT
            vrd.OrderNo,
            vrd.ItemCode AS ArticleCode,
            SUM(CASE WHEN ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.ReWorkQty, 0) - ISNULL(vrd.Wastage, 0) > 0
                     THEN ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.ReWorkQty, 0) - ISNULL(vrd.Wastage, 0)
                     ELSE 0 END) AS PackedQty
        FROM dbo.VendRcvdDetail vrd
        WHERE vrd.ProcessID = @PackedProcessID
          AND ISNULL(vrd.ReqAuth, 0) = 0
        GROUP BY vrd.OrderNo, vrd.ItemCode
    ),
    FinishStockAgg AS (
        SELECT ItemID, SUM(ISNULL(InHand, 0)) AS FinishStockQty
        FROM dbo.VItems_WithFinishedStock_Simple
        GROUP BY ItemID
    ),
    SFStockAgg AS (
        SELECT ItemID, SUM(ISNULL(Qty, 0)) AS SFStockQty
        FROM dbo.VItemSFStock
        GROUP BY ItemID
    ),
    NextShipDate AS (
        SELECT
            sd.OrderNo,
            COALESCE(
                NULLIF(sd.DT5, '1900-01-01'),
                NULLIF(sd.DT4, '1900-01-01'),
                NULLIF(sd.DT3, '1900-01-01'),
                NULLIF(sd.DT2, '1900-01-01'),
                NULLIF(sd.DT1, '1900-01-01'),
                NULLIF(sd.OriginalDelivery, '1900-01-01')
            ) AS ExpectedDispatchDate
        FROM dbo.FCustomerOrders_ShippingDates sd
    ),
    FinalData AS (
        SELECT
            ol.CustCode,
            ol.CustomerName,
            ol.OrderNo,
            ol.InternalRefNo,
            ol.OrderDate,
            ol.TargetDate,
            ISNULL(nsd.ExpectedDispatchDate, ol.TargetDate) AS ExpectedDispatchDate,
            ol.ArticleCode,
            ol.CustArticleCode,
            ol.Description,
            ol.OrderQty,
            ISNULL(pa.PackedQty, 0) AS PackedQty,
            CASE WHEN ol.OrderQty - ISNULL(pa.PackedQty, 0) > 0 THEN ol.OrderQty - ISNULL(pa.PackedQty, 0) ELSE 0 END AS UnPackedQty,
            ol.UnitPrice,
            CAST(ol.OrderQty * ol.UnitPrice AS DECIMAL(18, 2)) AS OrderValue,
            CAST(ISNULL(pa.PackedQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS PackedValue,
            CAST((CASE WHEN ol.OrderQty - ISNULL(pa.PackedQty, 0) > 0 THEN ol.OrderQty - ISNULL(pa.PackedQty, 0) ELSE 0 END) * ol.UnitPrice AS DECIMAL(18, 2)) AS UnPackedValue,
            CASE
                WHEN ISNULL(pa.PackedQty, 0) >= ol.OrderQty AND ol.OrderQty > 0 THEN 'Packed'
                WHEN ISNULL(pa.PackedQty, 0) > 0 THEN 'Partial'
                ELSE 'Un-Packed'
            END AS OrderStatus,
            ISNULL(fs.FinishStockQty, 0) AS FinishStockQty,
            CAST(ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS FinishStockValue,
            ISNULL(sf.SFStockQty, 0) AS SFStockQty,
            CAST(ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate AS DECIMAL(18, 2)) AS SFStockValue,
            CAST((ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice) + (ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate) AS DECIMAL(18, 2)) AS TotalInventoryValue,
            @PackedProcessName AS PackedProcessName
        FROM OrderLines ol
        LEFT JOIN PackedAgg pa ON pa.OrderNo = ol.OrderNo AND pa.ArticleCode = ol.ArticleCode
        LEFT JOIN FinishStockAgg fs ON fs.ItemID = ol.ArticleCode
        LEFT JOIN SFStockAgg sf ON sf.ItemID = ol.ArticleCode
        LEFT JOIN NextShipDate nsd ON nsd.OrderNo = ol.OrderNo
    )
    SELECT *
    FROM FinalData
    WHERE @Status = 'ALL'
       OR (@Status IN ('PACKED', 'SHIPPED') AND OrderStatus = 'Packed')
       OR (@Status = 'PARTIAL' AND OrderStatus = 'Partial')
       OR (@Status IN ('UNPACKED', 'UN-PACKED', 'UNSHIPPED', 'UN-SHIPPED') AND OrderStatus = 'Un-Packed')
    ORDER BY CustCode, OrderDate, OrderNo, ArticleCode;
END
GO

-- ============================================================================
-- 3. Customer-wise Booked Inventory Valuation â€” Lot-wise
--    Crystal Report: BookedInventoryValuation_Lotwise.rpt
--    WIP Value = LotQtyWIP * Items.FillingPrice | Packed Value = PackedQty * Items.ReadyFinishPrice
-- ============================================================================
CREATE OR ALTER PROCEDURE dbo.SP_BookedInventoryValuation_Lotwise
    @DTFrom   DATETIME,
    @DTTo     DATETIME,
    @CustCode VARCHAR(50) = '',
    @OrderNo  VARCHAR(50) = '',
    @ItemCode VARCHAR(50) = '',
    @Status   VARCHAR(20) = 'ALL',
    @LotNo    VARCHAR(50) = ''
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @FromDate DATE = CAST(@DTFrom AS DATE);
    DECLARE @ToDate   DATE = CAST(@DTTo AS DATE);
    SET @CustCode = LTRIM(RTRIM(ISNULL(@CustCode, '')));
    SET @OrderNo  = LTRIM(RTRIM(ISNULL(@OrderNo, '')));
    SET @ItemCode = LTRIM(RTRIM(ISNULL(@ItemCode, '')));
    SET @Status   = UPPER(LTRIM(RTRIM(ISNULL(@Status, 'ALL'))));
    SET @LotNo    = LTRIM(RTRIM(ISNULL(@LotNo, '')));

    DECLARE @PackedProcessID INT = 0;
    SELECT TOP 1 @PackedProcessID = TRY_CAST(LTRIM(RTRIM(DataValue)) AS INT)
    FROM dbo.GeneralData
    WHERE DataName = 'PackingProcessID';
    SET @PackedProcessID = ISNULL(@PackedProcessID, 0);

    ;WITH OrderLines AS (
        SELECT
            o.CustCode,
            ISNULL(fc.Name, o.CustCode) AS CustomerName,
            o.OrderNo,
            ISNULL(o.InternalRefNo, '') AS InternalRefNo,
            o.DT AS OrderDate,
            COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')) AS TargetDate,
            oi.CompItemCode AS ArticleCode,
            ISNULL(oi.ItemCode, oi.CompItemCode) AS CustArticleCode,
            ISNULL(i.ItemName, '') AS Description,
            SUM(ISNULL(oi.Qty, 0)) AS OrderQty,
            CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 2)) AS UnitPrice,
            CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 2)) AS SemiFinishRate
        FROM dbo.FCustomerOrders o
        INNER JOIN dbo.FOrderItems oi ON oi.OrderNo = o.OrderNo
        INNER JOIN dbo.Items i ON i.ItemID = oi.CompItemCode
        LEFT JOIN dbo.ForeignCustomers fc ON fc.CustCode = o.CustCode AND fc.Country = o.Country
        WHERE CAST(o.DT AS DATE) BETWEEN @FromDate AND @ToDate
          AND (@CustCode = '' OR @CustCode = '0' OR o.CustCode = @CustCode)
          AND (@OrderNo = '' OR o.OrderNo LIKE '%' + @OrderNo + '%')
          AND (@ItemCode = '' OR oi.CompItemCode LIKE '%' + @ItemCode + '%' OR oi.ItemCode LIKE '%' + @ItemCode + '%')
        GROUP BY
            o.CustCode, ISNULL(fc.Name, o.CustCode), o.OrderNo, ISNULL(o.InternalRefNo, ''),
            o.DT, COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')),
            oi.CompItemCode, ISNULL(oi.ItemCode, oi.CompItemCode), ISNULL(i.ItemName, ''),
            ISNULL(i.ReadyFinishPrice, 0), ISNULL(i.FillingPrice, 0)
    ),
    OrderLots AS (
        SELECT DISTINCT vid.OrderNo, vid.ItemCode AS ArticleCode, vid.LotNo
        FROM dbo.VendIssdDetail vid
        INNER JOIN OrderLines ol ON ol.OrderNo = vid.OrderNo AND ol.ArticleCode = vid.ItemCode
        WHERE ISNULL(vid.LotNo, '') <> '' AND vid.LotNo <> '0'
          AND (@LotNo = '' OR vid.LotNo LIKE '%' + @LotNo + '%')
        UNION
        SELECT DISTINCT vrd.OrderNo, vrd.ItemCode AS ArticleCode, vrd.LotNo
        FROM dbo.VendRcvdDetail vrd
        INNER JOIN OrderLines ol ON ol.OrderNo = vrd.OrderNo AND ol.ArticleCode = vrd.ItemCode
        WHERE ISNULL(vrd.LotNo, '') <> '' AND vrd.LotNo <> '0'
          AND (@LotNo = '' OR vrd.LotNo LIKE '%' + @LotNo + '%')
    ),
    PackedByLot AS (
        SELECT
            vrd.OrderNo,
            vrd.ItemCode AS ArticleCode,
            vrd.LotNo,
            SUM(CASE WHEN ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.ReWorkQty, 0) - ISNULL(vrd.Wastage, 0) > 0
                     THEN ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.ReWorkQty, 0) - ISNULL(vrd.Wastage, 0)
                     ELSE 0 END) AS PackedQty
        FROM dbo.VendRcvdDetail vrd
        INNER JOIN OrderLots l ON l.OrderNo = vrd.OrderNo AND l.ArticleCode = vrd.ItemCode AND l.LotNo = vrd.LotNo
        WHERE vrd.ProcessID = @PackedProcessID
          AND ISNULL(vrd.ReqAuth, 0) = 0
        GROUP BY vrd.OrderNo, vrd.ItemCode, vrd.LotNo
    ),
    RunningByLot AS (
        SELECT
            rl.OrderNo,
            rl.ItemCode AS ArticleCode,
            rl.LotNo,
            SUM(CASE WHEN rl.ProcessID <> @PackedProcessID THEN ISNULL(rl.Qty, 0) ELSE 0 END) AS WIPQty,
            MAX(rl.Description) AS CurrentProcess
        FROM dbo.VRunningLots_Simple rl
        INNER JOIN OrderLots l ON l.OrderNo = rl.OrderNo AND l.ArticleCode = rl.ItemCode AND l.LotNo = rl.LotNo
        GROUP BY rl.OrderNo, rl.ItemCode, rl.LotNo
    ),
    FinishStockAgg AS (
        SELECT ItemID, SUM(ISNULL(InHand, 0)) AS FinishStockQty
        FROM dbo.VItems_WithFinishedStock_Simple
        GROUP BY ItemID
    ),
    SFStockAgg AS (
        SELECT ItemID, SUM(ISNULL(Qty, 0)) AS SFStockQty
        FROM dbo.VItemSFStock
        GROUP BY ItemID
    ),
    NextShipDate AS (
        SELECT
            sd.OrderNo,
            COALESCE(
                NULLIF(sd.DT5, '1900-01-01'),
                NULLIF(sd.DT4, '1900-01-01'),
                NULLIF(sd.DT3, '1900-01-01'),
                NULLIF(sd.DT2, '1900-01-01'),
                NULLIF(sd.DT1, '1900-01-01'),
                NULLIF(sd.OriginalDelivery, '1900-01-01')
            ) AS ExpectedDispatchDate
        FROM dbo.FCustomerOrders_ShippingDates sd
    ),
    FinalData AS (
        SELECT
            ol.CustCode,
            ol.CustomerName,
            ol.OrderNo,
            ol.InternalRefNo,
            ol.OrderDate,
            ol.TargetDate,
            ISNULL(nsd.ExpectedDispatchDate, ol.TargetDate) AS ExpectedDispatchDate,
            l.LotNo,
            ol.ArticleCode,
            ol.CustArticleCode,
            ol.Description,
            ol.OrderQty,
            ISNULL(r.WIPQty, 0) AS LotQtyWIP,
            ISNULL(r.CurrentProcess, CASE WHEN ISNULL(p.PackedQty, 0) > 0 THEN 'Packed' ELSE '' END) AS CurrentProcess,
            ISNULL(p.PackedQty, 0) AS PackedQty,
            ol.UnitPrice,
            ol.SemiFinishRate,
            CAST(ol.OrderQty * ol.UnitPrice AS DECIMAL(18, 2)) AS OrderQtyValue,
            CAST(ISNULL(r.WIPQty, 0) * ol.SemiFinishRate AS DECIMAL(18, 2)) AS WIPValue,
            CAST(ISNULL(p.PackedQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS PackedValue,
            CASE
                WHEN ISNULL(p.PackedQty, 0) > 0 AND ISNULL(r.WIPQty, 0) = 0 THEN 'Packed'
                WHEN ISNULL(p.PackedQty, 0) > 0 AND ISNULL(r.WIPQty, 0) > 0 THEN 'Partial'
                ELSE 'WIP'
            END AS OrderStatus,
            ISNULL(fs.FinishStockQty, 0) AS FinishStockQty,
            CAST(ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS FinishStockValue,
            ISNULL(sf.SFStockQty, 0) AS SFStockQty,
            CAST(ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate AS DECIMAL(18, 2)) AS SFStockValue,
            CAST((ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice) + (ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate) AS DECIMAL(18, 2)) AS TotalInventoryValue
        FROM OrderLines ol
        INNER JOIN OrderLots l ON l.OrderNo = ol.OrderNo AND l.ArticleCode = ol.ArticleCode
        LEFT JOIN PackedByLot p ON p.OrderNo = l.OrderNo AND p.ArticleCode = l.ArticleCode AND p.LotNo = l.LotNo
        LEFT JOIN RunningByLot r ON r.OrderNo = l.OrderNo AND r.ArticleCode = l.ArticleCode AND r.LotNo = l.LotNo
        LEFT JOIN FinishStockAgg fs ON fs.ItemID = ol.ArticleCode
        LEFT JOIN SFStockAgg sf ON sf.ItemID = ol.ArticleCode
        LEFT JOIN NextShipDate nsd ON nsd.OrderNo = ol.OrderNo
    )
    SELECT *
    FROM FinalData
    WHERE @Status = 'ALL'
       OR (@Status IN ('PACKED', 'SHIPPED') AND OrderStatus = 'Packed')
       OR (@Status = 'PARTIAL' AND OrderStatus = 'Partial')
       OR (@Status IN ('WIP', 'UNPACKED', 'UN-PACKED', 'UNSHIPPED', 'UN-SHIPPED') AND OrderStatus = 'WIP')
    ORDER BY CustCode, OrderDate, OrderNo, ArticleCode, LotNo;
END
GO

-- ============================================================================
-- 4. Customer-wise Booked Inventory Valuation â€” Order-wise
--    Crystal Report: BookedInventoryValuation_Orderwise.rpt
--    WIP Value = WIPQty * Items.FillingPrice | Packed Value = PackedQty * Items.ReadyFinishPrice
-- ============================================================================
CREATE OR ALTER PROCEDURE dbo.SP_BookedInventoryValuation_Orderwise
    @DTFrom   DATETIME,
    @DTTo     DATETIME,
    @CustCode VARCHAR(50) = '',
    @OrderNo  VARCHAR(50) = '',
    @ItemCode VARCHAR(50) = '',
    @Status   VARCHAR(20) = 'ALL'
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @FromDate DATE = CAST(@DTFrom AS DATE);
    DECLARE @ToDate   DATE = CAST(@DTTo AS DATE);
    SET @CustCode = LTRIM(RTRIM(ISNULL(@CustCode, '')));
    SET @OrderNo  = LTRIM(RTRIM(ISNULL(@OrderNo, '')));
    SET @ItemCode = LTRIM(RTRIM(ISNULL(@ItemCode, '')));
    SET @Status   = UPPER(LTRIM(RTRIM(ISNULL(@Status, 'ALL'))));

    DECLARE @PackedProcessID INT = 0;
    SELECT TOP 1 @PackedProcessID = TRY_CAST(LTRIM(RTRIM(DataValue)) AS INT)
    FROM dbo.GeneralData
    WHERE DataName = 'PackingProcessID';
    SET @PackedProcessID = ISNULL(@PackedProcessID, 0);

    ;WITH OrderLines AS (
        SELECT
            o.CustCode,
            ISNULL(fc.Name, o.CustCode) AS CustomerName,
            o.OrderNo,
            ISNULL(o.InternalRefNo, '') AS InternalRefNo,
            o.DT AS OrderDate,
            COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')) AS TargetDate,
            oi.CompItemCode AS ArticleCode,
            ISNULL(oi.ItemCode, oi.CompItemCode) AS CustArticleCode,
            ISNULL(i.ItemName, '') AS Description,
            SUM(ISNULL(oi.Qty, 0)) AS OrderQty,
            CAST(ISNULL(i.ReadyFinishPrice, 0) AS DECIMAL(18, 2)) AS UnitPrice,
            CAST(ISNULL(i.FillingPrice, 0) AS DECIMAL(18, 2)) AS SemiFinishRate
        FROM dbo.FCustomerOrders o
        INNER JOIN dbo.FOrderItems oi ON oi.OrderNo = o.OrderNo
        INNER JOIN dbo.Items i ON i.ItemID = oi.CompItemCode
        LEFT JOIN dbo.ForeignCustomers fc ON fc.CustCode = o.CustCode AND fc.Country = o.Country
        WHERE CAST(o.DT AS DATE) BETWEEN @FromDate AND @ToDate
          AND (@CustCode = '' OR @CustCode = '0' OR o.CustCode = @CustCode)
          AND (@OrderNo = '' OR o.OrderNo LIKE '%' + @OrderNo + '%')
          AND (@ItemCode = '' OR oi.CompItemCode LIKE '%' + @ItemCode + '%' OR oi.ItemCode LIKE '%' + @ItemCode + '%')
        GROUP BY
            o.CustCode, ISNULL(fc.Name, o.CustCode), o.OrderNo, ISNULL(o.InternalRefNo, ''),
            o.DT, COALESCE(NULLIF(oi.DeliveryDT, '1900-01-01'), NULLIF(o.DeliveryDT, '1900-01-01')),
            oi.CompItemCode, ISNULL(oi.ItemCode, oi.CompItemCode), ISNULL(i.ItemName, ''),
            ISNULL(i.ReadyFinishPrice, 0), ISNULL(i.FillingPrice, 0)
    ),
    OrderLots AS (
        SELECT DISTINCT vid.OrderNo, vid.ItemCode AS ArticleCode, vid.LotNo
        FROM dbo.VendIssdDetail vid
        INNER JOIN OrderLines ol ON ol.OrderNo = vid.OrderNo AND ol.ArticleCode = vid.ItemCode
        WHERE ISNULL(vid.LotNo, '') <> '' AND vid.LotNo <> '0'
        UNION
        SELECT DISTINCT vrd.OrderNo, vrd.ItemCode AS ArticleCode, vrd.LotNo
        FROM dbo.VendRcvdDetail vrd
        INNER JOIN OrderLines ol ON ol.OrderNo = vrd.OrderNo AND ol.ArticleCode = vrd.ItemCode
        WHERE ISNULL(vrd.LotNo, '') <> '' AND vrd.LotNo <> '0'
    ),
    ClosedLots AS (
        SELECT DISTINCT vrd.OrderNo, vrd.ItemCode AS ArticleCode, vrd.LotNo
        FROM dbo.VendRcvdDetail vrd
        INNER JOIN OrderLots l ON l.OrderNo = vrd.OrderNo AND l.ArticleCode = vrd.ItemCode AND l.LotNo = vrd.LotNo
        WHERE vrd.ProcessID = @PackedProcessID
          AND ISNULL(vrd.ReqAuth, 0) = 0
    ),
    LotCounts AS (
        SELECT
            l.OrderNo,
            l.ArticleCode,
            COUNT(*) AS NoOfLots,
            SUM(CASE WHEN cl.LotNo IS NOT NULL THEN 1 ELSE 0 END) AS NoOfLotsClosed,
            SUM(CASE WHEN cl.LotNo IS NULL THEN 1 ELSE 0 END) AS NoOfLotsOpened
        FROM OrderLots l
        LEFT JOIN ClosedLots cl ON cl.OrderNo = l.OrderNo AND cl.ArticleCode = l.ArticleCode AND cl.LotNo = l.LotNo
        GROUP BY l.OrderNo, l.ArticleCode
    ),
    PackedAgg AS (
        SELECT
            vrd.OrderNo,
            vrd.ItemCode AS ArticleCode,
            SUM(CASE WHEN ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.ReWorkQty, 0) - ISNULL(vrd.Wastage, 0) > 0
                     THEN ISNULL(vrd.RcvdQty, 0) - ISNULL(vrd.ReWorkQty, 0) - ISNULL(vrd.Wastage, 0)
                     ELSE 0 END) AS PackedQty
        FROM dbo.VendRcvdDetail vrd
        INNER JOIN OrderLines ol ON ol.OrderNo = vrd.OrderNo AND ol.ArticleCode = vrd.ItemCode
        WHERE vrd.ProcessID = @PackedProcessID
          AND ISNULL(vrd.ReqAuth, 0) = 0
        GROUP BY vrd.OrderNo, vrd.ItemCode
    ),
    WIPAgg AS (
        SELECT
            rl.OrderNo,
            rl.ItemCode AS ArticleCode,
            SUM(CASE WHEN rl.ProcessID <> @PackedProcessID THEN ISNULL(rl.Qty, 0) ELSE 0 END) AS WIPQty
        FROM dbo.VRunningLots_Simple rl
        INNER JOIN OrderLines ol ON ol.OrderNo = rl.OrderNo AND ol.ArticleCode = rl.ItemCode
        GROUP BY rl.OrderNo, rl.ItemCode
    ),
    FinishStockAgg AS (
        SELECT ItemID, SUM(ISNULL(InHand, 0)) AS FinishStockQty
        FROM dbo.VItems_WithFinishedStock_Simple
        GROUP BY ItemID
    ),
    SFStockAgg AS (
        SELECT ItemID, SUM(ISNULL(Qty, 0)) AS SFStockQty
        FROM dbo.VItemSFStock
        GROUP BY ItemID
    ),
    NextShipDate AS (
        SELECT
            sd.OrderNo,
            COALESCE(
                NULLIF(sd.DT5, '1900-01-01'),
                NULLIF(sd.DT4, '1900-01-01'),
                NULLIF(sd.DT3, '1900-01-01'),
                NULLIF(sd.DT2, '1900-01-01'),
                NULLIF(sd.DT1, '1900-01-01'),
                NULLIF(sd.OriginalDelivery, '1900-01-01')
            ) AS ExpectedDispatchDate
        FROM dbo.FCustomerOrders_ShippingDates sd
    ),
    FinalData AS (
        SELECT
            ol.CustCode,
            ol.CustomerName,
            ol.OrderNo,
            ol.InternalRefNo,
            ol.OrderDate,
            ol.TargetDate,
            ISNULL(nsd.ExpectedDispatchDate, ol.TargetDate) AS ExpectedDispatchDate,
            ISNULL(lc.NoOfLots, 0) AS NoOfLots,
            ISNULL(lc.NoOfLotsClosed, 0) AS NoOfLotsClosed,
            ISNULL(lc.NoOfLotsOpened, 0) AS NoOfLotsOpened,
            ol.ArticleCode,
            ol.CustArticleCode,
            ol.Description,
            ol.OrderQty,
            ISNULL(w.WIPQty, 0) AS WIPQty,
            ISNULL(p.PackedQty, 0) AS PackedQty,
            ol.UnitPrice,
            ol.SemiFinishRate,
            CAST(ol.OrderQty * ol.UnitPrice AS DECIMAL(18, 2)) AS OrderQtyValue,
            CAST(ISNULL(w.WIPQty, 0) * ol.SemiFinishRate AS DECIMAL(18, 2)) AS WIPValue,
            CAST(ISNULL(p.PackedQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS PackedValue,
            CASE
                WHEN ISNULL(p.PackedQty, 0) >= ol.OrderQty AND ol.OrderQty > 0 THEN 'Packed'
                WHEN ISNULL(p.PackedQty, 0) > 0 THEN 'Partial'
                ELSE 'Un-Packed'
            END AS OrderStatus,
            ISNULL(fs.FinishStockQty, 0) AS FinishStockQty,
            CAST(ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice AS DECIMAL(18, 2)) AS FinishStockValue,
            ISNULL(sf.SFStockQty, 0) AS SFStockQty,
            CAST(ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate AS DECIMAL(18, 2)) AS SFStockValue,
            CAST((ISNULL(fs.FinishStockQty, 0) * ol.UnitPrice) + (ISNULL(sf.SFStockQty, 0) * ol.SemiFinishRate) AS DECIMAL(18, 2)) AS TotalInventoryValue
        FROM OrderLines ol
        LEFT JOIN LotCounts lc ON lc.OrderNo = ol.OrderNo AND lc.ArticleCode = ol.ArticleCode
        LEFT JOIN PackedAgg p ON p.OrderNo = ol.OrderNo AND p.ArticleCode = ol.ArticleCode
        LEFT JOIN WIPAgg w ON w.OrderNo = ol.OrderNo AND w.ArticleCode = ol.ArticleCode
        LEFT JOIN FinishStockAgg fs ON fs.ItemID = ol.ArticleCode
        LEFT JOIN SFStockAgg sf ON sf.ItemID = ol.ArticleCode
        LEFT JOIN NextShipDate nsd ON nsd.OrderNo = ol.OrderNo
    )
    SELECT *
    FROM FinalData
    WHERE @Status = 'ALL'
       OR (@Status IN ('PACKED', 'SHIPPED') AND OrderStatus = 'Packed')
       OR (@Status = 'PARTIAL' AND OrderStatus = 'Partial')
       OR (@Status IN ('UNPACKED', 'UN-PACKED', 'UNSHIPPED', 'UN-SHIPPED') AND OrderStatus = 'Un-Packed')
    ORDER BY CustCode, OrderDate, OrderNo, ArticleCode;
END
GO



-- ============================================================================
-- Payroll Reports: Social Security & EOBI Holders Filter Visibility Flag
-- Default: 'False' (hidden). Set to 'True' for clients (e.g. Tecno) that need
-- Social Security Holders & EOBI Holders filter checkboxes on Payroll Reports.
-- ============================================================================
IF NOT EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'ShowSSEOBIFilterOnPayrollReports')
BEGIN
    INSERT INTO dbo.GeneralData (DataName, DataValue)
    VALUES ('ShowSSEOBIFilterOnPayrollReports', 'False');
END
GO



-- ============================================================================
-- Departments: Add Department_Sort_Index (INT NULL) for custom sort order
-- Used by Department List and Employee List sorting
-- ============================================================================
IF COL_LENGTH('dbo.Departments', 'Department_Sort_Index') IS NULL
BEGIN
    ALTER TABLE dbo.Departments ADD Department_Sort_Index INT NULL;
END
GO


-- ============================================================================
-- Update OrderPlanningReport_SP: Expose QtyToPurchase column directly from SP.
-- When GeneralData 'OrderPlanningReport_ExcludeReWorkLots' is enabled ('True'/
-- '1'/'Yes'), InProcessLotsQty / InProcessLotsQtyB4 continue to exclude ReWork
-- lots, while QtyToPurchase also deducts active ReWork lots (including rows
-- where SNo IS NULL) so rework quantities do NOT fall into QtyToPurchase.
-- Safe, idempotent, database-independent (no USE statement).
-- ============================================================================
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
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
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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
		LEFT OUTER JOIN (SELECT VStockOrderOpening.ItemID AS ItemCode,SUM(Qty-IssdQty) AS SFQty FROM VendRcvdDetail INNER JOIN VStockOrderOpening ON VendRcvdDetail.Opening_RefID=VStockOrderOpening.EntryID WHERE NextProcessID IS NOT NULL AND Opening_RefID IS NOT NULL AND Shelf_RefID<>0  AND Qty>IssdQty GROUP BY VStockOrderOpening.ItemID) TabSF ON VFOrderItems.CompItemCode=TabSF.ItemCode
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

-- =============================================================================
-- 2026-12-24: Drop legacy FK_Employees_ST_Sheet_Posting_Departments
-- Allows posting Short Term Sheet for All Departments (DeptID = '0')
-- =============================================================================
IF EXISTS (
    SELECT 1
    FROM sys.foreign_keys
    WHERE name = 'FK_Employees_ST_Sheet_Posting_Departments'
      AND parent_object_id = OBJECT_ID('dbo.Employees_ST_Sheet_Posting')
)
BEGIN
    ALTER TABLE dbo.Employees_ST_Sheet_Posting
        DROP CONSTRAINT FK_Employees_ST_Sheet_Posting_Departments;
END
GO

-- =============================================================================
-- 2026-12-24: Update dbo.IssueItems_SP for Maker Purchase Orders
-- - Uses Processes_Purchase dynamically instead of hardcoded GeneralData process IDs
-- - Removes legacy FCO_Acknowledged = 1 filter (blocks orders on web-only clients)
-- - Fixes Stock-OrderIss OR precedence so it stays scoped to @ItemID & @ProcessID
-- =============================================================================
CREATE OR ALTER PROCEDURE [dbo].[IssueItems_SP]
    (@ProcessID AS INT = NULL, @ItemID AS VARCHAR(50))
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @InitProcessID AS INT;
    SET @InitProcessID = (SELECT TOP 1 InitialProcessID FROM VItemProcessesExt WHERE IsExist = @ItemID);

    IF @InitProcessID = @ProcessID OR @ProcessID IN (SELECT ProcessID FROM Processes_Purchase)
    BEGIN
        SELECT
            @ProcessID AS ProcessID,
            VrptOrders.OrderNo,
            VrptOrders.ItemID,
            VrptOrders.Qty AS OrderQty,
            F_Test.IssQty,
            VItemProcessesExt.InitialProcessID,
            VrptOrders.CompItemID,
            VrptOrders.ItemName,
            TabIssd.TotIssdProc,
            VStockOrderAdjustments.Qty AS AdjustedQty,
            VrptOrders.InternalRefNo,
            VrptOrders.CustomerItemCode,
            VrptOrders.CustCode
        FROM VrptOrders_ForProduction VrptOrders
        INNER JOIN VItemProcessesExt
            ON VrptOrders.CompItemID = VItemProcessesExt.IsExist
           AND VItemProcessesExt.ProcessID = @ProcessID
        LEFT OUTER JOIN dbo.F_Test(@ProcessID, @ItemID) F_Test
            ON VrptOrders.CompItemID = F_Test.ItemCode
           AND VrptOrders.OrderNo = F_Test.OrderNo
        LEFT OUTER JOIN (
            SELECT OrderNo, SUM(CASE WHEN Closed = 1 THEN RcvdQty ELSE IssQty END) AS TotIssdProc
            FROM VVendIssddetail
            WHERE ProcessID = @ProcessID AND ItemCode = @ItemID
            GROUP BY OrderNo
        ) TabIssd ON VrptOrders.OrderNo = TabIssd.OrderNo
        LEFT OUTER JOIN VStockOrderAdjustments
            ON VrptOrders.OrderNo = VStockOrderAdjustments.OrderNo
           AND VrptOrders.CompItemID = VStockOrderAdjustments.ItemID
        WHERE VrptOrders.CompItemID = @ItemID
          AND VItemProcessesExt.ProcessID = @ProcessID
          AND VItemProcessesExt.IsExist = @ItemID
          AND (
              (
                  VrptOrders.Qty - ISNULL(TabIssd.TotIssdProc, 0) > 0
                  AND VrptOrders.OrderNo NOT IN ('Stock-Order')
                  AND VrptOrders.OrderNo IN (SELECT OrderNo FROM VUnshippedOrderList)
                  AND VrptOrders.Qty > ISNULL(VrptOrders.ShippedQty, 0)
              )
              OR VrptOrders.OrderNo = 'Stock-OrderIss'
          );
    END
    ELSE
    BEGIN
        SELECT
            @ProcessID AS ProcessID,
            VrptOrders.OrderNo,
            VrptOrders.ItemID,
            VrptOrders.Qty AS OrderQty,
            F_Test.IssQty,
            VItemProcessesExt.InitialProcessID,
            VrptOrders.CompItemID,
            VrptOrders.ItemName,
            TabIssd.TotIssdProc,
            0 AS AdjustedQty,
            VrptOrders.InternalRefNo,
            VrptOrders.CustomerItemCode,
            VrptOrders.CustCode
        FROM VrptOrders_ForProduction VrptOrders
        INNER JOIN VItemProcessesExt
            ON VrptOrders.CompItemID = VItemProcessesExt.IsExist
           AND VItemProcessesExt.ProcessID = @ProcessID
        LEFT OUTER JOIN dbo.F_Test(@ProcessID, @ItemID) F_Test
            ON VrptOrders.CompItemID = F_Test.ItemCode
           AND VrptOrders.OrderNo = F_Test.OrderNo
        LEFT OUTER JOIN (
            SELECT OrderNo, SUM(IssQty) AS TotIssdProc
            FROM VVendIssddetail
            WHERE ProcessID = @ProcessID AND ItemCode = @ItemID
            GROUP BY OrderNo
        ) TabIssd ON VrptOrders.OrderNo = TabIssd.OrderNo
        WHERE VrptOrders.CompItemID = @ItemID
          AND VItemProcessesExt.ProcessID = @ProcessID
          AND VItemProcessesExt.IsExist = @ItemID
          AND F_Test.IssQty > 0
          AND VrptOrders.OrderNo NOT IN ('Stock-Order')
          AND VrptOrders.OrderNo IN (SELECT OrderNo FROM VUnshippedOrderList)
          AND VrptOrders.Qty > ISNULL(VrptOrders.ShippedQty, 0);
    END
END
GO


-- ============================================================================
-- APPENDED: Add_InventoryOneClickReport.sql (Schema Objects Only)
-- ============================================================================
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

    -- Populate A1, A2, A3 (Unified ProcessMaturityMapping + band checkpoint + Store/Dispatch/Closed + last entry per lot/bucket)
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
        INNER JOIN dbo.Makers m WITH (NOLOCK) ON vr.VendID = m.VendID
        INNER JOIN dbo.Processes p WITH (NOLOCK) ON vr.ProcessID = p.ProcessID
        INNER JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
        INNER JOIN #LotFlags lf ON lf.LotNo = vrd.LotNo
        LEFT JOIN #ItemProcTarget ipt ON ipt.ItemID = vrd.ItemCode AND ipt.ProcessID = vr.ProcessID
        LEFT JOIN #CloseMat cm ON cm.ItemID = vrd.ItemCode
        LEFT JOIN #BilledVRD b ON vrd.EntryID = b.VRD_RefID
        LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
        CROSS APPLY (
            SELECT CASE
                WHEN lf.HasDispatch = 1 OR lf.HasFinishStore = 1 OR lf.HasSFStore = 1 OR lf.IsLotClosed = 1 OR lf.HasClosingProc = 1 THEN 1
                WHEN COALESCE(ipt.TargetMatSNO, cm.CloseSNO) IS NOT NULL AND lf.MaxLotSNO >= COALESCE(ipt.TargetMatSNO, cm.CloseSNO) THEN 1
                ELSE 0
            END AS Val
        ) IsMatured
        WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
    ),
    LastPerBucketLot AS (
        SELECT
            RowKey,
            LotNo,
            DT,
            RcvdQty,
            Rate,
            ROW_NUMBER() OVER (PARTITION BY RowKey, LotNo ORDER BY DT DESC, VRD_EntryID DESC) AS rn
        FROM Classified
        WHERE RowKey IS NOT NULL
    ),
    VrdBuckets AS (
        SELECT
            RowKey,
            COUNT(*) AS LotCount,
            SUM(RcvdQty) AS TotalQty,
            SUM(RcvdQty * Rate) AS TotalValue
        FROM LastPerBucketLot
        WHERE rn = 1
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
            LotNo          VARCHAR(100) NOT NULL PRIMARY KEY,
            MaxLotSNO      INT NULL,
            HasClosingProc BIT NOT NULL,
            HasDispatch    BIT NOT NULL,
            HasFinishStore BIT NOT NULL,
            HasSFStore     BIT NOT NULL,
            IsLotClosed    BIT NOT NULL
        );
        INSERT INTO #DLotFlags (LotNo, MaxLotSNO, HasClosingProc, HasDispatch, HasFinishStore, HasSFStore, IsLotClosed)
        SELECT
            vrd.LotNo,
            MAX(ip.SNO) AS MaxLotSNO,
            CAST(MAX(CASE WHEN vr.ProcessID = @DClosingProcID THEN 1 ELSE 0 END) AS BIT) AS HasClosingProc,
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
            INNER JOIN dbo.Makers m WITH (NOLOCK) ON vr.VendID = m.VendID
            INNER JOIN dbo.Processes p WITH (NOLOCK) ON vr.ProcessID = p.ProcessID
            INNER JOIN dbo.Items i WITH (NOLOCK) ON vrd.ItemCode = i.ItemID
            INNER JOIN #DLotFlags lf ON lf.LotNo = vrd.LotNo
            LEFT JOIN #DItemProcTarget ipt ON ipt.ItemID = vrd.ItemCode AND ipt.ProcessID = vr.ProcessID
            LEFT JOIN #DCloseMat cm ON cm.ItemID = vrd.ItemCode
            LEFT JOIN #DBilledVRD b ON vrd.EntryID = b.VRD_RefID
            LEFT JOIN dbo.VendIssdDetail vid WITH (NOLOCK) ON vrd.Issue_RefID = vid.EntryID
            CROSS APPLY (
                SELECT CASE
                    WHEN lf.HasDispatch = 1 OR lf.HasFinishStore = 1 OR lf.HasSFStore = 1 OR lf.IsLotClosed = 1 OR lf.HasClosingProc = 1 THEN 1
                    WHEN COALESCE(ipt.TargetMatSNO, cm.CloseSNO) IS NOT NULL AND lf.MaxLotSNO >= COALESCE(ipt.TargetMatSNO, cm.CloseSNO) THEN 1
                    ELSE 0
                END AS Val
            ) IsMatured
            WHERE vrd.LotNo IS NOT NULL AND vrd.LotNo <> '0'
        ),
        Ranked AS (
            SELECT *,
                   ROW_NUMBER() OVER (PARTITION BY RowKey, LotNo ORDER BY DT DESC, VRD_EntryID DESC) AS rn
            FROM Classified
            WHERE RowKey = @RowKey
        )
        SELECT TOP 2000
            CAST(ISNULL(LotNo, '') AS VARCHAR(100)) AS RefNo,
            CAST(ISNULL(OrderNo, '') AS VARCHAR(100)) AS SecondaryRef,
            CAST(ISNULL(VenderName, '') AS VARCHAR(150)) AS PartyOrLocation,
            CAST(ISNULL(ItemCode, '') AS VARCHAR(100)) AS ItemCode,
            CAST(ISNULL(ItemName, '') AS VARCHAR(250)) AS ItemName,
            CAST(ISNULL(ProcessName, '') AS VARCHAR(150)) AS ProcessOrStatus,
            DT AS ActivityDT,
            Qty,
            UnitRate,
            Qty * UnitRate AS TotalValue
        FROM Ranked
        WHERE rn = 1
          AND (@FromBound IS NULL OR DT >= @FromBound)
          AND (@ToBoundExcl IS NULL OR DT < @ToBoundExcl)
        ORDER BY DT DESC, TotalValue DESC;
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
    INNER JOIN dbo.Makers m ON vr.VendID = m.VendID
    INNER JOIN dbo.Processes p ON vr.ProcessID = p.ProcessID
    INNER JOIN dbo.Items i ON vrd.ItemCode = i.ItemID
    INNER JOIN LotFlags lf ON lf.LotNo = vrd.LotNo
    CROSS JOIN ClosingCfg cfg
    LEFT JOIN ItemProcTarget ipt ON ipt.ItemID = vrd.ItemCode AND ipt.ProcessID = vr.ProcessID
    LEFT JOIN ItemProcAgg closeMat ON closeMat.ItemID = vrd.ItemCode AND closeMat.ProcessID = cfg.ClosingProcID
    LEFT JOIN (SELECT DISTINCT VRD_RefID FROM dbo.MakerPostedBillsDetail_Receivings WHERE VRD_RefID IS NOT NULL) mpb ON mpb.VRD_RefID = vrd.EntryID
    CROSS APPLY (
        SELECT CASE
            WHEN lf.HasDispatch = 1 OR lf.HasFinishStore = 1 OR lf.HasSFStore = 1 OR lf.IsLotClosed = 1 OR lf.HasClosingProc = 1 THEN 1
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
        CAST(CASE
            WHEN ROW_NUMBER() OVER (PARTITION BY MilestoneBucket, LotNo ORDER BY DT DESC, VRD_EntryID DESC) = 1 THEN 1
            ELSE 0
        END AS BIT) AS IsLastInBucket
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
