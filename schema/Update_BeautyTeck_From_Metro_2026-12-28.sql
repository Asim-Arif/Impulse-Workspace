/*
    Update Script: Sync BeautyTeck Database to Impulse_AWM_Metro Parity
    Generated: 2026-12-28
    Notes:
    - Database-independent (NO hardcoded USE statement).
    - 100% idempotent (safe to re-run).
    - Zero delete-and-reinsert shortcuts.
    - Excludes Metro-specific GeneralData accounts/process IDs/paths.
*/
SET NOCOUNT ON;
GO

/* =========================================================================
   SECTION 1: MISSING TABLES (71)
   ========================================================================= */
IF OBJECT_ID(N'dbo.[AppAuditLog]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[AppAuditLog] (
        [Id] BIGINT IDENTITY(1, 1) NOT NULL,
        [ChangedAt] DATETIME2(0) NOT NULL CONSTRAINT [DF_AppAuditLog_ChangedAt] DEFAULT (getdate()),
        [UserName] NVARCHAR(100) NOT NULL,
        [MachineName] NVARCHAR(100) NULL,
        [Module] NVARCHAR(50) NOT NULL,
        [TableName] NVARCHAR(128) NOT NULL,
        [RecordKey] NVARCHAR(150) NOT NULL,
        [Action] NVARCHAR(20) NOT NULL,
        [Summary] NVARCHAR(500) NULL,
        [OldValuesJson] NVARCHAR(MAX) NULL,
        [NewValuesJson] NVARCHAR(MAX) NULL,
        CONSTRAINT [PK_AppAuditLog] PRIMARY KEY CLUSTERED ([Id] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_AppAuditLog_ChangedAt] ON [dbo].[AppAuditLog] ([ChangedAt] DESC) INCLUDE ([UserName], [Module], [TableName], [RecordKey], [Action]);
    CREATE NONCLUSTERED INDEX [IX_AppAuditLog_UserName_ChangedAt] ON [dbo].[AppAuditLog] ([UserName] ASC, [ChangedAt] DESC);
    CREATE NONCLUSTERED INDEX [IX_AppAuditLog_Table_RecordKey] ON [dbo].[AppAuditLog] ([TableName] ASC, [RecordKey] ASC);
    PRINT 'Created table dbo.[AppAuditLog]';
END
GO
IF OBJECT_ID(N'dbo.[AttendanceMachineReadLog]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[AttendanceMachineReadLog] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [UserName] VARCHAR(100) NULL,
        [ClientIPAddress] VARCHAR(50) NULL,
        [MachineIPAddress] VARCHAR(50) NULL,
        [MachineNo] INT NULL,
        [ReadStartTime] DATETIME NOT NULL,
        [ReadEndTime] DATETIME NOT NULL,
        [TotalRecordsRead] INT NOT NULL DEFAULT ((0)),
        [TotalTransferred] INT NOT NULL DEFAULT ((0)),
        [Remarks] VARCHAR(500) NULL,
        CONSTRAINT [PK_AttendanceMachineReadLog] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[AttendanceMachineReadLog]';
END
GO
IF OBJECT_ID(N'dbo.[BudgetingAccounts]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[BudgetingAccounts] (
        [AccNo] NVARCHAR(255) NOT NULL,
        [AccTitle] NVARCHAR(255) NULL,
        [SubAccOf] NVARCHAR(50) NULL,
        [Type] NVARCHAR(50) NULL,
        [opendate] NVARCHAR(50) NULL,
        [openbal] MONEY NULL,
        [Balance] MONEY NULL,
        [Parent] BIT NULL DEFAULT ((0)),
        [Active] BIT NULL DEFAULT ((0)),
        [CreateDT] DATETIME NULL DEFAULT (getdate()),
        [UserName] VARCHAR(50) NULL,
        [ComputerName] VARCHAR(50) NULL,
        [Revision] REAL NULL,
        CONSTRAINT [PK_BudgetingAccounts] PRIMARY KEY CLUSTERED ([AccNo] ASC)
    );
    PRINT 'Created table dbo.[BudgetingAccounts]';
END
GO
IF OBJECT_ID(N'dbo.[companycatalog_Imp]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[companycatalog_Imp] (
        [Itemcode] VARCHAR(50) NULL,
        [Item_Group_Old] VARCHAR(MAX) NULL,
        [ItemGroup] VARCHAR(MAX) NULL,
        [Additionalgroup] VARCHAR(MAX) NULL,
        [itemdesc] VARCHAR(MAX) NULL,
        [Type] VARCHAR(MAX) NULL,
        [Size] VARCHAR(50) NULL,
        [Size_Unit] VARCHAR(50) NULL,
        [Finishing_Quality] VARCHAR(MAX) NULL,
        [Tip_Size] VARCHAR(MAX) NULL
    );
    PRINT 'Created table dbo.[companycatalog_Imp]';
END
GO
IF OBJECT_ID(N'dbo.[Courier_Issuance]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Courier_Issuance] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [DT] DATETIME NULL,
        [TrackingNo] VARCHAR(50) NULL,
        [Description] VARCHAR(255) NULL,
        [VendorName] VARCHAR(50) NULL,
        [VendorAddress] VARCHAR(255) NULL,
        [IssuedBy] VARCHAR(50) NULL,
        [ConcernedPerson] VARCHAR(50) NULL,
        [ReceivedBy] VARCHAR(50) NULL,
        [Self] BIT NULL DEFAULT ((1)),
        [Paid] BIT NULL DEFAULT ((0)),
        [VendID] VARCHAR(50) NULL,
        [Weight] VARCHAR(50) NULL,
        [Dimension] VARCHAR(50) NULL,
        [CourierStatus] BIT NULL DEFAULT ((0)),
        [MachineName] VARCHAR(50) NULL,
        [UserName] VARCHAR(50) NULL,
        [Parcel_Qty] REAL NULL,
        [Vehicle_No] VARCHAR(50) NULL,
        CONSTRAINT [PK_Courier_Issuance] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Courier_Issuance]';
END
GO
IF OBJECT_ID(N'dbo.[EmpGatePass]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[EmpGatePass] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [EmpID] VARCHAR(50) NULL,
        [DT] DATETIME NULL,
        [TimeOut] CHAR(5) NULL,
        [TimeIn] CHAR(5) NULL,
        [EmpID_Recommendation] VARCHAR(50) NULL,
        [EmpID_Approval] VARCHAR(50) NULL,
        [Purpose] VARCHAR(1000) NULL,
        [GPType] TINYINT NULL,
        [TimeTotal] CHAR(5) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [EmpTimes_RefID] INT NULL,
        [HP_TimeOut] CHAR(5) NULL,
        [HP_TimeIn] CHAR(5) NULL,
        [EmpTimes_In_RefID] INT NULL
    );
    PRINT 'Created table dbo.[EmpGatePass]';
END
GO
IF OBJECT_ID(N'dbo.[EmpGatePass_ApprovalAuthorities]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[EmpGatePass_ApprovalAuthorities] (
        [EmpID] VARCHAR(50) NOT NULL,
        CONSTRAINT [PK_EmpGatePass_ApprovalAuthorities] PRIMARY KEY CLUSTERED ([EmpID] ASC)
    );
    PRINT 'Created table dbo.[EmpGatePass_ApprovalAuthorities]';
END
GO
IF OBJECT_ID(N'dbo.[ExecutiveBriefingSettings]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[ExecutiveBriefingSettings] (
        [Id] INT NOT NULL,
        [ConfigJson] NVARCHAR(MAX) NOT NULL,
        [LastSentDate] DATE NULL,
        [UpdatedBy] NVARCHAR(100) NULL,
        [UpdatedAt] DATETIME NOT NULL DEFAULT (getdate()),
        PRIMARY KEY CLUSTERED ([Id] ASC)
    );
    PRINT 'Created table dbo.[ExecutiveBriefingSettings]';
END
GO
IF OBJECT_ID(N'dbo.[FinancialBudgeting]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FinancialBudgeting] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [FinancialYear] VARCHAR(50) NOT NULL,
        [AccNo] NVARCHAR(255) NOT NULL,
        [Month_July] BIGINT NULL,
        [Month_August] BIGINT NULL,
        [Month_September] BIGINT NULL,
        [Month_October] BIGINT NULL,
        [Month_November] BIGINT NULL,
        [Month_December] BIGINT NULL,
        [Month_January] BIGINT NULL,
        [Month_February] BIGINT NULL,
        [Month_March] BIGINT NULL,
        [Month_April] BIGINT NULL,
        [Month_May] BIGINT NULL,
        [Month_June] BIGINT NULL,
        [Jul_Sep] BIGINT NULL,
        [Jul_Sep_Revision] BIGINT NULL,
        [Oct_Dec] BIGINT NULL,
        [Oct_Dec_Revision] BIGINT NULL,
        [Jan_Mar] BIGINT NULL,
        [Jan_Mar_Revision] BIGINT NULL,
        [Apr_Jun] BIGINT NULL,
        [Apr_Jun_Revision] BIGINT NULL,
        [Month_July_R] BIGINT NULL,
        [Month_August_R] BIGINT NULL,
        [Month_September_R] BIGINT NULL,
        [Month_October_R] BIGINT NULL,
        [Month_November_R] BIGINT NULL,
        [Month_December_R] BIGINT NULL,
        [Month_January_R] BIGINT NULL,
        [Month_February_R] BIGINT NULL,
        [Month_March_R] BIGINT NULL,
        [Month_April_R] BIGINT NULL,
        [Month_May_R] BIGINT NULL,
        [Month_June_R] BIGINT NULL,
        CONSTRAINT [PK_FinancialBudgeting] PRIMARY KEY CLUSTERED ([FinancialYear] ASC, [AccNo] ASC)
    );
    PRINT 'Created table dbo.[FinancialBudgeting]';
END
GO
IF OBJECT_ID(N'dbo.[FinancialBudgeting_Expenses]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FinancialBudgeting_Expenses] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [FinancialYear] VARCHAR(50) NOT NULL,
        [AccNo] NVARCHAR(255) NOT NULL,
        [Proposed] BIGINT NULL,
        [Revised] BIGINT NULL,
        CONSTRAINT [PK_FinancialBudgeting_Expenses] PRIMARY KEY CLUSTERED ([FinancialYear] ASC, [AccNo] ASC)
    );
    PRINT 'Created table dbo.[FinancialBudgeting_Expenses]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Adjustment]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Adjustment] (
        [EntryID] INT NOT NULL,
        [AssetID] VARCHAR(50) NULL,
        [DT] DATETIME NULL,
        [Remarks] VARCHAR(500) NULL,
        [Cost] FLOAT NULL,
        [Adjustment] FLOAT NULL,
        [Attachment_Type] VARCHAR(50) NULL,
        [PDFAttachments] VARCHAR(255) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Adjustment]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Approval]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Approval] (
        [EntryID] INT NOT NULL,
        [AssetID] VARCHAR(50) NULL,
        [ForwardBy] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL,
        [MachineName] VARCHAR(50) NULL,
        [ForwardTo] VARCHAR(50) NULL,
        [DTEntry_Done] DATETIME NULL,
        [MachineName_Done] VARCHAR(50) NULL,
        [Remarks] VARCHAR(5000) NULL,
        [Approval] INT NULL,
        [ForwardBy_Designation] VARCHAR(255) NULL,
        [ForwardTo_Designation] VARCHAR(255) NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Approval]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Depreciation_Detail]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Detail] (
        [EntryID] INT NOT NULL,
        [FA_D_M_RefID] INT NULL,
        [AssetID] VARCHAR(50) NULL,
        [Cost] FLOAT NULL,
        [BookValue] FLOAT NULL,
        [DisposedValue] REAL NULL,
        [OpeningBalance] FLOAT NULL,
        [AccountingYear] FLOAT NULL,
        [AccumulatedBalance] FLOAT NULL,
        [WrittenDownValue] FLOAT NULL,
        [Rate] REAL NULL,
        [Cost_Last] REAL NULL,
        [DisposedValue_Last] REAL NULL,
        [AcquisitionCost_Last] REAL NULL,
        [Adjustment_Opening] REAL NULL,
        [AdjustedValue] REAL NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Depreciation_Detail]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Depreciation_Detail_Monthwise]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Detail_Monthwise] (
        [EntryID] INT NOT NULL,
        [FA_D_M_RefID] INT NULL,
        [AssetID] VARCHAR(50) NULL,
        [Cost] REAL NULL,
        [BookValue] REAL NULL,
        [DisposedValue] REAL NULL,
        [OpeningBalance] REAL NULL,
        [AccountingYear] REAL NULL,
        [AccumulatedBalance] REAL NULL,
        [WrittenDownValue] REAL NULL,
        [Rate] REAL NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Depreciation_Detail_Monthwise]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Depreciation_Main]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Main] (
        [EntryID] INT NOT NULL,
        [DTFrom] DATETIME NULL,
        [DTTo] DATETIME NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Depreciation_Main]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Depreciation_Main_Monthwise]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Depreciation_Main_Monthwise] (
        [EntryID] INT NOT NULL,
        [DTFrom] DATETIME NULL,
        [DTTo] DATETIME NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Depreciation_Main_Monthwise]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Disposals]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Disposals] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [AssetID] VARCHAR(50) NOT NULL,
        [DisposalDate] DATETIME NOT NULL,
        [DisposalType] VARCHAR(50) NULL,
        [DisposalAmount] DECIMAL(18, 2) NOT NULL DEFAULT ((0)),
        [Buyer] VARCHAR(255) NULL,
        [Remarks] VARCHAR(MAX) NULL,
        [UserName] VARCHAR(100) NULL,
        [MachineName] VARCHAR(100) NULL,
        [DTEntry] DATETIME NOT NULL DEFAULT (getdate()),
        CONSTRAINT [PK_FixedAssets_Disposals] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[FixedAssets_Disposals]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Head_Changes]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Head_Changes] (
        [EntryID] INT NOT NULL,
        [AssetID] VARCHAR(50) NULL,
        [FA_M_RefID_Old] INT NULL,
        [FA_M_RefID_New] INT NULL,
        [Remarks] VARCHAR(255) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Head_Changes]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master_DepreciationRate]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Master_DepreciationRate] (
        [EntryID] INT NOT NULL,
        [FA_M_RefID] INT NULL,
        [DTFrom] DATETIME NULL,
        [DTTo] DATETIME NULL,
        [PercentRate] REAL NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Master_DepreciationRate]';
END
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master_Groups]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[FixedAssets_Master_Groups] (
        [Group_Name] VARCHAR(255) NOT NULL,
        [FA_M_RefID] INT NOT NULL,
        [Group_Name_Main] VARCHAR(50) NOT NULL
    );
    PRINT 'Created table dbo.[FixedAssets_Master_Groups]';
END
GO
IF OBJECT_ID(N'dbo.[GateConcernedContacts]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GateConcernedContacts] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [EmpID] VARCHAR(50) NOT NULL,
        [ContactName] VARCHAR(150) NULL,
        [EmailAddress] VARCHAR(150) NULL,
        [WhatsAppNo] VARCHAR(50) NULL,
        [Active] BIT NOT NULL DEFAULT ((1)),
        [LastUpdatedBy] VARCHAR(50) NULL,
        [LastUpdatedAt] DATETIME NOT NULL DEFAULT (getdate()),
        CONSTRAINT [PK_GateConcernedContacts] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[GateConcernedContacts]';
END
GO
IF OBJECT_ID(N'dbo.[GateNotificationLog]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GateNotificationLog] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [SourceModule] VARCHAR(50) NOT NULL,
        [SourceEntryId] INT NOT NULL,
        [ChannelName] VARCHAR(20) NOT NULL,
        [RecipientName] VARCHAR(150) NULL,
        [RecipientAddress] VARCHAR(150) NULL,
        [MessageBody] VARCHAR(MAX) NULL,
        [DeliveryStatus] VARCHAR(30) NOT NULL DEFAULT ('Queued'),
        [DeliveryResponse] VARCHAR(500) NULL,
        [CreatedAt] DATETIME NOT NULL DEFAULT (getdate()),
        [SentAt] DATETIME NULL,
        [CreatedBy] VARCHAR(50) NULL,
        CONSTRAINT [PK_GateNotificationLog] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[GateNotificationLog]';
END
GO
IF OBJECT_ID(N'dbo.[GatePass_Return]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GatePass_Return] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [GatePassNo] VARCHAR(50) NULL,
        [DT] DATETIME NULL,
        [SenderName] VARCHAR(255) NULL,
        [PersonName] VARCHAR(255) NULL,
        [VehicleNo] VARCHAR(50) NULL,
        [Description] VARCHAR(255) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [Returnable] BIT NULL DEFAULT ((0)),
        [IssdTo] VARCHAR(255) NULL,
        [GatePassType] VARCHAR(50) NULL,
        [ReturnDT] DATETIME NULL,
        [DeptID_From] VARCHAR(50) NULL,
        [DeptID_To] VARCHAR(50) NULL,
        [ApprovedBy_Name] VARCHAR(50) NULL,
        [ApprovedBy_Designation] VARCHAR(50) NULL,
        [VendID] INT NULL,
        [VM_AccNo] VARCHAR(50) NULL,
        CONSTRAINT [PK_GatePass_Return] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[GatePass_Return]';
END
GO
IF OBJECT_ID(N'dbo.[GatePass_Return_Details]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GatePass_Return_Details] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [MEGO_RefID] INT NULL,
        [Detail] VARCHAR(255) NULL,
        [Unit] VARCHAR(50) NULL,
        [Packing] VARCHAR(255) NULL,
        [Qty] INT NULL,
        CONSTRAINT [PK_GatePass_Return_Details] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[GatePass_Return_Details]';
END
GO
IF OBJECT_ID(N'dbo.[GatePass_Return_Receiving]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GatePass_Return_Receiving] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [ME_GO_RefID] INT NULL,
        [RcvDT] DATETIME NULL,
        CONSTRAINT [PK_GatePass_Return_Receiving] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[GatePass_Return_Receiving]';
END
GO
IF OBJECT_ID(N'dbo.[GatePass_Return_Receiving_Detail]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GatePass_Return_Receiving_Detail] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [ME_GO_Rcv_RefID] INT NULL,
        [ME_GO_D_RefID] INT NULL,
        [QtyRcvd] INT NULL
    );
    PRINT 'Created table dbo.[GatePass_Return_Receiving_Detail]';
END
GO
IF OBJECT_ID(N'dbo.[GatePassTypes]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[GatePassTypes] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [GatePassType] VARCHAR(50) NOT NULL,
        [Active] BIT NOT NULL DEFAULT ((1)),
        CONSTRAINT [PK_GatePassTypes] PRIMARY KEY CLUSTERED ([GatePassType] ASC)
    );
    PRINT 'Created table dbo.[GatePassTypes]';
END
GO
IF OBJECT_ID(N'dbo.[Imp_Items]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Imp_Items] (
        [Device_Code] NVARCHAR(50) NULL,
        [Item_Group_Old] NVARCHAR(50) NULL,
        [Main_group] NVARCHAR(50) NULL,
        [New_Item_Group] NVARCHAR(50) NULL,
        [Additional_Group] NVARCHAR(50) NULL
    );
    PRINT 'Created table dbo.[Imp_Items]';
END
GO
IF OBJECT_ID(N'dbo.[Items_Parts]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Items_Parts] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [ItemID_Part] VARCHAR(50) NOT NULL,
        [Qty] REAL NULL,
        [ProcessID] INT NULL,
        CONSTRAINT [PK_Items_Parts] PRIMARY KEY CLUSTERED ([ItemID] ASC, [ItemID_Part] ASC)
    );
    PRINT 'Created table dbo.[Items_Parts]';
END
GO
IF OBJECT_ID(N'dbo.[Items_Parts_Details]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Items_Parts_Details] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [Part_Type] VARCHAR(50) NOT NULL,
        [ItemID_Part] VARCHAR(50) NOT NULL,
        [PVG_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        CONSTRAINT [PK_Items_Parts_Details] PRIMARY KEY CLUSTERED ([ItemID] ASC, [Part_Type] ASC, [ItemID_Part] ASC, [PVG_RefID] ASC)
    );
    PRINT 'Created table dbo.[Items_Parts_Details]';
END
GO
IF OBJECT_ID(N'dbo.[MaterialInward]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[MaterialInward] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PoNumber] VARCHAR(50) NULL,
        [SupplierName] VARCHAR(150) NULL,
        [VehicleEntryId] INT NULL,
        [VehicleNumber] VARCHAR(50) NULL,
        [DriverName] VARCHAR(100) NULL,
        [DeliveryChallanNo] VARCHAR(50) NULL,
        [InvoiceNo] VARCHAR(50) NULL,
        [Weighment] DECIMAL(18, 3) NULL,
        [EntryTime] DATETIME NOT NULL DEFAULT (getdate()),
        [Status] VARCHAR(20) NOT NULL DEFAULT ('Open'),
        [CreatedBy] VARCHAR(50) NULL,
        [UpdatedBy] VARCHAR(50) NULL,
        [CreatedAt] DATETIME NOT NULL DEFAULT (getdate()),
        [UpdatedAt] DATETIME NULL,
        [Remarks] VARCHAR(255) NULL,
        CONSTRAINT [PK_MaterialInward] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[MaterialInward]';
END
GO
IF OBJECT_ID(N'dbo.[MaterialInwardLines]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[MaterialInwardLines] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [MaterialInwardId] INT NOT NULL,
        [MaterialName] VARCHAR(150) NOT NULL,
        [Quantity] DECIMAL(18, 3) NOT NULL DEFAULT ((0)),
        [Uom] VARCHAR(25) NULL,
        CONSTRAINT [PK_MaterialInwardLines] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[MaterialInwardLines]';
END
GO
IF OBJECT_ID(N'dbo.[MaterialOutward]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[MaterialOutward] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [SalesOrderNo] VARCHAR(50) NULL,
        [DeliveryOrderNo] VARCHAR(50) NULL,
        [CustomerName] VARCHAR(150) NULL,
        [VehicleEntryId] INT NULL,
        [VehicleNumber] VARCHAR(50) NULL,
        [DriverName] VARCHAR(100) NULL,
        [Weighment] DECIMAL(18, 3) NULL,
        [EntryTime] DATETIME NOT NULL DEFAULT (getdate()),
        [Status] VARCHAR(20) NOT NULL DEFAULT ('Dispatched'),
        [CreatedBy] VARCHAR(50) NULL,
        [UpdatedBy] VARCHAR(50) NULL,
        [CreatedAt] DATETIME NOT NULL DEFAULT (getdate()),
        [UpdatedAt] DATETIME NULL,
        [Remarks] VARCHAR(255) NULL,
        CONSTRAINT [PK_MaterialOutward] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[MaterialOutward]';
END
GO
IF OBJECT_ID(N'dbo.[MaterialOutwardLines]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[MaterialOutwardLines] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [MaterialOutwardId] INT NOT NULL,
        [MaterialName] VARCHAR(150) NOT NULL,
        [Quantity] DECIMAL(18, 3) NOT NULL DEFAULT ((0)),
        [Uom] VARCHAR(25) NULL,
        CONSTRAINT [PK_MaterialOutwardLines] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[MaterialOutwardLines]';
END
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateInTemp]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[MiscEntries_GateInTemp] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [GatePassNo] VARCHAR(50) NULL,
        [DT] DATETIME NULL,
        [PersonName] VARCHAR(255) NULL,
        [VehicleNo] VARCHAR(50) NULL,
        [Description] VARCHAR(255) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [EmpID] VARCHAR(50) NULL,
        [GatePassType] INT NULL DEFAULT ((0)),
        [DeptID] VARCHAR(50) NULL,
        [Approved_HOD] BIT NULL DEFAULT ((0)),
        [Approved] BIT NULL DEFAULT ((0)),
        [Approved_Finance] BIT NULL DEFAULT ((0)),
        [GatePassType2] INT NULL DEFAULT ((0)),
        [VendID] INT NULL,
        [VendNameManual] VARCHAR(500) NULL,
        [EmpNameManual] VARCHAR(50) NULL,
        [GatePassTypeName] VARCHAR(50) NULL,
        [VM_AccNo] VARCHAR(50) NULL,
        CONSTRAINT [PK_MiscEntries_GateInTemp] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[MiscEntries_GateInTemp]';
END
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateInTemp_Details]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[MiscEntries_GateInTemp_Details] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [MEGO_RefID] INT NULL,
        [Detail] VARCHAR(255) NULL,
        [Unit] VARCHAR(50) NULL,
        [Rate] REAL NULL,
        [Qty] REAL NULL,
        [ReturnType] VARCHAR(20) NULL,
        [ReturnDT] DATETIME NULL,
        [QtyRcvd] REAL NULL,
        [RcvdDT] DATETIME NULL,
        [RcvdBy] VARCHAR(50) NULL,
        [RcvdRemarks] VARCHAR(255) NULL
    );
    PRINT 'Created table dbo.[MiscEntries_GateInTemp_Details]';
END
GO
IF OBJECT_ID(N'dbo.[P_M_I_W_O_I_Adjustment]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_M_I_W_O_I_Adjustment] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PWOI_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        CONSTRAINT [PK_P_M_I_W_O_I_Adjustment] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[P_M_I_W_O_I_Adjustment]';
END
GO
IF OBJECT_ID(N'dbo.[P_M_I_W_O_I_Adjustment_Detail]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_M_I_W_O_I_Adjustment_Detail] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PMIWOIA_RefID] INT NOT NULL,
        [PMIASP_RefID] INT NOT NULL,
        [Qty] INT NOT NULL
    );
    PRINT 'Created table dbo.[P_M_I_W_O_I_Adjustment_Detail]';
END
GO
IF OBJECT_ID(N'dbo.[P_P_P_Move_To_Production]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_P_P_Move_To_Production] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PWOIP_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        CONSTRAINT [PK_P_P_P_Move_To_Production] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[P_P_P_Move_To_Production]';
END
GO
IF OBJECT_ID(N'dbo.[P_P_P_Move_To_Production_Detail]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_P_P_Move_To_Production_Detail] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_P_MTSFP_RefID] INT NOT NULL,
        [P_P_P_MTP_RefID] INT NOT NULL,
        [Qty] INT NOT NULL
    );
    PRINT 'Created table dbo.[P_P_P_Move_To_Production_Detail]';
END
GO
IF OBJECT_ID(N'dbo.[P_P_P_Move_To_Semi_Finish]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_P_P_Move_To_Semi_Finish] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_P_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [Opening] BIT NOT NULL DEFAULT ((0)),
        [Remarks] VARCHAR(255) NULL,
        CONSTRAINT [PK_P_P_P_Move_To_Semi_Finish] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[P_P_P_Move_To_Semi_Finish]';
END
GO
IF OBJECT_ID(N'dbo.[P_P_P_Move_To_Semi_Finish_Placement]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_P_P_Move_To_Semi_Finish_Placement] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_P_MTS_RefID] INT NOT NULL,
        [Shelf_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        [DT] DATETIME NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        CONSTRAINT [PK_P_P_P_Move_To_Semi_Finish_Placement] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[P_P_P_Move_To_Semi_Finish_Placement]';
END
GO
IF OBJECT_ID(N'dbo.[P_P_P_Skip_Process]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[P_P_P_Skip_Process] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_P_RefID] INT NOT NULL,
        [ProcessID_Old] INT NOT NULL,
        [ProcessID_New] INT NOT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate())
    );
    PRINT 'Created table dbo.[P_P_P_Skip_Process]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Attachments]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Attachments] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [File_Name] VARCHAR(255) NULL,
        [File_Type] VARCHAR(50) NULL,
        [Attachment_Type] TINYINT NULL,
        CONSTRAINT [PK_Parts_Attachments] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Attachments]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Main_Items]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Main_Items] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [ItemID] VARCHAR(50) NOT NULL,
        [Qty] INT NOT NULL,
        [Remarks] VARCHAR(4000) NULL,
        [PWOI_RefID] INT NOT NULL,
        [DT] DATETIME NULL,
        [Opening] BIT NOT NULL DEFAULT ((0)),
        CONSTRAINT [PK_Parts_Main_Items] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Main_Items]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Main_Items_Adjustment]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Main_Items_Adjustment] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_M_I_RefID] INT NOT NULL,
        [Qty_Closed] INT NULL,
        [Qty_Stock] INT NULL,
        [DT] DATETIME NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        CONSTRAINT [PK_Parts_Main_Items_Adjustment] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Main_Items_Adjustment]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Main_Items_Adjustment_Stock_Placement]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Main_Items_Adjustment_Stock_Placement] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_M_I_A_RefID] INT NOT NULL,
        [Shelf_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        [DT] DATETIME NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        CONSTRAINT [PK_Parts_Main_Items_Adjustment_Stock_Placement] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Main_Items_Adjustment_Stock_Placement]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Main_Items_PPA]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Main_Items_PPA] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_M_I_RefID] INT NOT NULL,
        [P_P_A_RefID] INT NOT NULL,
        [Qty] INT NOT NULL
    );
    PRINT 'Created table dbo.[Parts_Main_Items_PPA]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Production]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Production] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [DT] DATETIME NOT NULL,
        [FA_RefID] INT NOT NULL,
        [ItemID_Part] VARCHAR(50) NOT NULL,
        [Qty_Part] INT NOT NULL,
        [RMID] INT NOT NULL,
        [Qty_RM] INT NOT NULL,
        [ProcessID] INT NOT NULL,
        [EmpID] VARCHAR(50) NOT NULL,
        [Rejection] INT NULL,
        [ReWork] INT NULL,
        CONSTRAINT [PK_Parts_Production] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Production]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Production_Assembly]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Production_Assembly] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_P_RefID] INT NOT NULL,
        [DT] DATETIME NOT NULL,
        [Qty] INT NULL,
        [Qty_Closed] INT NULL,
        [Qty_Stock] INT NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL,
        [Forward] BIT NOT NULL DEFAULT ((0)),
        [UserName_Forward] VARCHAR(50) NULL,
        [MachineName_Forward] VARCHAR(50) NULL,
        [DTEntry_Forward] DATETIME NULL,
        CONSTRAINT [PK_Parts_Production_Assembly] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Production_Assembly]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Production_Association]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Production_Association] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_W_O_I_P_RefID] INT NOT NULL,
        [Qty] INT NOT NULL,
        [Forward] BIT NOT NULL DEFAULT ((0)),
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [ItemID_Part] VARCHAR(50) NULL,
        [ProcessID] INT NULL,
        [DT] DATETIME NULL,
        CONSTRAINT [PK_Parts_Production_Association] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Production_Association]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Production_Association_Detail]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Production_Association_Detail] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_A_RefID] INT NOT NULL,
        [P_P_RefID] INT NOT NULL,
        [Qty] INT NOT NULL
    );
    PRINT 'Created table dbo.[Parts_Production_Association_Detail]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Production_Processwise]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Production_Processwise] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [P_P_A_RefID] INT NULL,
        [DT] DATETIME NULL,
        [ProcessID] INT NOT NULL,
        [Qty] INT NOT NULL DEFAULT ((0)),
        [Rejection] INT NOT NULL DEFAULT ((0)),
        [ReWork] INT NOT NULL DEFAULT ((0)),
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL,
        [DT_QC] DATETIME NULL,
        [Rejection_QC] INT NULL,
        [ReWork_QC] INT NULL,
        [UserName_QC] VARCHAR(50) NULL,
        [MachineName_QC] VARCHAR(50) NULL,
        [DTEntry_QC] DATETIME NULL,
        [Forward] BIT NOT NULL DEFAULT ((0)),
        [UserName_Forward] VARCHAR(50) NULL,
        [MachineName_Forward] VARCHAR(50) NULL,
        [DTEntry_Forward] DATETIME NULL,
        [P_P_P_RefID] INT NULL,
        [Accepted] BIT NOT NULL DEFAULT ((0)),
        [UserName_Accepted] VARCHAR(50) NULL,
        [MachineName_Accepted] VARCHAR(50) NULL,
        [DTEntry_Accepted] DATETIME NULL,
        [Accepted_QC] BIT NOT NULL DEFAULT ((0)),
        [UserName_Accepted_QC] VARCHAR(50) NULL,
        [MachineName_Accepted_QC] VARCHAR(50) NULL,
        [DTEntry_Accepted_QC] NCHAR(10) NULL,
        [Accepted_Next] BIT NOT NULL DEFAULT ((0)),
        [Move_To_SF] INT NULL,
        [P_P_P_M_T_P_RefID] INT NULL,
        [P_W_O_I_P_RefID] INT NULL,
        [ItemID_Part_SF] VARCHAR(50) NULL,
        [ItemID_Main_SF] VARCHAR(50) NULL,
        [Forward_From_Production_Done] BIT NOT NULL DEFAULT ((0)),
        CONSTRAINT [PK_Parts_Production_Processwise] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Production_Processwise]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Work_Order]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Work_Order] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [CustCode] VARCHAR(50) NOT NULL,
        [OrderNo] VARCHAR(50) NOT NULL,
        [DT] DATETIME NULL,
        [DT_Promise] DATETIME NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        CONSTRAINT [PK_Parts_Work_Order] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Work_Order]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Work_Order_Items]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Work_Order_Items] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PWO_RefID] INT NOT NULL,
        [FOI_RefID] INT NOT NULL,
        [Production_Qty] INT NOT NULL,
        [ItemID_Main] VARCHAR(50) NULL,
        CONSTRAINT [PK_Parts_Work_Order_Items] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Work_Order_Items]';
END
GO
IF OBJECT_ID(N'dbo.[Parts_Work_Order_Items_Parts]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Parts_Work_Order_Items_Parts] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PWOI_RefID] INT NOT NULL,
        [ItemID_Part] VARCHAR(50) NOT NULL,
        [Production_Qty] INT NOT NULL,
        [Parts_Type] VARCHAR(50) NOT NULL,
        [PVG_RefID] INT NOT NULL DEFAULT ((0)),
        CONSTRAINT [PK_Parts_Work_Order_Items_Parts] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[Parts_Work_Order_Items_Parts]';
END
GO
IF OBJECT_ID(N'dbo.[PartsVariableGroups]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PartsVariableGroups] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [GroupName] VARCHAR(50) NULL,
        CONSTRAINT [PK_PartsVariableGroups] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[PartsVariableGroups]';
END
GO
IF OBJECT_ID(N'dbo.[PartsVariableGroups_Items]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PartsVariableGroups_Items] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [PVG_RefID] INT NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [Qty] INT NOT NULL,
        CONSTRAINT [PK_PartsVariableGroups_Items] PRIMARY KEY CLUSTERED ([PVG_RefID] ASC, [ItemID] ASC)
    );
    PRINT 'Created table dbo.[PartsVariableGroups_Items]';
END
GO
IF OBJECT_ID(N'dbo.[PendingVoucherApprovals]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PendingVoucherApprovals] (
        [RequestID] INT IDENTITY(1, 1) NOT NULL,
        [TaskItemId] INT NULL,
        [VoucherType] VARCHAR(20) NOT NULL,
        [VDate] DATETIME NOT NULL,
        [TotalAmount] DECIMAL(18, 2) NOT NULL CONSTRAINT [DF_PendingVoucherApprovals_TotalAmt] DEFAULT ((0)),
        [Summary] NVARCHAR(500) NOT NULL CONSTRAINT [DF_PendingVoucherApprovals_Summary] DEFAULT (''),
        [PayloadJson] NVARCHAR(MAX) NOT NULL,
        [ChqBookNo] NVARCHAR(50) NULL,
        [ChequeNo] NVARCHAR(50) NULL,
        [Status] VARCHAR(20) NOT NULL CONSTRAINT [DF_PendingVoucherApprovals_Status] DEFAULT ('Pending'),
        [RequestedBy] NVARCHAR(100) NOT NULL,
        [RequestedAt] DATETIME NOT NULL CONSTRAINT [DF_PendingVoucherApprovals_ReqAt] DEFAULT (getdate()),
        [ReviewedBy] NVARCHAR(100) NULL,
        [ReviewedAt] DATETIME NULL,
        [ReviewRemarks] NVARCHAR(500) NULL,
        [PostedVchrNo] VARCHAR(50) NULL,
        CONSTRAINT [PK_PendingVoucherApprovals] PRIMARY KEY CLUSTERED ([RequestID] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_PendingVoucherApprovals_Status_ReqAt] ON [dbo].[PendingVoucherApprovals] ([Status] ASC, [RequestedAt] DESC);
    PRINT 'Created table dbo.[PendingVoucherApprovals]';
END
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_SF_Allocations]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PPC_Order_Item_SF_Allocations] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [OrderNo] VARCHAR(100) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [SOO_RefID] INT NOT NULL,
        [ProcessID] INT NOT NULL,
        [ProcessName] NVARCHAR(100) NULL,
        [LotNo] VARCHAR(100) NULL,
        [BatchNo] VARCHAR(100) NULL,
        [Shelf_RefID] INT NULL,
        [StoreLocation] NVARCHAR(200) NULL,
        [AllocatedQty] INT NOT NULL,
        [CreatedAt] DATETIME2(7) NOT NULL DEFAULT (getutcdate()),
        [CreatedBy] NVARCHAR(100) NULL,
        PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_PPC_SF_Alloc_Order_Item] ON [dbo].[PPC_Order_Item_SF_Allocations] ([OrderNo] ASC, [ItemID] ASC);
    PRINT 'Created table dbo.[PPC_Order_Item_SF_Allocations]';
END
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Planning_Exceptions]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PPC_Order_Planning_Exceptions] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [OrderNo] VARCHAR(100) NOT NULL,
        [ItemID] VARCHAR(50) NOT NULL,
        [ExceptionType] VARCHAR(50) NOT NULL,
        [AffectedQty] INT NOT NULL DEFAULT ((0)),
        [SourceRef] VARCHAR(100) NULL,
        [Reason] NVARCHAR(500) NOT NULL,
        [CreatedBy] NVARCHAR(100) NOT NULL,
        [CreatedAt] DATETIME2(7) NOT NULL DEFAULT (getutcdate()),
        PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_PPC_Exceptions_Order_Item] ON [dbo].[PPC_Order_Planning_Exceptions] ([OrderNo] ASC, [ItemID] ASC, [CreatedAt] DESC);
    PRINT 'Created table dbo.[PPC_Order_Planning_Exceptions]';
END
GO
IF OBJECT_ID(N'dbo.[ProcessMaturityMapping]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[ProcessMaturityMapping] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [ProcessID] INT NOT NULL,
        [MaturityProcessID] INT NOT NULL,
        CONSTRAINT [PK_ProcessMaturityMapping] PRIMARY KEY CLUSTERED ([EntryID] ASC),
        CONSTRAINT [UQ_ProcessMaturityMapping_ProcessID] UNIQUE NONCLUSTERED ([ProcessID] ASC)
    );
    PRINT 'Created table dbo.[ProcessMaturityMapping]';
END
GO
IF OBJECT_ID(N'dbo.[PTC_Printing]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[PTC_Printing] (
        [OrderNo] VARCHAR(50) NULL,
        [ItemCode] VARCHAR(50) NULL,
        [Qty] INT NULL,
        [CustCode] VARCHAR(50) NULL,
        [Country] VARCHAR(50) NULL,
        [DT] DATETIME NULL,
        [ItemName] VARCHAR(255) NULL,
        [ItemSize] VARCHAR(255) NULL,
        [SizeUnit] VARCHAR(50) NULL,
        [Type] VARCHAR(50) NULL,
        [Packaging] VARCHAR(50) NULL,
        [DeliveryDT] DATETIME NULL,
        [SNo] INT NULL,
        [ProcessID] INT NULL,
        [Description] VARCHAR(255) NULL,
        [RcvdQty] INT NULL,
        [LotNo] VARCHAR(50) NULL,
        [VendID] INT NULL,
        [VenderName] VARCHAR(255) NULL,
        [RcvDT] DATETIME NULL,
        [IssDT] DATETIME NULL,
        [MinProcessID] INT NULL,
        [Wastage] INT NULL,
        [PassQty] INT NULL,
        [EmpID] VARCHAR(50) NULL,
        [Name] VARCHAR(255) NULL,
        [ReWorkQty] INT NULL,
        [CompItemCode] VARCHAR(50) NULL,
        [Code] VARCHAR(50) NULL,
        [ProcessNameUrdu] NVARCHAR(255) NULL,
        [ItemNameUrdu] NVARCHAR(255) NULL,
        [RcvEmpName] VARCHAR(50) NULL,
        [Rate] REAL NULL,
        [MasterPONo] VARCHAR(50) NULL,
        [SteelBatchNo] VARCHAR(50) NULL,
        [ForgeBatchNo] VARCHAR(50) NULL,
        [SFRemarks] VARCHAR(255) NULL,
        [SplitQty] INT NULL,
        [SplitType] TINYINT NULL,
        [ToOrderNo] VARCHAR(50) NULL,
        [ToLotNo] VARCHAR(50) NULL,
        [FromOrderNo] VARCHAR(50) NULL,
        [FromLotNo] VARCHAR(50) NULL,
        [SplitQtyFrom] INT NULL,
        [FromItemCode] VARCHAR(50) NULL,
        [ToItemCode] VARCHAR(50) NULL,
        [RecieptID] VARCHAR(50) NULL,
        [IssSFLotNo] VARCHAR(50) NULL,
        [IssSFRemarks] VARCHAR(50) NULL,
        [IssSFQty] INT NULL,
        [LotLastEntryID] INT NULL,
        [ShippedQty] INT NULL,
        [FromLotPolisher] VARCHAR(50) NULL,
        [FromLotOriginator] VARCHAR(50) NULL,
        [RcvTemperValue] VARCHAR(50) NULL,
        [IssSpecialInstructions] VARCHAR(50) NULL,
        [InternalRefNo] VARCHAR(50) NULL,
        [PGReference] VARCHAR(50) NULL,
        [ReceivedEntryID] INT NULL,
        [Employees] VARCHAR(255) NULL,
        [Quality] VARCHAR(255) NULL,
        [RepairLots] VARCHAR(255) NULL,
        [LotTransferRemarks] VARCHAR(255) NULL,
        [LotTransferRemarksFrom] VARCHAR(255) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [Hub_Name] VARCHAR(50) NULL,
        [VI_DT] DATETIME NULL,
        [VID_Batch_No] VARCHAR(50) NULL,
        [MasterPODT] DATETIME NULL,
        [StoreName] VARCHAR(50) NULL,
        [Location] VARCHAR(50) NULL,
        [Lots_List_Batch_No] VARCHAR(50) NULL,
        [Reference_LotNo] VARCHAR(50) NULL,
        [Mill_Certificate_No] VARCHAR(50) NULL,
        [Mill_Certificate_No_From_RM] VARCHAR(50) NULL,
        [HRC_From] INT NULL,
        [HRC_To] INT NULL,
        [Lots_List_Forge_Batch_No] VARCHAR(50) NULL,
        [FinQuality] VARCHAR(50) NULL,
        [SpecialInstructions_FCC] VARCHAR(50) NULL,
        [StampInstructions] VARCHAR(50) NULL,
        [PackingInstructions] VARCHAR(50) NULL,
        [MDMA] VARCHAR(50) NULL,
        [SFDA_Listing_No] VARCHAR(50) NULL,
        [MD_Group] VARCHAR(50) NULL,
        [ItemPic] IMAGE NULL,
        [FOI_Stamps] VARCHAR(50) NULL,
        [SpecialInstruction] VARCHAR(50) NULL,
        [BatchNo] VARCHAR(50) NULL,
        [Maker_Second_Name] VARCHAR(50) NULL,
        [Finishing] VARCHAR(50) NULL,
        [ItemOrderNo] VARCHAR(50) NULL,
        [DeliveryDate] DATETIME NULL,
        [ItemRemarks] VARCHAR(50) NULL,
        [VI_UserName] VARCHAR(50) NULL,
        [VI_MachineName] VARCHAR(50) NULL,
        [IssEmpID] VARCHAR(50) NULL,
        [Iss_Emp_Name] VARCHAR(50) NULL
    );
    PRINT 'Created table dbo.[PTC_Printing]';
END
GO
IF OBJECT_ID(N'dbo.[RemoteAccessRequests]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[RemoteAccessRequests] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [UserID] INT NOT NULL,
        [UserName] VARCHAR(50) NOT NULL,
        [ClientIP] VARCHAR(50) NOT NULL,
        [RequestDT] DATETIME NOT NULL DEFAULT (getdate()),
        [Reason] NVARCHAR(255) NULL,
        [Status] VARCHAR(20) NOT NULL DEFAULT ('Pending'),
        [DurationMinutes] INT NULL,
        [ExpiresAt] DATETIME NULL,
        [ActionDT] DATETIME NULL,
        [ActionByUserID] INT NULL,
        [ActionByUserName] VARCHAR(50) NULL,
        [Remarks] NVARCHAR(255) NULL,
        PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_RemoteAccessRequests_Expires] ON [dbo].[RemoteAccessRequests] ([Status] ASC, [ExpiresAt] ASC);
    CREATE NONCLUSTERED INDEX [IX_RemoteAccessRequests_User_Status] ON [dbo].[RemoteAccessRequests] ([UserID] ASC, [Status] ASC, [RequestDT] DESC);
    PRINT 'Created table dbo.[RemoteAccessRequests]';
END
GO
IF OBJECT_ID(N'dbo.[ScheduledWhatsAppAlertLog]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[ScheduledWhatsAppAlertLog] (
        [LogID] BIGINT IDENTITY(1, 1) NOT NULL,
        [AlertKey] VARCHAR(64) NOT NULL,
        [RunAt] DATETIME NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlertLog_RunAt] DEFAULT (getdate()),
        [TriggeredBy] NVARCHAR(100) NOT NULL,
        [RecipientsCount] INT NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlertLog_RecipCnt] DEFAULT ((0)),
        [SuccessCount] INT NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlertLog_SuccCnt] DEFAULT ((0)),
        [Status] NVARCHAR(30) NOT NULL,
        [Details] NVARCHAR(1000) NULL,
        CONSTRAINT [PK_ScheduledWhatsAppAlertLog] PRIMARY KEY CLUSTERED ([LogID] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_ScheduledWhatsAppAlertLog_Key_RunAt] ON [dbo].[ScheduledWhatsAppAlertLog] ([AlertKey] ASC, [RunAt] DESC);
    PRINT 'Created table dbo.[ScheduledWhatsAppAlertLog]';
END
GO
IF OBJECT_ID(N'dbo.[ScheduledWhatsAppAlerts]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[ScheduledWhatsAppAlerts] (
        [AlertID] INT IDENTITY(1, 1) NOT NULL,
        [AlertKey] VARCHAR(64) NOT NULL,
        [AlertName] NVARCHAR(150) NOT NULL,
        [Category] NVARCHAR(50) NOT NULL,
        [Description] NVARCHAR(300) NULL,
        [DeliveryFormat] VARCHAR(20) NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_Format] DEFAULT ('PDF'),
        [ScheduleTime] VARCHAR(5) NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_Time] DEFAULT ('18:00'),
        [SkipSunday] BIT NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_SkipSun] DEFAULT ((1)),
        [SkipIfEmpty] BIT NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_SkipEmpty] DEFAULT ((1)),
        [Enabled] BIT NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_Enabled] DEFAULT ((0)),
        [Recipients] NVARCHAR(MAX) NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_Recipients] DEFAULT (''),
        [LastSentDate] DATE NULL,
        [LastRunAt] DATETIME NULL,
        [LastStatus] NVARCHAR(400) NULL,
        [DisplayOrder] INT NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_Order] DEFAULT ((0)),
        [DeliveryChannel] VARCHAR(20) NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_Channel] DEFAULT ('WhatsApp'),
        [EmailRecipients] NVARCHAR(MAX) NOT NULL CONSTRAINT [DF_ScheduledWhatsAppAlerts_EmailRecip] DEFAULT (''),
        CONSTRAINT [PK_ScheduledWhatsAppAlerts] PRIMARY KEY CLUSTERED ([AlertID] ASC),
        CONSTRAINT [UQ_ScheduledWhatsAppAlerts_Key] UNIQUE NONCLUSTERED ([AlertKey] ASC)
    );
    PRINT 'Created table dbo.[ScheduledWhatsAppAlerts]';
END
GO
IF OBJECT_ID(N'dbo.[SystemFieldConfigurations]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[SystemFieldConfigurations] (
        [SettingID] INT IDENTITY(1, 1) NOT NULL,
        [Module] VARCHAR(50) NOT NULL,
        [FormKey] VARCHAR(50) NOT NULL,
        [FieldKey] VARCHAR(50) NOT NULL,
        [IsRequired] BIT NOT NULL DEFAULT ((1)),
        [IsVisible] BIT NOT NULL DEFAULT ((1)),
        [Description] VARCHAR(255) NULL,
        PRIMARY KEY CLUSTERED ([SettingID] ASC)
    );
    CREATE UNIQUE NONCLUSTERED INDEX [UQ_SystemFieldConfigurations] ON [dbo].[SystemFieldConfigurations] ([Module] ASC, [FormKey] ASC, [FieldKey] ASC);
    PRINT 'Created table dbo.[SystemFieldConfigurations]';
END
GO
IF OBJECT_ID(N'dbo.[UserLoginHistory]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[UserLoginHistory] (
        [EntryID] BIGINT IDENTITY(1, 1) NOT NULL,
        [SessionToken] VARCHAR(64) NOT NULL,
        [UserID] INT NULL,
        [UserName] NVARCHAR(100) NOT NULL,
        [Status] VARCHAR(30) NOT NULL,
        [FailureReason] NVARCHAR(300) NULL,
        [IpAddress] VARCHAR(64) NULL,
        [Browser] NVARCHAR(120) NULL,
        [UserAgent] NVARCHAR(500) NULL,
        [LoginTime] DATETIME NOT NULL CONSTRAINT [DF_UserLoginHistory_LoginTime] DEFAULT (getdate()),
        [LogoutTime] DATETIME NULL,
        [LogoutReason] VARCHAR(50) NULL,
        CONSTRAINT [PK_UserLoginHistory] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    CREATE NONCLUSTERED INDEX [IX_UserLoginHistory_LoginTime] ON [dbo].[UserLoginHistory] ([LoginTime] DESC);
    CREATE NONCLUSTERED INDEX [IX_UserLoginHistory_UserName_LoginTime] ON [dbo].[UserLoginHistory] ([UserName] ASC, [LoginTime] DESC);
    CREATE NONCLUSTERED INDEX [IX_UserLoginHistory_SessionToken] ON [dbo].[UserLoginHistory] ([SessionToken] ASC);
    PRINT 'Created table dbo.[UserLoginHistory]';
END
GO
IF OBJECT_ID(N'dbo.[VehicleCategories]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[VehicleCategories] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [CategoryName] VARCHAR(50) NOT NULL,
        [SortOrder] INT NOT NULL DEFAULT ((0)),
        [Active] BIT NOT NULL DEFAULT ((1)),
        CONSTRAINT [PK_VehicleCategories] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[VehicleCategories]';
END
GO
IF OBJECT_ID(N'dbo.[VehicleEntries]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[VehicleEntries] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [VehicleNumber] VARCHAR(50) NOT NULL,
        [VehicleType] VARCHAR(50) NULL,
        [DriverName] VARCHAR(100) NULL,
        [DriverCNIC] VARCHAR(50) NULL,
        [DriverMobile] VARCHAR(50) NULL,
        [SupplierCompany] VARCHAR(150) NULL,
        [Transporter] VARCHAR(150) NULL,
        [Purpose] VARCHAR(255) NULL,
        [CategoryId] INT NULL,
        [EntryTime] DATETIME NOT NULL DEFAULT (getdate()),
        [ExitTime] DATETIME NULL,
        [VehiclePhotoBase64] VARCHAR(MAX) NULL,
        [Status] VARCHAR(20) NOT NULL DEFAULT ('Inside'),
        [CreatedBy] VARCHAR(50) NULL,
        [UpdatedBy] VARCHAR(50) NULL,
        [CreatedAt] DATETIME NOT NULL DEFAULT (getdate()),
        [UpdatedAt] DATETIME NULL,
        [Remarks] VARCHAR(255) NULL,
        CONSTRAINT [PK_VehicleEntries] PRIMARY KEY CLUSTERED ([EntryID] ASC)
    );
    PRINT 'Created table dbo.[VehicleEntries]';
END
GO
IF OBJECT_ID(N'dbo.[Visitors]', N'U') IS NULL
BEGIN
    CREATE TABLE [dbo].[Visitors] (
        [EntryID] INT IDENTITY(1, 1) NOT NULL,
        [VisitorName] VARCHAR(50) NULL,
        [CompanyName] VARCHAR(50) NULL,
        [NICNumber] VARCHAR(50) NULL,
        [EmpID] VARCHAR(50) NULL,
        [DT] DATETIME NULL,
        [Purpose] VARCHAR(255) NULL,
        [Remarks] VARCHAR(255) NULL,
        [UserName] VARCHAR(50) NULL,
        [MachineName] VARCHAR(50) NULL,
        [DTEntry] DATETIME NULL DEFAULT (getdate()),
        [TimeOut] DATETIME NULL,
        [ConcernedPerson] VARCHAR(50) NULL,
        [MobileNo] VARCHAR(50) NULL,
        [CardNo] VARCHAR(50) NULL,
        [VendID] INT NULL,
        [EmpNameManual] VARCHAR(50) NULL,
        [VendNameManual] VARCHAR(50) NULL,
        [ConcernedPersonEmail] VARCHAR(150) NULL,
        [ConcernedPersonWhatsApp] VARCHAR(50) NULL,
        [NotifyByEmail] BIT NOT NULL DEFAULT ((0)),
        [NotifyByWhatsApp] BIT NOT NULL DEFAULT ((0)),
        [VisitCode] VARCHAR(50) NULL,
        [QrPayload] VARCHAR(255) NULL,
        [LastNotificationAt] DATETIME NULL,
        [NotificationStatus] VARCHAR(50) NULL,
        [OutVerifiedBy] VARCHAR(50) NULL,
        [OutVerifiedAt] DATETIME NULL,
        [OutVerificationInput] VARCHAR(100) NULL
    );
    PRINT 'Created table dbo.[Visitors]';
END
GO

/* =========================================================================
   SECTION 2: MISSING COLUMNS ON EXISTING TABLES (97)
   ========================================================================= */
IF OBJECT_ID(N'dbo.[Accounts]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Accounts]', N'BudgetAccount') IS NULL
    ALTER TABLE [dbo].[Accounts] ADD [BudgetAccount] BIT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Accounts]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Accounts]', N'BudgetAccount_Glance') IS NULL
    ALTER TABLE [dbo].[Accounts] ADD [BudgetAccount_Glance] BIT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Accounts]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Accounts]', N'IsNonTransaction') IS NULL
    ALTER TABLE [dbo].[Accounts] ADD [IsNonTransaction] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Accounts]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Accounts]', N'ShowInExpenseReport') IS NULL
    ALTER TABLE [dbo].[Accounts] ADD [ShowInExpenseReport] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Accounts]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Accounts]', N'ShowInBalanceSheet') IS NULL
    ALTER TABLE [dbo].[Accounts] ADD [ShowInBalanceSheet] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Accounts]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Accounts]', N'SpecialAccount') IS NULL
    ALTER TABLE [dbo].[Accounts] ADD [SpecialAccount] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[AttendanceMachine]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[AttendanceMachine]', N'Clientkey') IS NULL
    ALTER TABLE [dbo].[AttendanceMachine] ADD [Clientkey] VARCHAR(50) NULL DEFAULT ('Default');
GO
IF OBJECT_ID(N'dbo.[Departments]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Departments]', N'Department_Sort_Index') IS NULL
    ALTER TABLE [dbo].[Departments] ADD [Department_Sort_Index] INT NULL;
GO
IF OBJECT_ID(N'dbo.[FCustomerOrders]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FCustomerOrders]', N'OrderPriority') IS NULL
    ALTER TABLE [dbo].[FCustomerOrders] ADD [OrderPriority] TINYINT NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'AcumulatedDepriciation') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [AcumulatedDepriciation] REAL NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'DepriciationRate') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [DepriciationRate] REAL NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'VRDPO_RefID') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [VRDPO_RefID] INT NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'OldCode') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [OldCode] VARCHAR(255) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'Disposed') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [Disposed] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'DTDisposal') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [DTDisposal] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'SalePrice') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [SalePrice] REAL NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'WDV') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [WDV] REAL NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'Remarks') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [Remarks] VARCHAR(1000) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'From_JV') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [From_JV] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'VchrNo') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [VchrNo] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'Disposed_Type') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [Disposed_Type] TINYINT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'EmpID') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [EmpID] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'Approved') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [Approved] TINYINT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'RcvProcessDT') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [RcvProcessDT] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'UserName') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [UserName] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'MachineName') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [MachineName] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'CaseClosed') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [CaseClosed] TINYINT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'CC_UserName') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [CC_UserName] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'CC_MachineName') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [CC_MachineName] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'CC_EntryDT') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [CC_EntryDT] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'EntryDT') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [EntryDT] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets]', N'InActiveDT') IS NULL
    ALTER TABLE [dbo].[FixedAssets] ADD [InActiveDT] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'PercentRate') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [PercentRate] REAL NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'AccumAccNo') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [AccumAccNo] NVARCHAR(510) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'DepriciationAccNo') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [DepriciationAccNo] NVARCHAR(510) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'DepriciationMethodID') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [DepriciationMethodID] TINYINT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'Tag') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [Tag] TINYINT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'COA_AccNo') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [COA_AccNo] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'DepAccNo_Dr') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [DepAccNo_Dr] NVARCHAR(100) NULL;
GO
IF OBJECT_ID(N'dbo.[FixedAssets_Master]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[FixedAssets_Master]', N'DepAccNo_Cr') IS NULL
    ALTER TABLE [dbo].[FixedAssets_Master] ADD [DepAccNo_Cr] NVARCHAR(100) NULL;
GO
IF OBJECT_ID(N'dbo.[Heads]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Heads]', N'BudgetAccount_Glance') IS NULL
    ALTER TABLE [dbo].[Heads] ADD [BudgetAccount_Glance] BIT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[ItemGroups]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[ItemGroups]', N'Parts') IS NULL
    ALTER TABLE [dbo].[ItemGroups] ADD [Parts] BIT NULL CONSTRAINT [DF_ItemGroups_Parts] DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[ItemGroups]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[ItemGroups]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[ItemGroups] ADD [Item_Catalog_Type] TINYINT NOT NULL CONSTRAINT [DF_ItemGroups_ItemCatalogType] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[ItemGroupsMain]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[ItemGroupsMain]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[ItemGroupsMain] ADD [Item_Catalog_Type] TINYINT NOT NULL CONSTRAINT [DF_ItemGroupsMain_ItemCatalogType] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Items]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Items]', N'MasterCartonTotalPcs') IS NULL
    ALTER TABLE [dbo].[Items] ADD [MasterCartonTotalPcs] INT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Items]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Items]', N'TipCap') IS NULL
    ALTER TABLE [dbo].[Items] ADD [TipCap] VARCHAR(1000) NULL;
GO
IF OBJECT_ID(N'dbo.[Items]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Items]', N'Parts') IS NULL
    ALTER TABLE [dbo].[Items] ADD [Parts] BIT NULL CONSTRAINT [DF_Items_Parts] DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Items]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Items]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[Items] ADD [Item_Catalog_Type] TINYINT NOT NULL CONSTRAINT [DF_Items_ItemCatalogType] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Leaves]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Leaves]', N'HalfDayType') IS NULL
    ALTER TABLE [dbo].[Leaves] ADD [HalfDayType] TINYINT NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'EmpID') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [EmpID] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'GatePassType') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [GatePassType] INT NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'DeptID') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [DeptID] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'Approved_HOD') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [Approved_HOD] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'Approved') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [Approved] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'Approved_Finance') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [Approved_Finance] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'VendID') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [VendID] INT NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'VendNameManual') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [VendNameManual] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut]', N'VM_AccNo') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut] ADD [VM_AccNo] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[MiscEntries_GateOut_Details]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[MiscEntries_GateOut_Details]', N'Rate') IS NULL
    ALTER TABLE [dbo].[MiscEntries_GateOut_Details] ADD [Rate] REAL NULL;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Planning]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Planning]', N'SFStockQty') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Planning] ADD [SFStockQty] INT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Planning]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Planning]', N'RejectedStockQty') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Planning] ADD [RejectedStockQty] INT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Planning]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Planning]', N'RejectedSFQty') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Planning] ADD [RejectedSFQty] INT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Purchases]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Purchases]', N'Status') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [Status] VARCHAR(30) NOT NULL DEFAULT ('Active') WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Purchases]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Purchases]', N'OriginalPlannedQty') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [OriginalPlannedQty] INT NULL;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Purchases]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Purchases]', N'ShortClosedQty') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [ShortClosedQty] INT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Purchases]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Purchases]', N'ExceptionNotes') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [ExceptionNotes] NVARCHAR(500) NULL;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Purchases]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Purchases]', N'UpdatedAt') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [UpdatedAt] DATETIME2(7) NULL;
GO
IF OBJECT_ID(N'dbo.[PPC_Order_Item_Purchases]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[PPC_Order_Item_Purchases]', N'UpdatedBy') IS NULL
    ALTER TABLE [dbo].[PPC_Order_Item_Purchases] ADD [UpdatedBy] NVARCHAR(100) NULL;
GO
IF OBJECT_ID(N'dbo.[Processes]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Processes]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[Processes] ADD [Item_Catalog_Type] INT NOT NULL CONSTRAINT [DF_Processes_ItemCatalogType] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[ProcessGroups]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[ProcessGroups]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[ProcessGroups] ADD [Item_Catalog_Type] TINYINT NOT NULL CONSTRAINT [DF_ProcessGroups_ItemCatalogType] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[RawMaterialIssuance]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[RawMaterialIssuance]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[RawMaterialIssuance] ADD [Item_Catalog_Type] TINYINT NULL CONSTRAINT [DF_RawMaterialIssuance_ItemCatalogType] DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[RM]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[RM]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[RM] ADD [Item_Catalog_Type] TINYINT NOT NULL CONSTRAINT [DF_RM_ItemCatalogType] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[TaskItems]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[TaskItems]', N'LinkedCustCodes') IS NULL
    ALTER TABLE [dbo].[TaskItems] ADD [LinkedCustCodes] NVARCHAR(MAX) NULL;
GO
IF OBJECT_ID(N'dbo.[TaskItems]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[TaskItems]', N'LinkedOrders') IS NULL
    ALTER TABLE [dbo].[TaskItems] ADD [LinkedOrders] NVARCHAR(MAX) NULL;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'BudgetingMainLink') IS NULL
    ALTER TABLE [dbo].[Users] ADD [BudgetingMainLink] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'GateMainLink') IS NULL
    ALTER TABLE [dbo].[Users] ADD [GateMainLink] BIT NULL DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMGateDashboard') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMGateDashboard] BIT NOT NULL DEFAULT ((1)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMGateIn') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMGateIn] BIT NOT NULL DEFAULT ((1)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMGatePassTypes') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMGatePassTypes] BIT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMVisitors') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMVisitors] BIT NOT NULL DEFAULT ((1)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMUserRights') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMUserRights] BIT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMVehicleManagement') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMVehicleManagement] BIT NOT NULL DEFAULT ((1)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMMaterialInward') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMMaterialInward] BIT NOT NULL DEFAULT ((1)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AWMMaterialOutward') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AWMMaterialOutward] BIT NOT NULL DEFAULT ((1)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'GateLastLoginAt') IS NULL
    ALTER TABLE [dbo].[Users] ADD [GateLastLoginAt] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'GateLastLogoutAt') IS NULL
    ALTER TABLE [dbo].[Users] ADD [GateLastLogoutAt] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'GateLastSeenAt') IS NULL
    ALTER TABLE [dbo].[Users] ADD [GateLastSeenAt] DATETIME NULL;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'AllowOutsideAccess') IS NULL
    ALTER TABLE [dbo].[Users] ADD [AllowOutsideAccess] BIT NOT NULL DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'PartsMainLink') IS NULL
    ALTER TABLE [dbo].[Users] ADD [PartsMainLink] BIT NULL CONSTRAINT [DF_Users_PartsMainLink] DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'PartsProductionMainLink') IS NULL
    ALTER TABLE [dbo].[Users] ADD [PartsProductionMainLink] BIT NOT NULL CONSTRAINT [DF_Users_PartsProductionMainLink] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[Users]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[Users]', N'ExemptIdleTimeout') IS NULL
    ALTER TABLE [dbo].[Users] ADD [ExemptIdleTimeout] BIT NOT NULL CONSTRAINT [DF_Users_ExemptIdleTimeout] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[VenderPostedBills]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[VenderPostedBills]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[VenderPostedBills] ADD [Item_Catalog_Type] TINYINT NULL CONSTRAINT [DF_VenderPostedBills_ItemCatalogType] DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[VendIssdDetail]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[VendIssdDetail]', N'Parts_Main_ItemID') IS NULL
    ALTER TABLE [dbo].[VendIssdDetail] ADD [Parts_Main_ItemID] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[VendIssdDetail]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[VendIssdDetail]', N'Parts_Main_OrderNo') IS NULL
    ALTER TABLE [dbo].[VendIssdDetail] ADD [Parts_Main_OrderNo] VARCHAR(50) NULL;
GO
IF OBJECT_ID(N'dbo.[VendIssdDetail]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[VendIssdDetail]', N'Parts_PO') IS NULL
    ALTER TABLE [dbo].[VendIssdDetail] ADD [Parts_PO] BIT NOT NULL CONSTRAINT [DF_VendIssdDetail_PartsPO] DEFAULT ((0)) WITH VALUES;
GO
IF OBJECT_ID(N'dbo.[VendOrders]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[VendOrders]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[VendOrders] ADD [Item_Catalog_Type] TINYINT NULL CONSTRAINT [DF_VendOrders_ItemCatalogType] DEFAULT ((0));
GO
IF OBJECT_ID(N'dbo.[VendRcvd]', N'U') IS NOT NULL AND COL_LENGTH(N'dbo.[VendRcvd]', N'Item_Catalog_Type') IS NULL
    ALTER TABLE [dbo].[VendRcvd] ADD [Item_Catalog_Type] TINYINT NULL CONSTRAINT [DF_VendRcvd_ItemCatalogType] DEFAULT ((0));
GO

/* =========================================================================
   SECTION 3: COLUMN TYPE / WIDTH UPGRADES
   ========================================================================= */
IF EXISTS (SELECT 1 FROM sys.columns c JOIN sys.types t ON c.user_type_id = t.user_type_id WHERE c.object_id = OBJECT_ID(N'dbo.MiscEntries_GateOut_Details') AND c.name = N'Qty' AND t.name = N'int')
    ALTER TABLE [dbo].[MiscEntries_GateOut_Details] ALTER COLUMN [Qty] REAL NULL;
GO
IF EXISTS (SELECT 1 FROM sys.columns c JOIN sys.types t ON c.user_type_id = t.user_type_id WHERE c.object_id = OBJECT_ID(N'dbo.ProductionDeletionRequests') AND c.name = N'ItemName' AND t.name = N'nvarchar' AND c.max_length > 0 AND c.max_length < 2000)
    ALTER TABLE [dbo].[ProductionDeletionRequests] ALTER COLUMN [ItemName] NVARCHAR(1000) NULL;
GO
IF EXISTS (SELECT 1 FROM sys.columns c JOIN sys.types t ON c.user_type_id = t.user_type_id WHERE c.object_id = OBJECT_ID(N'dbo.ProductionDeletionRequests') AND c.name = N'MakerName' AND t.name = N'nvarchar' AND c.max_length > 0 AND c.max_length < 510)
    ALTER TABLE [dbo].[ProductionDeletionRequests] ALTER COLUMN [MakerName] NVARCHAR(255) NULL;
GO

/* =========================================================================
   SECTION 4: DROP OBSOLETE FOREIGN KEY
   ========================================================================= */
IF EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_Employees_ST_Sheet_Posting_Departments')
BEGIN
    ALTER TABLE [dbo].[Employees_ST_Sheet_Posting] DROP CONSTRAINT [FK_Employees_ST_Sheet_Posting_Departments];
    PRINT 'Dropped obsolete FK_Employees_ST_Sheet_Posting_Departments.';
END
GO

/* =========================================================================
   SECTION 5: MISSING INDEXES ON EXISTING TABLES (6)
   ========================================================================= */
IF OBJECT_ID(N'dbo.[AttendanceSheet]', N'U') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'dbo.[AttendanceSheet]') AND name = N'IX_AttendanceSheet_DT_EmpID')
    CREATE NONCLUSTERED INDEX [IX_AttendanceSheet_DT_EmpID] ON [dbo].[AttendanceSheet] ([DT] ASC, [EmpID] ASC) INCLUDE ([Attendance]);
GO
IF OBJECT_ID(N'dbo.[DispatchListDetail_Inners]', N'U') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'dbo.[DispatchListDetail_Inners]') AND name = N'IX_DispatchListDetail_Inners_RefID')
    CREATE NONCLUSTERED INDEX [IX_DispatchListDetail_Inners_RefID] ON [dbo].[DispatchListDetail_Inners] ([RefID] ASC) INCLUDE ([Qty], [InnerNo], [CartonNo]);
GO
IF OBJECT_ID(N'dbo.[DispatchListDetail_VRD]', N'U') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'dbo.[DispatchListDetail_VRD]') AND name = N'IX_DispatchListDetail_VRD_DLDC_RefID')
    CREATE NONCLUSTERED INDEX [IX_DispatchListDetail_VRD_DLDC_RefID] ON [dbo].[DispatchListDetail_VRD] ([DLDC_RefID] ASC) INCLUDE ([VRD_RefID], [Qty], [DLD_RefID]);
GO
IF OBJECT_ID(N'dbo.[DispatchListDetails_Adv]', N'U') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'dbo.[DispatchListDetails_Adv]') AND name = N'IX_DispatchListDetails_Adv_RefID')
    CREATE NONCLUSTERED INDEX [IX_DispatchListDetails_Adv_RefID] ON [dbo].[DispatchListDetails_Adv] ([RefID] ASC) INCLUDE ([ItemCode], [Qty], [ProcessID]);
GO
IF OBJECT_ID(N'dbo.[EmpTimes]', N'U') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'dbo.[EmpTimes]') AND name = N'IX_EmpTimes_DT_EmpID_Cover')
    CREATE NONCLUSTERED INDEX [IX_EmpTimes_DT_EmpID_Cover] ON [dbo].[EmpTimes] ([DT] ASC, [EmpID] ASC) INCLUDE ([PayableHrs], [OverTime]);
GO
IF OBJECT_ID(N'dbo.[vendRcvdDetail]', N'U') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID(N'dbo.[vendRcvdDetail]') AND name = N'IX_VendRcvdDetail_LotNo_ProcessID')
    CREATE NONCLUSTERED INDEX [IX_VendRcvdDetail_LotNo_ProcessID] ON [dbo].[vendRcvdDetail] ([LotNo] ASC, [ProcessID] ASC);
GO

/* =========================================================================
   SECTION 6A: FUNCTIONS (UDF / TVF) (15)
   ========================================================================= */
-- Object: dbo.[F_CustomInvoice_HSCodes] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[F_Parts_Stock_Adjusted] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER FUNCTION [dbo].[F_Parts_Stock_Adjusted](@PWOIP_RefID AS INT)
RETURNS REAL
AS
BEGIN
    DECLARE @Qty AS REAL;
    SET @Qty = 0;
    SELECT @Qty = SUM(ISNULL(Qty, 0)) FROM dbo.VP_P_P_Move_To_Production_Detail WHERE PWOIP_RefID = @PWOIP_RefID;
    RETURN ISNULL(@Qty, 0);
END
GO

-- Object: dbo.[F_Parts_StockQty] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- =============================================================================
-- SECTION 2.5: Parts Helper Functions & Prerequisite Views
-- =============================================================================
CREATE OR ALTER FUNCTION [dbo].[F_Parts_StockQty](@ItemID_Part AS VARCHAR(50))
RETURNS REAL
AS
BEGIN
    RETURN (SELECT ISNULL(NetQty, 0) AS InHand FROM dbo.VParts_Semi_Finish_Stock WHERE ItemID_Part = @ItemID_Part);
END
GO

-- Object: dbo.[fn_IsLotPendingDeletion] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[FSandwichLeaves_Frgz] (TF)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[FSundayOTHrs_BZeeshan] (IF)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[Get_FixedAssets_Adjustment] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[GetItem_Previous_Next_ProcessID_TblFn] (IF)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[GetNextAccno] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[GetNextVchrNo] (FN)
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

-- Object: dbo.[GetTransactionValue] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[Invoice_DispatchListNos_Fn] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[Lot_State_For_Inner_Labels_F] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[RunningLots] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VendReceived_Employees_F] (FN)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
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


/* =========================================================================
   SECTION 6B: VIEWS (116)
   ========================================================================= */
-- Object: dbo.[VAccounts] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VItems] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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
         ,0 AS Parts
         ,dbo.Items.MasterCartonTotalPcs,dbo.Items.TipCap, dbo.Items.Item_Catalog_Type 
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

-- Object: dbo.[VArticlewiseSales_Parts] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- =============================================================================
-- SECTION 3: Parts Views (CREATE OR ALTER)
-- =============================================================================
-- View: dbo.VArticlewiseSales_Parts
CREATE OR ALTER VIEW [dbo].[VArticlewiseSales_Parts]
AS
SELECT dbo.VItems.ItemID, dbo.VItems.ItemName, dbo.VItems.ItemSize, dbo.CustomInvoice.CustCode, dbo.CustomInvoice.Country, dbo.CustomInvoice.DT, dbo.CustomInvoice.CustomInvoice, dbo.FOrderItems.OrderNo, dbo.CustomInvoiceItems.Qty, dbo.CustomInvoiceItems.Price, dbo.VItems.ItemPic, dbo.VItems.ItemGroup, dbo.FOrderItems.Qty AS OrderQTY, 
         dbo.FCustomerOrders.DT AS OrderDT, dbo.CustomInvoiceItems.CustomPrice, dbo.VItems.Parts
FROM  dbo.CustomInvoiceItems INNER JOIN
         dbo.FProformaOrders ON dbo.CustomInvoiceItems.RefID = dbo.FProformaOrders.EntryID INNER JOIN
         dbo.FOrderItems ON dbo.FProformaOrders.OrderEntryID = dbo.FOrderItems.ID INNER JOIN
         dbo.CustomInvoice ON dbo.CustomInvoiceItems.CustomInvoice = dbo.CustomInvoice.CustomInvoice INNER JOIN
         dbo.FCustomerOrders ON dbo.FOrderItems.OrderNo = dbo.FCustomerOrders.OrderNo INNER JOIN
         dbo.Items_Parts ON dbo.FOrderItems.CompItemCode = dbo.Items_Parts.ItemID INNER JOIN
         dbo.VItems ON dbo.Items_Parts.ItemID_Part = dbo.VItems.ItemID
GO

-- Object: dbo.[VChqLedger] (V)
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

-- Object: dbo.[VVendIssdDetail_ForRunningLots] (V)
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

-- Object: dbo.[VVendRcvdDetail_Simple] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VClosedLots_Simple_Main] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VCustomInvoiceDetail_From_PList_Total] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW dbo.VCustomInvoiceDetail_From_PList_Total
AS
SELECT     CustomInvoice, OrderNo, CompItemID, SUM(Qty) AS TotalQty
FROM        dbo.VCustomInvoiceDetail_From_PList
GROUP BY CustomInvoice, OrderNo, CompItemID
GO

-- Object: dbo.[VCustomPList_Itemwise] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VCustomPList_Itemwise]
AS
SELECT     TOP (100) PERCENT MIN(CartonFrom) AS FromCartonNo, MAX(CartonTo) AS ToCartonNo, CustomInvoice, OrderItemID, SUM(Qty) AS Expr1, COUNT(*) AS Tots
FROM        dbo.CustomPList
--WHERE     (CustomInvoice = '2322311')
GROUP BY CustomInvoice, OrderItemID
ORDER BY FromCartonNo
GO

-- Object: dbo.[VDispatchList] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VDispatchList]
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

-- Object: dbo.[VDispatchListDetail_Adv] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO


CREATE OR ALTER VIEW [dbo].[VDispatchListDetail_Adv]
AS
SELECT dbo.vendRcvdDetail.OrderNo, dbo.vendRcvdDetail.LotNo, dbo.DispatchListDetail_Inners.InnerNo, dbo.vendRcvdDetail.ItemCode
, dbo.DispatchListDetail_VRD.Qty, dbo.DispatchListDetail_Inners.CartonNo, dbo.Items.GroupID, dbo.DispatchListDetails_Adv.RefID
FROM  dbo.vendRcvdDetail INNER JOIN
         dbo.DispatchListDetail_VRD ON dbo.vendRcvdDetail.EntryID = dbo.DispatchListDetail_VRD.VRD_RefID INNER JOIN
         dbo.DispatchListDetail_Inners ON dbo.DispatchListDetail_VRD.DLDC_RefID = dbo.DispatchListDetail_Inners.EntryID INNER JOIN
         dbo.Items ON dbo.vendRcvdDetail.ItemCode = dbo.Items.ItemID INNER JOIN
         dbo.DispatchListDetails_Adv ON dbo.DispatchListDetail_Inners.RefID = dbo.DispatchListDetails_Adv.EntryID
GO

-- Object: dbo.[VEmpOTHrs_New] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VEmpTimes2] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VEmpTimes2]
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

-- Object: dbo.[VEmpProductivityReport_Production_New] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VVenders] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVenders]
AS
SELECT        dbo.Venders.VendID, dbo.Venders.AccNo, dbo.Venders.Phone1, dbo.Venders.Phone2, dbo.Venders.Phone3, dbo.Venders.Fax1, dbo.Venders.Fax2, dbo.Venders.Address, dbo.Venders.ContactPerson, dbo.Venders.CPhone, 
                         dbo.Venders.CEmail, dbo.Venders.Mobile, dbo.Venders.ImportVender, dbo.Venders.MakerNo, dbo.Venders.BankAccNo, dbo.Venders.ProcessID, dbo.Venders.VenderNameUrdu, dbo.Venders.VenderDescription, 
                         dbo.Venders.VenderPic, dbo.Venders.VenderSig, dbo.Accounts.Balance, dbo.Accounts.openbal, dbo.Accounts.opendate, dbo.Accounts.AccTitle, dbo.Accounts.Active, dbo.Venders.MakerNo AS MKNo, dbo.Accounts.SubAccOf
FROM            dbo.Venders INNER JOIN
                         dbo.Accounts ON dbo.Venders.AccNo = dbo.Accounts.AccNo
GO

-- Object: dbo.[VMaterialLocationWiseStatus] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VMaterialLocationWiseStatus]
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

-- Object: dbo.[VRM] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VRunningLots_Simple_Main] (V)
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

-- Object: dbo.[VRunningLots_Simple] (V)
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

-- Object: dbo.[VFCustomerCatalog_Ex] (V)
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

-- Object: dbo.[VFCustomers] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VFCustomers]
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

-- Object: dbo.[VVendIssdDetailWithValueWORcving] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVendIssdDetailWithValueWORcving]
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

-- Object: dbo.[VFOrderItem_Issuance_Receiving_Status] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

    CREATE OR ALTER VIEW [dbo].[VFOrderItem_Issuance_Receiving_Status]
    AS
    SELECT MainRecieptID, OrderNo, ItemCode, RcvProcessID, SUM(IssQty) AS IssQty, SUM(RcvdQty) AS RcvdQty
    FROM dbo.VVendIssdDetailWithValueWORcving
    WHERE (RcvProcessID = 260) AND VVendIssdDetailWithValueWORcving.VendID = 1505
    GROUP BY MainRecieptID, OrderNo, ItemCode, RcvProcessID
GO

-- Object: dbo.[VFOrderItems_Lots] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VFOrderItems_Lots]
AS
SELECT        CustCode, Country, OrderNo, InternalRefNo, CompItemCode, DeliveryDT, Qty, ShippedQty, DeliveryStatus, ItemName, ID, DT, ItemCode, Description, Packaging, OrderDeliveryDT, Quality, ItemQuality, GroupID, Remarks, SortNo, 
                         Price, Item_Finishing_Type, dbo.RunningLots(OrderNo, CompItemCode) AS Lot_Processes
FROM            dbo.VFOrderItems
GO

-- Object: dbo.[VFOrderItems_Parts_PO_Status] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VFOrderItems_Parts_PO_Status
CREATE OR ALTER VIEW [dbo].[VFOrderItems_Parts_PO_Status]
AS
SELECT dbo.FOrderItems.OrderNo, dbo.FOrderItems.CompItemCode, dbo.Items_Parts.ItemID_Part, dbo.FOrderItems.Qty * dbo.Items_Parts.Qty AS Parts_Required_Qty
		,ISNULL(TPartsPO.Parts_PO_Qty, 0) AS Parts_PO_Qty, (dbo.FOrderItems.Qty * dbo.Items_Parts.Qty) - ISNULL(TPartsPO.Parts_PO_Qty, 0) AS Parts_Balance_Qty
		,ISNULL(TParentPO.TotalPOQty,0) AS TotalPOQty,dbo.Items_Parts.Qty AS Part_Qty
FROM  dbo.FOrderItems INNER JOIN
         dbo.Items_Parts ON dbo.FOrderItems.CompItemCode = dbo.Items_Parts.ItemID LEFT OUTER JOIN
             (SELECT Parts_Main_OrderNo, Parts_Main_ItemID, ItemCode, SUM(IssQty) AS Parts_PO_Qty
            FROM  dbo.VendIssdDetail
            WHERE (Parts_PO = 1)
            GROUP BY Parts_Main_OrderNo, Parts_Main_ItemID, ItemCode) AS TPartsPO ON dbo.FOrderItems.OrderNo = TPartsPO.Parts_Main_OrderNo 
			AND dbo.FOrderItems.CompItemCode = TPartsPO.Parts_Main_ItemID AND dbo.Items_Parts.ItemID_Part = TPartsPO.ItemCode
			LEFT OUTER JOIN (SELECT OrderNo,ItemCode,SUM(IssQty) AS TotalPOQty FROM VendIssdDetail INNER JOIN VendIssued ON VendIssued.EntryID=VendIssdDetail.RefID
								WHERE VendIssued.VendID=1505 AND VendIssued.ProcessID=260 GROUP BY OrderNo,ItemCode) TParentPO ON dbo.FOrderItems.OrderNo=TParentPO.OrderNo 
								AND dbo.FOrderItems.CompItemCode=TParentPO.ItemCode
GO

-- Object: dbo.[VFOrderItems_PTC] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VFOrderList] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VParts_Main_Items] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Main_Items
CREATE OR ALTER VIEW [dbo].[VParts_Main_Items]
AS
SELECT        T1.EntryID, T1.Qty, T1.UserName, T1.MachineName, T1.DTEntry, T1.ItemID,T1.DT, T2.PWO_RefID, T3.CustCode, T3.OrderNo, dbo.VItems.ItemName, dbo.VItems.ItemGroup, dbo.VItems.Category
				,TAdj.Qty_Closed,TAdj.Qty_Stock,T1.Opening,ISNULL(Qty,0)-(ISNULL(Qty_Closed,0)+ISNULL(Qty_Stock,0)) AS BalanceQty,
				ISNULL(T4.OrderQty,0) AS OrderQty
FROM            dbo.Parts_Main_Items AS T1 LEFT JOIN
                         dbo.Parts_Work_Order_Items AS T2 ON T1.PWOI_RefID = T2.EntryID LEFT JOIN
                         dbo.Parts_Work_Order AS T3 ON T2.PWO_RefID = T3.EntryID INNER JOIN
                         dbo.VItems ON T1.ItemID = dbo.VItems.ItemID 
						 LEFT OUTER JOIN (SELECT P_M_I_RefID,SUM(Qty_Closed) AS Qty_Closed,SUM(Qty_Stock) AS Qty_Stock FROM Parts_Main_Items_Adjustment 
						 GROUP BY P_M_I_RefID) TAdj ON T1.EntryID=TAdj.P_M_I_RefID
						 LEFT OUTER JOIN 
						 (SELECT OrderNo,ItemID_Main,Parts_Work_Order_Items.PWO_RefID,Parts_Work_Order_Items.EntryID,SUM(Production_Qty) AS OrderQty from Parts_Work_Order_Items INNER JOIN 
						 Parts_Work_Order ON Parts_Work_Order_Items.PWO_RefID=Parts_Work_Order.EntryID
						 GROUP BY OrderNo,ItemID_Main,Parts_Work_Order_Items.PWO_RefID,Parts_Work_Order_Items.EntryID) T4 ON 
						 T3.Orderno=T4.OrderNo AND T2.ItemID_Main=T4.ItemID_Main
						 AND 
						 T2.PWO_RefID=T4.PWO_RefID AND T2.EntryID=T4.EntryID
GO

-- Object: dbo.[VParts_Work_Order_Items] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Work_Order_Items
CREATE OR ALTER VIEW [dbo].[VParts_Work_Order_Items]
AS
SELECT      T1.CustCode, T1.OrderNo, T1.DT, T1.DT_Promise, T2.EntryID, T2.PWO_RefID, T2.FOI_RefID, T2.Production_Qty, dbo.VItems.ItemID, dbo.VItems.ItemName, dbo.VItems.GroupID
			,dbo.VItems.CatID, dbo.VItems.ItemGroup
			,dbo.VItems.Category, dbo.VItems.Item_Catalog_Type, dbo.FCustomerOrders.InternalRefNo
			,ISNULL(TAdj.TotalAdj,0) AS TotalAdj,ISNULL(TFinishOpen.TotalQty,0) AS TotalQty_Finish
			,ISNULL(TAssembled.Assembled_Qty,0) AS Assembled_Qty
			,ISNULL(T2.Production_Qty,0)- ISNULL(TAdj.TotalAdj,0) AS Balance,
			CASE WHEN 
				ISNULL(T2.Production_Qty,0)-ISNULL(TAdj.TotalAdj,0)-ISNULL(TAssembled.Assembled_Qty,0)<=0 THEN
				'Closed'
			ELSE
				'Open'
			END AS WOI_Status,
			ISNULL(TMainProduction.IssQty,0) AS IssQty,ISNULL(TMainProduction.RcvdQty,0) AS RcvdQty,
			VItems.ItemID as MainItemID 
			
FROM        dbo.Parts_Work_Order AS T1 INNER JOIN
            dbo.Parts_Work_Order_Items AS T2 ON T1.EntryID = T2.PWO_RefID LEFT OUTER JOIN
            dbo.FOrderItems ON T2.FOI_RefID = dbo.FOrderItems.ID INNER JOIN
            dbo.FCustomerOrders ON T1.OrderNo = dbo.FCustomerOrders.OrderNo INNER JOIN
            dbo.VItems ON T2.ItemID_Main = dbo.VItems.ItemID
			LEFT OUTER JOIN 
			(SELECT PWOI_RefID,SUM(P_M_I_W_O_I_Adjustment_Detail.Qty) AS TotalAdj FROM P_M_I_W_O_I_Adjustment INNER JOIN 
			P_M_I_W_O_I_Adjustment_Detail 
			ON P_M_I_W_O_I_Adjustment.EntryID=P_M_I_W_O_I_Adjustment_Detail.PMIWOIA_RefID GROUP BY PWOI_RefID) TAdj ON 
			T2.EntryID=TAdj.PWOI_RefID

			LEFT OUTER JOIN 
			(SELECT ItemID,SUM(Qty) AS TotalQty FROM VParts_Main_Items WHERE Opening=1 GROUP BY ItemID) TFinishOpen ON 
			T2.ItemID_Main=TFinishOpen.ItemID

			LEFT JOIN (SELECT Parts_Main_Items.PWOI_RefID,SUM(Parts_Main_Items.Qty) AS Assembled_Qty 
			FROM Parts_Main_Items WHERE Opening=0 GROUP BY Parts_Main_Items.PWOI_RefID) TAssembled ON T2.EntryID=TAssembled.PWOI_RefID
			
			LEFT JOIN (SELECT OrderNo,ItemCode,SUM(IssQty) AS IssQty,SUM(RcvdQty) AS RcvdQty
			FROM VFOrderItem_Issuance_Receiving_Status GROUP BY OrderNo,ItemCode) TMainProduction 
			ON T1.OrderNo=TMainProduction.OrderNo
			AND VItems.ItemID=TMainProduction.ItemCode
GO

-- Object: dbo.[VFOrderList_Parts] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VFOrderList_Parts
CREATE OR ALTER VIEW [dbo].[VFOrderList_Parts]
AS
SELECT dbo.FCustomerOrders.OrderNo, dbo.FCustomerOrders.DT, dbo.FCustomerOrders.CustCode, dbo.FCustomerOrders.Country, dbo.F_OrderAmt(dbo.FCustomerOrders.OrderNo, 0) AS OrderAmt, dbo.ForeignCustomers.Curr, dbo.VFOrderTotalQty.TotalInvQty, dbo.VFOrderTotalQty.TotalOrderQty, dbo.FCustomerOrders.DeliveryDT, dbo.FCustomerOrders.CompanyRefID, 
         dbo.Companies.CompanyName, dbo.VUnshippedOrderList.OrderNo AS UnshippedOrderNo, TotalShipped.TotalShippedQty, dbo.VCurrencyExchangeRates.ExchRate, dbo.FCustomerOrders.InternalRefNo, ROUND(dbo.VFOrderTotalQty.TotalWeight, 2) AS TotalWeight, TotalShipped.TotalShippedAmt, ISNULL(dbo.FCustomerFinalOrders.Cancelled, 0) AS Cancelled, 
         TotalQuantities.TotalArticles, dbo.FCustomerFinalOrders.Remarks, TotalShipped.ShippedItemCount, TotalShipped.ShippedItemQty, TotalShipped.PartiallyShippedItemCount, TotalShipped.PartiallyShippedItemQty, TotalShipped.TotalBalanceQty, dbo.FCustomerOrders.OrderType, T1.TotalPlannedQty, dbo.FCustomerOrders.OrderPlanApproved, 
         ISNULL(dbo.FCustomerOrders.OrderPriority, 0) AS OrderPriority, ISNULL(TParts_Total.Parts_Total_Qty, 0) AS Parts_Total_Qty, ISNULL(TPartsPO.Parts_PO_Qty, 0) AS Parts_PO_Qty,
		 ISNULL(TItems.TotalItems,0) AS TotalItems,ISNULL(TClosed.TotalClosed,0) AS TotalClosed,
		 CASE WHEN ISNULL(TItems.TotalItems,0)-ISNULL(TClosed.TotalClosed,0)=0 THEN	
			'Closed'
		 ELSE
			'Open'
		 END  AS OrderItemStatus
FROM  dbo.FCustomerOrders INNER JOIN
         dbo.ForeignCustomers ON dbo.FCustomerOrders.CustCode = dbo.ForeignCustomers.CustCode AND dbo.FCustomerOrders.Country = dbo.ForeignCustomers.Country INNER JOIN
         dbo.VFOrderTotalQty ON dbo.FCustomerOrders.OrderNo = dbo.VFOrderTotalQty.OrderNo INNER JOIN
         dbo.Companies ON dbo.FCustomerOrders.CompanyRefID = dbo.Companies.EntryID LEFT OUTER JOIN
         dbo.VUnshippedOrderList ON dbo.FCustomerOrders.OrderNo = dbo.VUnshippedOrderList.OrderNo INNER JOIN
             (SELECT OrderNo, SUM(Qty) AS TotalOrderQty, COUNT(*) AS TotalArticles
            FROM  dbo.FOrderItems
            GROUP BY OrderNo) AS TotalQuantities ON dbo.FCustomerOrders.OrderNo = TotalQuantities.OrderNo LEFT OUTER JOIN
         dbo.FCustomerFinalOrders ON dbo.FCustomerOrders.OrderNo = dbo.FCustomerFinalOrders.OrderNo LEFT OUTER JOIN
             (SELECT OrderNo, SUM(ShippedQty) AS TotalShippedQty, SUM(ShippedQty * Price) AS TotalShippedAmt, SUM(CASE WHEN ShippedQty >= Qty THEN 1 ELSE 0 END) AS ShippedItemCount, SUM(CASE WHEN ShippedQty >= Qty THEN ShippedQty ELSE 0 END) AS ShippedItemQty, SUM(CASE WHEN ShippedQty > 0 AND ShippedQty < Qty THEN 1 ELSE 0 END) 
                     AS PartiallyShippedItemCount, SUM(CASE WHEN ShippedQty > 0 AND ShippedQty < Qty THEN ShippedQty ELSE 0 END) AS PartiallyShippedItemQty, SUM(CASE WHEN ShippedQty >= Qty THEN 0 ELSE Qty - ShippedQty END) AS TotalBalanceQty
            FROM  dbo.VFOrderItemswithShippedQty
            WHERE (CompItemCode IN
                         (SELECT ItemID
                        FROM  dbo.Items))
            GROUP BY OrderNo) AS TotalShipped ON dbo.FCustomerOrders.OrderNo = TotalShipped.OrderNo LEFT OUTER JOIN
         dbo.VCurrencyExchangeRates ON dbo.ForeignCustomers.Curr = dbo.VCurrencyExchangeRates.Currency LEFT OUTER JOIN
             (SELECT OrderNo, SUM(Qty) AS TotalPlannedQty
            FROM  dbo.OrderPlanningDetails
            GROUP BY OrderNo) AS T1 ON dbo.FCustomerOrders.OrderNo = T1.OrderNo LEFT OUTER JOIN
             (SELECT FOrderItems_1.OrderNo, SUM(FOrderItems_1.Qty * dbo.Items_Parts.Qty) AS Parts_Total_Qty
            FROM  dbo.FOrderItems AS FOrderItems_1 INNER JOIN
                     dbo.Items_Parts ON FOrderItems_1.CompItemCode = dbo.Items_Parts.ItemID
            GROUP BY FOrderItems_1.OrderNo) AS TParts_Total ON dbo.FCustomerOrders.OrderNo = TParts_Total.OrderNo LEFT OUTER JOIN
             (SELECT Parts_Main_OrderNo, SUM(IssQty) AS Parts_PO_Qty
            FROM  dbo.VendIssdDetail
            WHERE (Parts_PO = 1)
            GROUP BY Parts_Main_OrderNo) AS TPartsPO ON dbo.FCustomerOrders.OrderNo = TPartsPO.Parts_Main_OrderNo

			LEFT OUTER JOIN 
			(SELECT OrderNo,COUNT(*) TotalItems FROM VParts_Work_Order_Items GROUP BY OrderNo) TItems ON FCustomerOrders.OrderNo=TItems.OrderNo
			LEFT OUTER JOIN 
			(SELECT OrderNo,COUNT(*) TotalClosed FROM VParts_Work_Order_Items WHERE WOI_Status='Closed' GROUP BY OrderNo) TClosed ON FCustomerOrders.OrderNo=TClosed.OrderNo
GO

-- Object: dbo.[VFProformaList] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VFProformaList]
AS
SELECT     dbo.ForeignCustomers.Curr, dbo.FPInvoice.PInvoice, dbo.FPInvoice.DT, dbo.ForeignCustomers.CustCode, dbo.ForeignCustomers.Country, 
                      dbo.F_ProformaAmt(dbo.FPInvoice.PInvoice) AS ProformaAmt, dbo.ForeignCustomers.Name, dbo.FPInvoice.CompanyRefID, dbo.Companies.CompanyName, 
                      dbo.F_ProformaOrders(dbo.FPInvoice.PInvoice) AS Orders, TabOCs.ChargesAmt, dbo.F_ProformaInternalOrders(dbo.FPInvoice.PInvoice) AS InternalOrders, 
                      dbo.FPInvoice.AdvanceDescription, dbo.FPInvoice.AdvanceAmount
                      ,dbo.FPInvoice.DiscountAmount,dbo.FPInvoice.Insurance_Freight_Amount,dbo.FPInvoice.Insurance_Freight_Amount_II,dbo.FPInvoice.DiscountPer
FROM         dbo.FPInvoice INNER JOIN
                      dbo.ForeignCustomers ON dbo.FPInvoice.CustCode = dbo.ForeignCustomers.CustCode AND dbo.FPInvoice.Country = dbo.ForeignCustomers.Country INNER JOIN
                      dbo.Companies ON dbo.FPInvoice.CompanyRefID = dbo.Companies.EntryID LEFT OUTER JOIN
                          (SELECT     PInvoice, SUM(ChargesAmt) AS ChargesAmt
                             FROM         FPInvoiceOtherCharges
                             GROUP BY PInvoice) TabOCs ON dbo.FPInvoice.PInvoice = TabOCs.PInvoice
GO

-- Object: dbo.[VGatePass_Return_Details] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VGatePass_Return_Details]
AS
SELECT     dbo.GatePass_Return_Details.EntryID, dbo.GatePass_Return_Details.MEGO_RefID, dbo.GatePass_Return_Details.Detail, 
                      dbo.GatePass_Return_Details.Unit, dbo.GatePass_Return_Details.Packing, dbo.GatePass_Return_Details.Qty, ISNULL(T1.QtyRcvd, 0) 
                      AS TotalQtyRcvd
FROM         dbo.GatePass_Return_Details LEFT OUTER JOIN
                          (SELECT     ME_GO_D_RefID, SUM(QtyRcvd) AS QtyRcvd
                             FROM         dbo.GatePass_Return_Receiving_Detail
                             GROUP BY ME_GO_D_RefID) AS T1 ON dbo.GatePass_Return_Details.EntryID = T1.ME_GO_D_RefID
GO

-- Object: dbo.[VMakers] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VVendersAndMakers] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VGatePass_Return] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VGateRcvdByPO] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW dbo.VGateRcvdByPO
AS
SELECT PORefNo, WORef, MaterialID, SUM(ISNULL(QtyRcvd, 0) - ISNULL(QtyReturned, 0)) AS TotalGateRcvd
FROM dbo.VendRcvdDetailPO
WHERE (ISNULL(Checked, 0) = 0)
GROUP BY PORefNo, WORef, MaterialID;
GO

-- Object: dbo.[VGateRcvdByWO] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW dbo.VGateRcvdByWO
AS
SELECT WORef, MaterialID, SUM(ISNULL(QtyRcvd, 0) - ISNULL(QtyReturned, 0)) AS TotalGateRcvd
FROM dbo.VendRcvdDetailPO
WHERE (ISNULL(Checked, 0) = 0)
GROUP BY WORef, MaterialID;
GO

-- Object: dbo.[VHubSupervisors] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VRunningLots] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO


CREATE OR ALTER VIEW [dbo].[VRunningLots]
AS
SELECT     TOP (100) PERCENT T1.ItemCode, T1.LotNo, T1.OrderNo, T1.Description, T1.Qty, T1.ProcessID, T1.VendID, T1.ReWorkLot, T1.DT, 
                      dbo.VLotWithFirstProcessOfIssuance.Description AS ProcessFrom, dbo.VLotWithR2InDate.DT AS R2InDT, 
                      dbo.StockOrderOpening_Issuance.EntryID AS SOO_ISS_EntryID, dbo.VItemPolishingProcessSNo.PolishingItemSNo, dbo.ItemProcesses.SNO
FROM         (SELECT     ItemCode, LotNo, OrderNo, Description, IssQty - RcvdQty AS Qty, ProcessID, VendID, ReWorkLot, DT
                        FROM         dbo.VVendIssdDetail
                        WHERE     (LotNo <> '0') AND (IssQty - RcvdQty > 0) AND (EntryID NOT IN
                                                  (SELECT     Issue_RefID
                                                     FROM         dbo.VendRcvdDetail))
                        UNION
                        SELECT     ItemCode, LotNo, OrderNo, Description, RcvdQty - IssQty - ISNULL(Wastage, 0) - ISNULL(ReWorkQty, 0) AS Qty, ProcessID, VendID, ReWorkLot, DT
                        FROM         dbo.VVendRcvdDetail_Simple
                        WHERE     (LotNo <> '0') AND (RcvdQty - IssQty - ISNULL(Wastage, 0) - ISNULL(ReWorkQty, 0) > 0) AND (EntryID NOT IN
                                                  (SELECT     Rcvd_RefID
                                                     FROM         dbo.VendIssdDetail
                                                     WHERE     (Rcvd_RefID IS NOT NULL))) AND (ISNULL(Opening_RefID, 0) = 0)) AS T1 LEFT OUTER JOIN
                      dbo.VLotWithR2InDate ON T1.LotNo = dbo.VLotWithR2InDate.LotNo LEFT OUTER JOIN
                      dbo.VLotWithFirstProcessOfIssuance ON T1.LotNo = dbo.VLotWithFirstProcessOfIssuance.LotNo LEFT OUTER JOIN
                      dbo.StockOrderOpening_Issuance ON dbo.VLotWithFirstProcessOfIssuance.EntryID = dbo.StockOrderOpening_Issuance.VID_RefID LEFT OUTER JOIN
                      dbo.VItemPolishingProcessSNo ON T1.ItemCode = dbo.VItemPolishingProcessSNo.ItemCode LEFT OUTER JOIN
                      dbo.ItemProcesses ON T1.ItemCode = dbo.ItemProcesses.ItemID AND dbo.ItemProcesses.ProcessID = T1.ProcessID
WHERE NOT EXISTS (
    SELECT 1
    FROM dbo.Lots_Closed lc
    WHERE lc.LotNo = T1.LotNo
)
ORDER BY T1.ProcessID
GO

-- Object: dbo.[VItem_RunningLots] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW dbo.VItem_RunningLots
AS
SELECT     ItemCode, COUNT(*) AS RunningLots, SUM(Qty) AS Qty
FROM        dbo.VRunningLots
GROUP BY ItemCode
GO

-- Object: dbo.[VItemOpenPOs] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VItemOpenPOs]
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
    dbo.VendIssdDetail.Rate
FROM dbo.VendIssued
LEFT JOIN VMasterPOReturnToOriginatorWastage
    ON VendIssued.MasterPONo = VMasterPOReturnToOriginatorWastage.MasterPONo
   AND VendIssued.ItemID = VMasterPOReturnToOriginatorWastage.ItemCode
INNER JOIN dbo.VendIssdDetail
    ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID
INNER JOIN dbo.VendIssdDetail_ReturnDTs
    ON dbo.VendIssdDetail.EntryID = dbo.VendIssdDetail_ReturnDTs.VIS_RefID
INNER JOIN dbo.Makers
    ON dbo.VendIssued.VendID = dbo.Makers.VendID
WHERE dbo.VendIssued.Closed = 0
  AND dbo.VendIssdDetail.LotNo = '0'
  AND (dbo.VendIssdDetail_ReturnDTs.IssQty + ISNULL(VMasterPOReturnToOriginatorWastage.Wastage, 0) - dbo.VendIssdDetail_ReturnDTs.RcvQty) > 0
GO

-- Object: dbo.[VItemOpenPOs_itemwise] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VItemOpenPOs_itemwise]
AS
SELECT ItemCode,SUM(Qty) AS OpenPOQty FROM VItemOpenPOs GROUP BY ItemCode
GO

-- Object: dbo.[VItems_Parts] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VItems_Parts]
AS
SELECT dbo.Items_Parts.EntryID, dbo.Items_Parts.ItemID, dbo.Items_Parts.ItemID_Part, dbo.Items_Parts.Qty, dbo.Items_Parts.ProcessID, dbo.Items.ItemName, T1.ItemName AS ItemName_Part, dbo.Processes.Description
FROM  dbo.Items_Parts INNER JOIN
         dbo.Items ON dbo.Items.ItemID = dbo.Items_Parts.ItemID INNER JOIN
         dbo.Items AS T1 ON dbo.Items_Parts.ItemID_Part = T1.ItemID INNER JOIN
         dbo.Processes ON dbo.Items_Parts.ProcessID = dbo.Processes.ProcessID
GO

-- Object: dbo.[VItems_Parts_Details] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VItems_Parts_Details
CREATE OR ALTER VIEW [dbo].[VItems_Parts_Details]
AS
SELECT        dbo.Items_Parts_Details.EntryID, dbo.Items_Parts_Details.ItemID, dbo.Items_Parts_Details.Part_Type, 
			dbo.Items_Parts_Details.ItemID_Part, dbo.Items_Parts_Details.PVG_RefID, dbo.Items_Parts_Details.Qty, VItems_1.CatID, 
            VItems_1.ItemName, VItems_1.ItemSize, VItems_1.InActive, VItems_1.ItemGroup, VItems_1.Category, VItems_1.Item_Catalog_Type, 
            dbo.PartsVariableGroups.GroupName, dbo.VItems.ItemName AS ItemName_Part,
            ISNULL(VItems_2.ItemGroup,VItems.ItemGroup) as PartGroup,ISNULL(VItems_2.MainGroupName,VItems.MainGroupName) AS AdditioanlGroup
            ,VItems.InActive As InactivePart,ISNULL(T1.UsedInItems,0) AS UsedInItems
                         
FROM            dbo.Items_Parts_Details INNER JOIN
                         dbo.VItems ON dbo.Items_Parts_Details.ItemID_Part = dbo.VItems.ItemID LEFT OUTER JOIN
                         dbo.PartsVariableGroups ON dbo.Items_Parts_Details.PVG_RefID = dbo.PartsVariableGroups.EntryID LEFT OUTER JOIN
                         dbo.VItems AS VItems_1 ON dbo.Items_Parts_Details.ItemID = VItems_1.ItemID
				LEFT OUTER JOIN 
				(SELECT PVG_RefID,ItemID FROM PartsVariableGroups_Items 
				WHERE EntryID IN (SELECT MAX(EntryID) FROM PartsVariableGroups_Items GROUP BY PVG_RefID)) TPVG ON PartsVariableGroups.EntryID=TPVG.PVG_RefID
				LEFT OUTER JOIN 
				dbo.VItems AS VItems_2 ON TPVG.ItemID = VItems_2.ItemID
				LEFT OUTER JOIN
				(SELECT ItemID_Part,COUNT(*) AS UsedInItems FROM Items_Parts_Details GROUP BY ItemID_Part) T1 ON 
				Items_Parts_Details.ItemID_Part=T1.ItemID_Part
GO

-- Object: dbo.[VVendRcvdDetail] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVendRcvdDetail]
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

-- Object: dbo.[VItems_StockReport] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VItems_StockReport]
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

-- Object: dbo.[VItems_StockReport_New] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VItemsRMComp] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VItemsRMComp]
AS
SELECT        dbo.ItemsRMComp.EntryID, dbo.ItemsRMComp.ItemID, dbo.ItemsRMComp.RMID, dbo.ItemsRMComp.Qty, dbo.ItemsRMComp.ProcessID, dbo.VRM.RMName AS Description, dbo.Processes.Description AS ProcDesc, 
                         dbo.VRM.Description AS GroupDescription, dbo.Items.ItemName, dbo.VRM.RMID1, dbo.VRM.GroupID, dbo.VRM.QtyInStock,dbo.ItemsRMComp.Functional_Status
                         ,VRM.GroupName,VRM.Unit,VRM.InActive
FROM            dbo.ItemsRMComp INNER JOIN
                         dbo.VRM ON dbo.ItemsRMComp.RMID = dbo.VRM.RMID INNER JOIN
                         dbo.Items ON dbo.ItemsRMComp.ItemID = dbo.Items.ItemID LEFT OUTER JOIN
                         dbo.Processes ON dbo.ItemsRMComp.ProcessID = dbo.Processes.ProcessID
GO

-- Object: dbo.[VItemsRMCompWithLocationWiseStatus] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VItemsWithLotWiseStock] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VItemsWithLotWiseStock]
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

-- Object: dbo.[VRcvitemsSimpleDetail_Placement] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VRcvitemsSimpleDetail_Placement]
AS
SELECT        dbo.RcvItemsSimpleDetail.ItemID, dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID, dbo.RcvItemsSimpleDetail_Placement.RcvdQty, dbo.RcvItemsSimpleDetail_Placement.IssdQty, 
                         dbo.RcvItemsSimpleDetail_Placement.EntryID, dbo.RcvItemsSimpleDetail_Placement.RISD_RefID, dbo.RcvItemsSimpleDetail_Placement.Remarks, dbo.RcvItemsSimpleDetail.Sample_Type, 
                         dbo.RcvItemsSimple.CustCode, dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, dbo.RcvItemsSimpleDetail.TTRFLD_RefID
FROM            dbo.RcvItemsSimpleDetail INNER JOIN
                         dbo.RcvItemsSimpleDetail_Placement ON dbo.RcvItemsSimpleDetail.EntryID = dbo.RcvItemsSimpleDetail_Placement.RISD_RefID INNER JOIN
                         dbo.RcvItemsSimple ON dbo.RcvItemsSimpleDetail.RcvNo = dbo.RcvItemsSimple.RcvNo LEFT OUTER JOIN
         dbo.VStoreShelfs ON dbo.RcvItemsSimpleDetail_Placement.Shelf_RefID = dbo.VStoreShelfs.EntryID
GO

-- Object: dbo.[VItemsWithShelfWiseStock_Old] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VLedger] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VLedger_Original] (V)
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

-- Object: dbo.[VLot_With_ForgeBatchNo] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VLot_With_TrayNo] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VLot_With_TrayNo]
AS
SELECT dbo.vendRcvdDetail.LotNo, dbo.VendRcvdDetail_QC_Report.TrayNo
FROM  dbo.VendRcvdDetail_QC_Report INNER JOIN
         dbo.vendRcvdDetail ON dbo.VendRcvdDetail_QC_Report.VRD_RefID = dbo.vendRcvdDetail.EntryID
GO

-- Object: dbo.[VLots_With_SOADetails] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VMakerAdvancesLedger] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VMakerAdvancesLedger]
AS
SELECT VendID,T1.* FROM
(SELECT EntryID,AccNo,DT,Description,Amount,AccVoucherNo,DAmount,'' AS Remarks FROM MakerAdvances
UNION
SELECT MakerAmtCleared.EntryID,MakerAmtCleared.AccNo,MakerAmtCleared.DT,'Deduction in Bill',-AmtClrd,MakerAmtCleared.VchrNo,0 AS DAmount,MakerLoanClearance_Manual.Remarks FROM MakerAmtCleared
LEFT JOIN MakerLoanClearance_Manual ON MakerAmtCleared.EntryID=MakerLoanClearance_Manual.MPB_STD_EntryID
) T1 INNER JOIN Makers ON T1.AccNo=Makers.AccNo
GO

-- Object: dbo.[VMakerAdvancesShortDeduction] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VMakerAssItems] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER VIEW [dbo].[VMakerAssItems]
AS
SELECT        dbo.ItemGroups.Description, dbo.Makers.VenderName, dbo.Makers.PhaseID, dbo.Makers.VendType, dbo.Makers.RepairDedRate, dbo.VItems1.ItemName, dbo.VItems1.Unit, dbo.VItems1.Type, dbo.Makers.Active, 
                         dbo.Makers.VendID1, dbo.VendAssItems.EntryID, dbo.VendAssItems.VendID, dbo.VendAssItems.ProcessID, dbo.VendAssItems.ItemID, dbo.VendAssItems.Rate, dbo.VendAssItems.PlantRate, dbo.VendAssItems.StampRate, 
                         dbo.VendAssItems.SnaffRate, dbo.VendAssItems.Unit AS AssignedUnit, dbo.VendAssItems.Remarks, dbo.VItems1.ItemSize, dbo.VItems1.SizeUnit, dbo.VendAssItems.TopRate, dbo.VendAssItems.CustCode
FROM            dbo.VendAssItems INNER JOIN
                         dbo.Makers ON dbo.VendAssItems.VendID = dbo.Makers.VendID INNER JOIN
                         dbo.VItems1 ON dbo.VendAssItems.ItemID = dbo.VItems1.ItemID LEFT OUTER JOIN
                         dbo.ItemGroups ON dbo.VItems1.GroupID = dbo.ItemGroups.ID
GO

-- Object: dbo.[VMakerBalance_Long] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW dbo.VMakerBalance_Long
AS
SELECT     AccNo, SUM(Amount) AS Balance
FROM        dbo.VMakerAdvancesLedger
GROUP BY AccNo
GO

-- Object: dbo.[VMakerBilling_Receivings_Hidden] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VMakerBilling_Receivings_Hidden]
AS
SELECT        dbo.MakerBilling_Receivings_Hidden.EntryID, dbo.MakerBilling_Receivings_Hidden.VRD_RefID, dbo.VVendReceivingList_Simple.DT, dbo.VVendReceivingList_Simple.ProcessID, dbo.VVendReceivingList_Simple.ItemCode, 
                         dbo.VVendReceivingList_Simple.RcvdQty, dbo.VVendReceivingList_Simple.VenderName, dbo.VVendReceivingList_Simple.VendID1, dbo.VVendReceivingList_Simple.OnlyDT, dbo.VVendReceivingList_Simple.Description, 
                         dbo.VVendReceivingList_Simple.LotNo, dbo.VVendReceivingList_Simple.OrderNo, dbo.VVendReceivingList_Simple.CompItemCode, dbo.VVendReceivingList_Simple.ReWorkLot, dbo.VVendReceivingList_Simple.ItemName, 
                         dbo.VVendReceivingList_Simple.ItemSize, dbo.VVendReceivingList_Simple.SizeUnit, dbo.VVendReceivingList_Simple.Type, dbo.VVendReceivingList_Simple.CustCode, dbo.VVendReceivingList_Simple.VendID
FROM            dbo.MakerBilling_Receivings_Hidden INNER JOIN
                         dbo.VVendReceivingList_Simple ON dbo.MakerBilling_Receivings_Hidden.VRD_RefID = dbo.VVendReceivingList_Simple.VRD_EntryID
GO

-- Object: dbo.[VMaterialsForPlacement] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VMiscEntries_GateInTemp] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VMiscEntries_GateInTemp] AS 
SELECT m.EntryID, m.GatePassNo, m.DT, m.PersonName, m.VehicleNo, m.Description, m.UserName, m.MachineName, 
m.DTEntry, CAST(CONVERT(VARCHAR(50), m.DT, 6) AS DATETIME) AS OnlyDT, m.EmpID, emp.Name AS EmpName, m.GatePassType, m.GatePassType2, 
m.DeptID, d.name AS DeptName, m.VendID, vm.AccTitle AS Name, m.VendNameManual, m.VM_AccNo, ISNULL(m.Approved_HOD, 0) AS Approved_HOD
, ISNULL(m.Approved, 0) AS Approved, ISNULL(m.Approved_Finance, 0) AS Approved_Finance FROM dbo.MiscEntries_GateInTemp m 
LEFT OUTER JOIN dbo.Departments d ON m.DeptID = d.deptid 
LEFT OUTER JOIN dbo.Employees emp ON m.EmpID = emp.EmpID 
LEFT OUTER JOIN dbo.VVendersAndMakers vm ON m.VM_AccNo = vm.AccNo;
GO

-- Object: dbo.[VMiscEntries_GateOut] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VMonthlySalaries] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VParts_Main_Items_Adjustment] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Main_Items_Adjustment
CREATE OR ALTER VIEW [dbo].[VParts_Main_Items_Adjustment]
AS
SELECT        T1.EntryID, T1.P_M_I_RefID, T1.Qty_Closed, T1.Qty_Stock, T1.DT, T1.UserName, T1.MachineName, T1.DTEntry, T2.ItemID, T2.CustCode, T2.OrderNo, T2.ItemName, T2.ItemGroup, T2.Category,T3.Qty_Placed
,T2.Opening
FROM            dbo.Parts_Main_Items_Adjustment AS T1 INNER JOIN
                         dbo.VParts_Main_Items AS T2 ON T1.P_M_I_RefID = T2.EntryID
						 LEFT OUTER JOIN (SELECT P_M_I_A_RefID,SUM(Qty) AS Qty_Placed FROM Parts_Main_Items_Adjustment_Stock_Placement GROUP BY P_M_I_A_RefID) T3 ON T1.EntryID=T3.P_M_I_A_RefID
GO

-- Object: dbo.[VParts_Main_Items_Adjustment_Stock_Placement] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Main_Items_Adjustment_Stock_Placement
CREATE OR ALTER VIEW [dbo].[VParts_Main_Items_Adjustment_Stock_Placement]
AS
SELECT        dbo.Parts_Main_Items_Adjustment_Stock_Placement.EntryID, dbo.Parts_Main_Items_Adjustment_Stock_Placement.P_M_I_A_RefID, dbo.Parts_Main_Items_Adjustment_Stock_Placement.Shelf_RefID, 
                         dbo.Parts_Main_Items_Adjustment_Stock_Placement.Qty, dbo.Parts_Main_Items_Adjustment_Stock_Placement.DT, dbo.Parts_Main_Items_Adjustment_Stock_Placement.UserName, dbo.Parts_Main_Items_Adjustment_Stock_Placement.MachineName, 
                         dbo.Parts_Main_Items_Adjustment_Stock_Placement.DTEntry, ISNULL(TAdj.Qty_Adjusted, 0) AS Qty_Adjusted, dbo.Parts_Main_Items_Adjustment_Stock_Placement.Qty - ISNULL(TAdj.Qty_Adjusted, 0) AS NetQty, 
                         dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo
						 ,VParts_Main_Items_Adjustment.ItemID,VParts_Main_Items_Adjustment.Opening,Items.ItemName
FROM            dbo.Parts_Main_Items_Adjustment_Stock_Placement INNER JOIN
                         dbo.VStoreShelfs ON dbo.Parts_Main_Items_Adjustment_Stock_Placement.Shelf_RefID = dbo.VStoreShelfs.EntryID LEFT OUTER JOIN
                             (SELECT        P_M_I_W_O_I_Adjustment_Detail.PMIASP_RefID, SUM(Qty) AS Qty_Adjusted
                               FROM            dbo.P_M_I_W_O_I_Adjustment_Detail
                               GROUP BY P_M_I_W_O_I_Adjustment_Detail.PMIASP_RefID) AS TAdj ON dbo.Parts_Main_Items_Adjustment_Stock_Placement.EntryID = TAdj.PMIASP_RefID
							   INNER JOIN VParts_Main_Items_Adjustment ON Parts_Main_Items_Adjustment_Stock_Placement.P_M_I_A_RefID=VParts_Main_Items_Adjustment.EntryID
							   INNER JOIN Items ON VParts_Main_Items_Adjustment.ItemID=Items.ItemID
GO

-- Object: dbo.[VP_M_I_W_O_I_Adjustment_Detail] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_M_I_W_O_I_Adjustment_Detail
CREATE OR ALTER VIEW [dbo].[VP_M_I_W_O_I_Adjustment_Detail]
AS
SELECT        dbo.P_M_I_W_O_I_Adjustment_Detail.EntryID, dbo.P_M_I_W_O_I_Adjustment_Detail.PMIASP_RefID, dbo.P_M_I_W_O_I_Adjustment_Detail.PMIWOIA_RefID, dbo.P_M_I_W_O_I_Adjustment_Detail.Qty                         
						 ,TPWOI.OrderNo,TPWOI.CustCode,TPWOI.PWO_RefID,TPWOI.ItemID,TPWOI.ItemName
						 ,P_M_I_W_O_I_Adjustment.PWOI_RefID
FROM            dbo.P_M_I_W_O_I_Adjustment_Detail
					INNER JOIN P_M_I_W_O_I_Adjustment ON dbo.P_M_I_W_O_I_Adjustment_Detail.PMIWOIA_RefID=P_M_I_W_O_I_Adjustment.EntryID
					INNER JOIN
                         dbo.VParts_Main_Items_Adjustment_Stock_Placement ON dbo.P_M_I_W_O_I_Adjustment_Detail.PMIASP_RefID = dbo.VParts_Main_Items_Adjustment_Stock_Placement.EntryID
						 INNER JOIN VParts_Work_Order_Items TPWOI ON P_M_I_W_O_I_Adjustment.PWOI_RefID=TPWOI.EntryID
GO

-- Object: dbo.[VParts_Work_Order_Items_Parts] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Work_Order_Items_Parts
CREATE OR ALTER VIEW [dbo].[VParts_Work_Order_Items_Parts]
AS

SELECT  T1.EntryID, T1.PWOI_RefID, T1.ItemID_Part, T1.Production_Qty, 
		T1.Parts_Type, T1.PVG_RefID, T2.PWO_RefID, T2.FOI_RefID, T3.CustCode, T3.OrderNo, T3.DT, T3.DT_Promise
		,T2.ItemID_Main AS ItemID,FCustomerOrders.InternalRefNo,Items.ItemName,
		CASE WHEN T1.PVG_RefID >0 then
			ISNULL(Items_Parts_Details.Qty,0) 
		ELSE
			ISNULL(T4.Qty,0) 
		END 
		AS PartQty,
		ISNULL(TAdj.TotalAdj,0) AS TotalAdj,ISNULL(TSF_Open.TotalSF_Open,0) AS TotalSF_Open,
		PartsVariableGroups.GroupName,ItemParts.ItemName AS ItemName_Part,T2.ItemID_Main,
		ISNULL(TPro.TotalDone,0) AS TotalDone,
		ISNULL(TSF_Open.TotalSF_Open,0)-ISNULL(TAdj.TotalAdj,0) AS TotalSF_Balance,
		ISNULL(TMTP.TotalMTP_Qty,0) AS TotalMTP_Qty,
		ISNULL(TSF_Open.TotalSF_Open,0)-ISNULL(TMTP.TotalMTP_Qty,0) AS StockBalance_SF,
		ISNULL(T1.Production_Qty,0)-ISNULL(TAdj.TotalAdj,0)-(ISNULL(TFSA.Finished_Stock_Adj_Qty,0)*T4.Qty) AS ProductionQty
		,T4.Qty AS Parts_Qty_Ratio
		,ISNULL(TFSA.Finished_Stock_Adj_Qty,0) AS Finished_Stock_Adj_Qty,
		ISNULL(T_T_Process.TotalProcess,0) AS TotalProcess
		,ISNULL(TProduction.ProcessID,ItemProcess.ProcessID)  AS ProcessID,
		ISNULL(TProduction.ProcessName,ItemProcess.ProcessName)  AS ProcessName
		,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNP.NextProcessID ELSE TNextP.ProcessID_New END AS NextProcessID
		,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNPDetail.Description ELSE TNextPDetail.Description END AS ProcessName_Next,
		TProduction_QC.ProcessName AS ProcessName_QC,ISNULL(TProduction_QC.FORQC,0) AS QCDashBoard,ISNULL(TProduction.EntryID,0) AS P_P_P_RefID ,
		ISNULL(TDone_Process.DoneProcess,0) AS DoneProcess,ISNULL(TPrv_Done.ProcessName,'') AS ProcessName_Last,
		ISNULL(TSF_Store.TotalSF_StoreQty,0) AS PartSF_StoreQty
		--,ISNULL(TAdjusted.TotlAdjusted,0) AS AAdjustQty
		--,ISNULL(TInHand.AAdjustQty,0)-ISNULL(TAdjusted.TotlAdjusted,0) AS StockInHand
		
		,ISNULL(dbo.F_Parts_StockQty(T1.ItemID_Part),0) AS InHand
		,ISNULL(dbo.F_Parts_Stock_Adjusted(T1.EntryID),0) AS lAlreadyAdjQty
	
FROM    dbo.Parts_Work_Order_Items_Parts AS T1 INNER JOIN
                         dbo.Parts_Work_Order_Items AS T2 ON T1.PWOI_RefID = T2.EntryID INNER JOIN
                         dbo.Parts_Work_Order AS T3 ON T2.PWO_RefID = T3.EntryID
						 INNER JOIN FCustomerOrders ON T3.OrderNo=FCustomerOrders.OrderNo
						 INNER JOIN Items ON T2.ItemID_Main=Items.ItemID
						 LEFT OUTER JOIN PartsVariableGroups ON T1.PVG_RefID=PartsVariableGroups.EntryID
						 LEFT OUTER JOIN PartsVariableGroups_Items ON PartsVariableGroups.EntryID=PartsVariableGroups_Items.PVG_RefID 
						 AND T1.ItemID_Part=PartsVariableGroups_Items.ItemID
						 LEFT OUTER JOIN Items_Parts_Details ON PartsVariableGroups.EntryID=Items_Parts_Details.PVG_RefID
						 AND T2.ItemID_Main=Items_Parts_Details.ItemID
						LEFT OUTER JOIN Items_Parts_Details 
						T4 ON T1.ItemID_Part=T4.ItemID_Part
						AND T2.ItemID_Main=T4.ItemID
						LEFT OUTER JOIN 
						(SELECT PWOIP_RefID,SUM(Qty) AS TotalAdj FROM P_P_P_Move_To_Production GROUP BY P_P_P_Move_To_Production.PWOIP_RefID) TAdj ON
						T1.EntryID=TAdj.PWOIP_RefID 
						
						LEFT OUTER JOIN 
						(SELECt ItemID_Part_SF,SUM(P_P_P_Move_To_Semi_Finish.Qty) AS TotalSF_Open FROM P_P_P_Move_To_Semi_Finish 
						INNER JOIN Parts_Production_Processwise ON
						P_P_P_Move_To_Semi_Finish.P_P_P_RefID=Parts_Production_Processwise.EntryID
						WHERE Opening=1
						GROUP BY ItemID_Part_SF) TSF_Open ON
						T1.ItemID_Part =TSF_Open.ItemID_Part_SF
						LEFT OUTER JOIN 
						(SELECT Parts_Work_Order_Items_Parts.ItemID_Part,SUM(Qty) AS TotalMTP_Qty FROM P_P_P_Move_To_Production INNER JOIN 
						Parts_Work_Order_Items_Parts ON P_P_P_Move_To_Production.PWOIP_RefID=Parts_Work_Order_Items_Parts.EntryID
						GROUP BY Parts_Work_Order_Items_Parts.ItemID_Part) TMTP ON 
						T1.ItemID_Part=TMTP.ItemID_Part

						LEFT OUTER JOIN Items AS ItemParts ON T1.ItemID_Part=ItemParts.ItemID
						LEFT OUTER JOIN (SELECT P_W_O_I_P_RefID,SUM(Qty) AS TotalDone FROM Parts_Production_Association 
						GROUP BY P_W_O_I_P_RefID) TPro ON
						T1.EntryID=TPro.P_W_O_I_P_RefID
						LEFT OUTER JOIN (SELECT PWOI_RefID,SUM(Qty) AS Finished_Stock_Adj_Qty FROM P_M_I_W_O_I_Adjustment GROUP BY PWOI_RefID) TFSA ON T1.PWOI_RefID=TFSA.PWOI_RefID
						LEFT OUTER JOIN 
						(SELECT ItemID,COUNT(*) AS TotalProcess From ItemProcesses GROUP BY ItemID) T_T_Process ON 
						T1.ItemID_Part=T_T_Process.ItemID

						LEFT OUTER JOIN 
						(SELECT ItemID,ItemProcesses.ProcessID,Processes.Description AS ProcessName From ItemProcesses 
						INNER JOIN Processes ON ItemProcesses.ProcessID=Processes.ProcessID WHERE ItemProcesses.SNO=1) ItemProcess ON 
						T1.ItemID_Part=ItemProcess.ItemID
						
						LEFT OUTER JOIN 
						(SELECT Parts_Production_Processwise.EntryID,Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description AS ProcessName,
						SUM(Parts_Production_Processwise.Qty) AS ProductionQty FROM Parts_Production_Processwise 
						INNER JOIN Processes ON Parts_Production_Processwise.ProcessID=Processes.ProcessID
						WHERE Parts_Production_Processwise.EntryID IN (SELECT MAX(Parts_Production_Processwise.EntryID) FROM Parts_Production_Processwise 
						INNER JOIN Parts_Work_Order_Items_Parts ON Parts_Production_Processwise.P_W_O_I_P_RefID=Parts_Work_Order_Items_Parts.EntryID
						GROUP BY P_W_O_I_P_RefID)
						GROUP BY Parts_Production_Processwise.EntryID,Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description) TProduction ON 
						T1.EntryID=TProduction.P_W_O_I_P_RefID


						LEFT OUTER JOIN 
						(SELECT Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description AS ProcessName,
						COUNT(*) AS FORQC FROM Parts_Production_Processwise 
						INNER JOIN Processes ON Parts_Production_Processwise.ProcessID=Processes.ProcessID
						WHERE Parts_Production_Processwise.EntryID IN (SELECT MAX(Parts_Production_Processwise.EntryID) FROM Parts_Production_Processwise 
						INNER JOIN Parts_Work_Order_Items_Parts ON Parts_Production_Processwise.P_W_O_I_P_RefID=Parts_Work_Order_Items_Parts.EntryID
						GROUP BY ItemID_Part)
						AND ISNULL(Forward,0)=0 AND ISNULL(Accepted,0)=1 AND ISNULL(Accepted_Next,0)=0
						GROUP BY Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description) TProduction_QC ON 
						T1.EntryID=TProduction_QC.P_W_O_I_P_RefID

						LEFT JOIN
                         ItemProcesses ON ItemProcess.ProcessID = ItemProcesses.ProcessID AND T1.ItemID_Part = ItemProcesses.ItemID 

						 OUTER APPLY
                         (SELECT        TOP 1 IPN.ProcessID AS NextProcessID
                         FROM            ItemProcesses IPN
                         WHERE        T1.ItemID_Part = IPN.ItemID AND IPN.SNo > ItemProcesses.SNo ORDER BY IPN.SNo) TNP LEFT JOIN --INNER JOIN
                         Processes ON TProduction.ProcessID = Processes.ProcessID
						 
						 LEFT JOIN (SELECT P_P_P_RefID,ProcessID_New FROM (
						SELECT P_P_P_RefID,ProcessID_New,ROW_NUMBER() OVER(Partition BY P_P_P_RefID ORDER BY EntryID DESC) 
						AS RowNo FROM P_P_P_Skip_Process) T1 WHERE RowNo=1) TNextP ON TProduction.EntryID=TNextP.P_P_P_RefID

						LEFT JOIN
                         Processes TNPDetail ON TNP.NextProcessID = TNPDetail.ProcessID
						LEFT JOIN Processes TNextPDetail ON TNextP.ProcessID_New=TNextPDetail.ProcessID

						LEFT OUTER JOIN 
						(SELECT P_W_O_I_P_RefID,COUNT(*) AS DoneProcess FROM Parts_Production_Processwise 
						WHERE ISNULL(Accepted,0)=1 AND ISNULL(DTEntry,'')<>'' GROUP BY P_W_O_I_P_RefID) TDone_Process
						ON T1.EntryID=TDone_Process.P_W_O_I_P_RefID

						LEFT OUTER JOIN 
						(SELECT P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,TP.Description AS ProcessName FROM Parts_Production_Processwise 
						INNER JOIN Processes TP ON Parts_Production_Processwise.ProcessID=TP.ProcessID
						WHERE EntryID IN (SELECt MAX(EntryID) FROM Parts_Production_Processwise WHERE 
						ISNULL(Accepted,0)=1 AND ISNULL(DTEntry,'')<>'' GROUP BY P_W_O_I_P_RefID)) TPrv_Done ON 
						T1.EntryID=TPrv_Done.P_W_O_I_P_RefID

						LEFT OUTER JOIN 
						(SELECt Parts_Production_Processwise.P_W_O_I_P_RefID,SUM(P_P_P_Move_To_Semi_Finish.Qty) AS TotalSF_StoreQty FROM P_P_P_Move_To_Semi_Finish 
						INNER JOIN Parts_Production_Processwise ON
						P_P_P_Move_To_Semi_Finish.P_P_P_RefID=Parts_Production_Processwise.EntryID
						WHERE Opening=0
						GROUP BY P_W_O_I_P_RefID) TSF_Store ON
						T1.EntryID =TSF_Store.P_W_O_I_P_RefID
GO

-- Object: dbo.[VP_P_P_Move_To_Production] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_P_P_Move_To_Production
CREATE OR ALTER VIEW [dbo].[VP_P_P_Move_To_Production]
AS
SELECT        T1.EntryID, T1.PWOIP_RefID, T1.Qty, T2.CustCode, T2.OrderNo, T2.ItemID, T2.ItemID_Part, T2.ItemName,T2.PWOI_RefID,T2.PWO_RefID
FROM            dbo.P_P_P_Move_To_Production AS T1 INNER JOIN
                         dbo.VParts_Work_Order_Items_Parts AS T2 ON T1.PWOIP_RefID = T2.EntryID
GO

-- Object: dbo.[VParts_Production] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Production
CREATE OR ALTER VIEW [dbo].[VParts_Production]
AS
SELECT        dbo.Parts_Production.EntryID, dbo.Parts_Production.DT, dbo.Parts_Production.FA_RefID, dbo.Parts_Production.ItemID_Part, dbo.Parts_Production.Qty_Part, dbo.Parts_Production.RMID, dbo.Parts_Production.Qty_RM, 
                         dbo.Parts_Production.ProcessID, dbo.Parts_Production.EmpID, dbo.FixedAssets.AssetID, dbo.FixedAssets.Description AS FA_Description, dbo.VItems.ItemName, dbo.VRM.RMID1, dbo.VRM.RMName, 
                         dbo.Processes.Description AS Process_Description, dbo.VEmp.name, dbo.VEmp.Designation, dbo.VEmp.deptid, dbo.VEmp.DeptName, TAss.Total_Association, dbo.Parts_Production.Rejection, 
                         dbo.Parts_Production.ReWork,TForward.Total_Association_Forward
						 ,dbo.FixedAssets.DeptID AS FA_DeptID
						 ,Qty_Part-ISNULL(Rejection,0)-ISNULL(ReWork,0)-ISNULL(Total_Association,0) AS AvailableQty
FROM            dbo.Parts_Production INNER JOIN
                         dbo.FixedAssets ON dbo.Parts_Production.FA_RefID = dbo.FixedAssets.EntryID INNER JOIN
                         dbo.VItems ON dbo.Parts_Production.ItemID_Part = dbo.VItems.ItemID INNER JOIN
                         dbo.VRM ON dbo.Parts_Production.RMID = dbo.VRM.RMID INNER JOIN
                         dbo.Processes ON dbo.Parts_Production.ProcessID = dbo.Processes.ProcessID INNER JOIN
                         dbo.VEmp ON dbo.Parts_Production.EmpID = dbo.VEmp.empid LEFT OUTER JOIN
                             (SELECT        P_P_RefID,SUM(CASE WHEN Forward=1 THEN dbo.Parts_Production_Association.Qty ELSE 0 END) AS Total_Association_Forward
                               FROM            dbo.Parts_Production_Association INNER JOIN dbo.Parts_Production_Association_Detail ON dbo.Parts_Production_Association.EntryID=dbo.Parts_Production_Association_Detail.P_P_A_RefID
                               GROUP BY P_P_RefID) AS TForward ON dbo.Parts_Production.EntryID = TForward.P_P_RefID
						LEFT OUTER JOIN (SELECT P_P_RefID,SUM(Qty) AS Total_Association FROM dbo.Parts_Production_Association_Detail GROUP BY P_P_RefID) TAss ON dbo.Parts_Production.EntryID=TAss.P_P_RefID
GO

-- Object: dbo.[VParts_Production_Association] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Production_Association
CREATE OR ALTER VIEW [dbo].[VParts_Production_Association]
AS
SELECT        T1.EntryID,0 AS P_P_RefID, T1.P_W_O_I_P_RefID, T1.Qty, T1.Forward, T1.ProcessID, 0 AS FA_RefID, T1.ItemID_Part, T3.CustCode, T3.OrderNo,T4.ItemID,T4.ItemName,T3.PWOI_RefID
	,T3.ItemName_Part,Processes.Description AS Process_Description,T1.DT,ISNULL(TQC_Accepted.TotalAccepted_QC,0) AS TotalAccepted_QC
FROM            dbo.Parts_Production_Association AS T1 INNER JOIN
                         --dbo.Parts_Production AS T2 ON T1.P_P_RefID = T2.EntryID INNER JOIN
                         dbo.VParts_Work_Order_Items_Parts AS T3 ON T3.EntryID = T1.P_W_O_I_P_RefID INNER JOIN
						 dbo.VParts_Work_Order_Items AS T4 ON T3.PWOI_RefID=T4.EntryID
						 INNER JOIN Processes ON T1.ProcessID=Processes.ProcessID
						 LEFT OUTER JOIN 
						 (SELECT P_P_A_RefID,ProcessID,SUM(Qty) TotalAccepted_QC FROM Parts_Production_Processwise 
						 WHERE Accepted_QC=1 GROUP BY P_P_A_RefID,ProcessID) TQC_Accepted ON
						 T1.EntryID=TQC_Accepted.P_P_A_RefID 
						 AND T1.ProcessID=TQC_Accepted.ProcessID
GO

-- Object: dbo.[VParts_Production_Processwise] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Production_Processwise
CREATE OR ALTER VIEW [dbo].[VParts_Production_Processwise]
AS
SELECT        T1.EntryID, T1.P_P_A_RefID, T1.DT, T1.ProcessID, T1.Qty, T1.Rejection, T1.ReWork, T1.UserName, T1.MachineName, 
T1.DTEntry, T1.DT_QC, T1.Rejection_QC, T1.ReWork_QC, T1.UserName_QC, T1.MachineName_QC, T1.DTEntry_QC
,T1.Forward,T1.UserName_Forward,T1.MachineName_Forward,T1.DTEntry_Forward,T1.Forward_From_Production_Done

						,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNP.NextProcessID ELSE TNextP.ProcessID_New END AS NextProcessID
						,Processes.Description AS ProcessName
						,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNPDetail.Description ELSE TNextPDetail.Description END AS ProcessName_Next
						,TPP.AssetID, TPP.FA_Description, 
                         TPP.RMID, TPP.RMID1, TPP.RMName
						--,TPP.ItemName AS ItemName_Part
						,ItemsForParts_I.ItemName AS ItemName_Part
						 ,TPP.DeptID, TPP.DeptName, TPP.name, TPP.EmpID
						 ,T1.Accepted,T1.UserName_Accepted,T1.MachineName_Accepted,T1.DTEntry_Accepted
						 ,T1.Accepted_QC,T1.UserName_Accepted_QC,T1.MachineName_Accepted_QC,T1.DTEntry_Accepted_QC
						 ,T1.Accepted_Next,T1.P_P_P_RefID					 
						 ,T1.Move_To_SF
						 ,T1.P_W_O_I_P_RefID
						 ,ISNULL(TPWOIP.ItemID_Part,T1.ItemID_Part_SF) AS ItemID_Part
						 ,TPWOIP.CustCode, TPWOIP.OrderNo
						 ,TPWOIP.ItemID,TPWOIP.ItemName
						 ,T2.FA_RefID
						 ,T1.ItemID_Part_SF,T1.ItemID_Main_SF
						 ,T2.ItemID_Part AS ItemID_Part_Pro,ItemsForParts.ItemName AS ItemName_Part_Pro

						 ,
						 (CASE WHEN (T1.Forward=0 OR (T1.Forward=1 AND T1.Accepted_Next=0)) AND 
						 T1.DTEntry IS NOT NULL AND T1.Qty-(T1.Rejection+T1.ReWork+ISNULL(T1.Move_To_SF,0))>0 THEN
							'QC ( ' + CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNPDetail.Description ELSE TNextPDetail.Description END + ' )'
						 ELSE
							Processes.Description
						END) AS ProcessToShow
						
						--,CASE WHEN TNextP1.P_P_P_RefID IS NULL THEN TNP1.NextProcessID ELSE TNextP1.ProcessID_New END AS PrvProcessID
						--,CASE WHEN TNextP1.P_P_P_RefID IS NULL THEN TNPDetail1.Description ELSE TNextPDetail1.Description END AS ProcessName_Prv
						 ,
						 (CASE WHEN (T1.Forward=0 OR (T1.Forward=1 AND Accepted_Next=0)) AND DTEntry IS NOT NULL AND T1.Qty-(T1.Rejection+T1.ReWork+ISNULL(Move_To_SF,0))>0
						 THEN 1 ELSE 0 END) AS ShowQCProcess,TPWOIP.PWOI_RefID
FROM            Parts_Production_Processwise T1 
LEFT JOIN VParts_Work_Order_Items_Parts TPWOIP ON T1.P_W_O_I_P_RefID=TPWOIP.EntryID
LEFT JOIN
                         VParts_Production_Association T2 ON T1.P_P_A_RefID = T2.EntryID 
						 LEFT JOIN VP_P_P_Move_To_Production TMTP ON T1.P_P_P_M_T_P_RefID=TMTP.EntryID
						 LEFT JOIN
                         ItemProcesses ON T1.ProcessID = ItemProcesses.ProcessID AND TPWOIP.ItemID_Part = ItemProcesses.ItemID OUTER APPLY
                             (SELECT        TOP 1 IPN.ProcessID AS NextProcessID--MIN(ProcessID) AS NextProcessID
                               FROM            ItemProcesses IPN
                               WHERE        TPWOIP.ItemID_Part = IPN.ItemID AND IPN.SNo > ItemProcesses.SNo ORDER BY IPN.SNo) TNP INNER JOIN
                         Processes ON T1.ProcessID = Processes.ProcessID LEFT JOIN
                         VParts_Production TPP ON T2.P_P_RefID = TPP.EntryID
						 LEFT JOIN (SELECT P_P_P_RefID,ProcessID_New FROM (
										SELECT P_P_P_RefID,ProcessID_New,ROW_NUMBER() OVER(Partition BY P_P_P_RefID ORDER BY EntryID DESC) AS RowNo FROM P_P_P_Skip_Process) T1 WHERE RowNo=1) TNextP ON T1.EntryID=TNextP.P_P_P_RefID

						LEFT JOIN
                         Processes TNPDetail ON TNP.NextProcessID = TNPDetail.ProcessID
						LEFT JOIN Processes TNextPDetail ON TNextP.ProcessID_New=TNextPDetail.ProcessID
						LEFT OUTER JOIN Items AS ItemsForParts ON T2.ItemID_Part=ItemsForParts.ItemID
						LEFT OUTER JOIN Items AS ItemsForParts_I ON ISNULL(TPWOIP.ItemID_Part,T1.ItemID_Part_SF)=ItemsForParts_I.ItemID

---- SHOW PREVIOUS PROCESS 
                        
						--LEFT OUTER JOIN 
						--(SELECT P_W_O_I_P_RefID,MAX(EntryID) AS LastDone_P_P_P_EntryID FROM Parts_Production_Processwise 
						--WHERE ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1 GROUP BY P_W_O_I_P_RefID) TPrv_Done ON 
						--TPWOIP.EntryID=TPrv_Done.P_W_O_I_P_RefID

						--LEFT OUTER JOIN
						--(SELECT EntryID,Parts_Production_Processwise.ProcessID,Processes.Description AS LastProcessName FROM Parts_Production_Processwise 
						--INNER JOIN Processes ON Parts_Production_Processwise.ProcessID=Processes.ProcessID
						--WHERE ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1 GROUP BY P_W_O_I_P_RefID) TPrv_Process ON 
						--T1.EntryID=TPrv_Process.EntryID
						
						--LEFT OUTER JOIN 
						--(SELECT P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,TP.Description AS ProcessName FROM Parts_Production_Processwise 
						--INNER JOIN Processes TP ON Parts_Production_Processwise.ProcessID=TP.ProcessID
						--WHERE EntryID IN (SELECt MAX(EntryID) FROM Parts_Production_Processwise WHERE 
						--ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1) GROUP BY P_W_O_I_P_RefID) TPrv_Done ON 
						--TPWOIP.EntryID=TPrv_Done.P_W_O_I_P_RefID
GO

-- Object: dbo.[VP_P_P_Move_To_Semi_Finish_Placement] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_P_P_Move_To_Semi_Finish_Placement
CREATE OR ALTER VIEW [dbo].[VP_P_P_Move_To_Semi_Finish_Placement]
AS
SELECT        dbo.P_P_P_Move_To_Semi_Finish_Placement.EntryID, dbo.P_P_P_Move_To_Semi_Finish_Placement.P_P_P_MTS_RefID, dbo.P_P_P_Move_To_Semi_Finish_Placement.Shelf_RefID, 
                         dbo.P_P_P_Move_To_Semi_Finish_Placement.Qty, dbo.P_P_P_Move_To_Semi_Finish_Placement.DT, dbo.P_P_P_Move_To_Semi_Finish_Placement.UserName, dbo.P_P_P_Move_To_Semi_Finish_Placement.MachineName, 
                         dbo.P_P_P_Move_To_Semi_Finish_Placement.DTEntry, ISNULL(TAdj.Qty_Adjusted, 0) AS Qty_Adjusted, dbo.P_P_P_Move_To_Semi_Finish_Placement.Qty - ISNULL(TAdj.Qty_Adjusted, 0) AS NetQty, 
                         dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, dbo.P_P_P_Move_To_Semi_Finish.P_P_P_RefID, dbo.VParts_Production_Processwise.ItemID_Part, 
                         dbo.VParts_Production_Processwise.P_W_O_I_P_RefID, dbo.P_P_P_Move_To_Semi_Finish.Opening, dbo.P_P_P_Move_To_Semi_Finish.Remarks,VParts_Production_Processwise.ProcessName,
                         ISNULL(TPro.TotalPro,0) AS TotalPro,ISNULL(TDone.TotalPro,0) AS Totaldone,
                         ISNULL(TPro.TotalPro,0)-ISNULL(TDone.TotalPro,0) AS RemainProcess,VParts_Production_Processwise.ItemID_Main_SF,VItems.ItemName ,
						 VItems_Parts.ItemName AS PartName
FROM            dbo.P_P_P_Move_To_Semi_Finish_Placement INNER JOIN
                         dbo.VStoreShelfs ON dbo.P_P_P_Move_To_Semi_Finish_Placement.Shelf_RefID = dbo.VStoreShelfs.EntryID LEFT OUTER JOIN
                             (SELECT        P_P_P_MTSFP_RefID, SUM(Qty) AS Qty_Adjusted
                               FROM            dbo.P_P_P_Move_To_Production_Detail
                               GROUP BY P_P_P_MTSFP_RefID) AS TAdj ON dbo.P_P_P_Move_To_Semi_Finish_Placement.EntryID = TAdj.P_P_P_MTSFP_RefID INNER JOIN
                         dbo.P_P_P_Move_To_Semi_Finish ON dbo.P_P_P_Move_To_Semi_Finish_Placement.P_P_P_MTS_RefID = dbo.P_P_P_Move_To_Semi_Finish.EntryID INNER JOIN
                         dbo.VParts_Production_Processwise ON dbo.P_P_P_Move_To_Semi_Finish.P_P_P_RefID = dbo.VParts_Production_Processwise.EntryID
                         LEFT OUTER JOIN VItems ON VParts_Production_Processwise.ItemID_Main_SF=VItems.ItemID 
						 LEFT OUTER JOIN VItems AS VItems_Parts ON VParts_Production_Processwise.ItemID_Part=VItems_Parts.ItemID

LEFT OUTER JOIN 
(SELECT ItemID,COUNT(*) AS TotalPro FROM ItemProcesses GROUP BY ItemID) TPro ON VParts_Production_Processwise.ItemID_Part=TPro.ItemID
LEFT OUTER JOIN 
(SELECT ItemID_Part,COUNT(*) AS TotalPro FROM VParts_Production_Processwise WHERE Accepted=1 GROUP BY ItemID_Part) TDone ON VParts_Production_Processwise.ItemID_Part=TDone.ItemID_Part
GO

-- Object: dbo.[VP_P_P_Move_To_Production_Detail] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_P_P_Move_To_Production_Detail
CREATE OR ALTER VIEW [dbo].[VP_P_P_Move_To_Production_Detail]
AS
SELECT        dbo.P_P_P_Move_To_Production_Detail.EntryID, dbo.P_P_P_Move_To_Production_Detail.P_P_P_MTSFP_RefID, dbo.P_P_P_Move_To_Production_Detail.P_P_P_MTP_RefID, dbo.P_P_P_Move_To_Production_Detail.Qty, 
                         dbo.VP_P_P_Move_To_Semi_Finish_Placement.P_W_O_I_P_RefID
						 ,P_P_P_Move_To_Production.PWOIP_RefID
						 ,TPWOIP.ItemID_Part,TPWOIP.OrderNo,TPWOIP.CustCode,TPWOIP.PWOI_RefID,TPWOIP.ItemID,TPWOIP.ItemName
FROM            dbo.P_P_P_Move_To_Production_Detail INNER JOIN
                         dbo.VP_P_P_Move_To_Semi_Finish_Placement ON dbo.P_P_P_Move_To_Production_Detail.P_P_P_MTSFP_RefID = dbo.VP_P_P_Move_To_Semi_Finish_Placement.EntryID
						 INNER JOIN dbo.P_P_P_Move_To_Production ON dbo.P_P_P_Move_To_Production.EntryID=dbo.P_P_P_Move_To_Production_Detail.P_P_P_MTP_RefID
						 INNER JOIN VParts_Work_Order_Items_Parts TPWOIP ON P_P_P_Move_To_Production.PWOIP_RefID=TPWOIP.EntryID
GO

-- Object: dbo.[VP_P_P_Move_To_Semi_Finish] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_P_P_Move_To_Semi_Finish
CREATE OR ALTER VIEW [dbo].[VP_P_P_Move_To_Semi_Finish]
AS
SELECT        T1.P_P_A_RefID, T1.DT, T1.ProcessID, T1.Qty, T1.Rejection, T1.ReWork, T1.DT_QC, T1.Rejection_QC, T1.ReWork_QC, T1.UserName_QC, T1.MachineName_QC, T1.DTEntry_QC, T1.Forward, T1.UserName_Forward, 
                         T1.MachineName_Forward, T1.DTEntry_Forward, T1.ItemID_Part, T1.CustCode, T1.OrderNo, T1.FA_RefID, T1.NextProcessID, T1.ProcessName, T1.ProcessName_Next, T1.AssetID, T1.FA_Description, T1.RMID, T1.RMID1, 
                         T1.RMName, T1.ItemName_Part, T1.DeptID, T1.DeptName, T1.name, T1.EmpID, T1.Accepted, T1.UserName_Accepted, T1.MachineName_Accepted, T1.DTEntry_Accepted, T1.Accepted_QC, T1.UserName_Accepted_QC, 
                         T1.MachineName_Accepted_QC, T1.DTEntry_Accepted_QC, T1.Accepted_Next, T1.ItemID, T1.ItemName, T2.EntryID, T3.Qty_Placed, T2.UserName, T2.MachineName, T2.DTEntry, T2.P_P_P_RefID, T2.Qty AS Qty_Stock
FROM            dbo.VParts_Production_Processwise AS T1 INNER JOIN
                         dbo.P_P_P_Move_To_Semi_Finish AS T2 ON T1.EntryID = T2.P_P_P_RefID LEFT OUTER JOIN
                             (SELECT        P_P_P_MTS_RefID, SUM(Qty) AS Qty_Placed
                               FROM            dbo.P_P_P_Move_To_Semi_Finish_Placement
                               GROUP BY P_P_P_MTS_RefID) AS T3 ON T2.EntryID = T3.P_P_P_MTS_RefID
GO

-- Object: dbo.[VP_P_P_Move_To_Semi_Finish_Placement_New] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_P_P_Move_To_Semi_Finish_Placement_New
CREATE OR ALTER VIEW [dbo].[VP_P_P_Move_To_Semi_Finish_Placement_New]
AS
SELECT        dbo.P_P_P_Move_To_Semi_Finish_Placement.EntryID, dbo.P_P_P_Move_To_Semi_Finish_Placement.P_P_P_MTS_RefID, dbo.P_P_P_Move_To_Semi_Finish_Placement.Shelf_RefID, 
                         dbo.P_P_P_Move_To_Semi_Finish_Placement.Qty, dbo.P_P_P_Move_To_Semi_Finish_Placement.DT, dbo.P_P_P_Move_To_Semi_Finish_Placement.UserName, dbo.P_P_P_Move_To_Semi_Finish_Placement.MachineName, 
                         dbo.P_P_P_Move_To_Semi_Finish_Placement.DTEntry, ISNULL(TAdj.Qty_Adjusted, 0) AS Qty_Adjusted, dbo.P_P_P_Move_To_Semi_Finish_Placement.Qty - ISNULL(TAdj.Qty_Adjusted, 0) AS NetQty, 
                         dbo.VStoreShelfs.StoreName, dbo.VStoreShelfs.RackNo, dbo.VStoreShelfs.ShelfNo, dbo.P_P_P_Move_To_Semi_Finish.P_P_P_RefID,
						 ISNULL(dbo.VParts_Production_Processwise.ItemID_Part_Pro, dbo.VParts_Production_Processwise.ItemID_Part) AS ItemID_Part,
						 --VItems_Parts.ItemID AS ItemID_Part, 
                         dbo.VParts_Production_Processwise.P_W_O_I_P_RefID, dbo.P_P_P_Move_To_Semi_Finish.Opening, dbo.P_P_P_Move_To_Semi_Finish.Remarks
						 ,VParts_Production_Processwise.ProcessName,
                         ISNULL(TPro.TotalPro,0) AS TotalPro,ISNULL(TDone.TotalPro,0) AS Totaldone,
                         ISNULL(TPro.TotalPro,0)-ISNULL(TDone.TotalPro,0) AS RemainProcess,
                         
                         VParts_Production_Processwise.ItemID_Main_SF,VItems.ItemName,
                         
						 VItems_Parts.ItemName AS PartName,
						 --VParts_Production_Processwise.ItemID,VParts_Production_Processwise.ItemName AS MainItemName
						 ISNULL(VParts_Production_Processwise.ItemID,VParts_Production_Processwise.ItemID_Main_SF) AS ItemID,
						 ISNULL(VParts_Production_Processwise.ItemName,VItems.ItemName) AS MainItemName
						 
FROM            dbo.P_P_P_Move_To_Semi_Finish_Placement INNER JOIN
                         dbo.VStoreShelfs ON dbo.P_P_P_Move_To_Semi_Finish_Placement.Shelf_RefID = dbo.VStoreShelfs.EntryID LEFT OUTER JOIN
                             (SELECT        P_P_P_MTSFP_RefID, SUM(Qty) AS Qty_Adjusted
                               FROM            dbo.P_P_P_Move_To_Production_Detail
                               GROUP BY P_P_P_MTSFP_RefID) AS TAdj ON dbo.P_P_P_Move_To_Semi_Finish_Placement.EntryID = TAdj.P_P_P_MTSFP_RefID INNER JOIN
                         dbo.P_P_P_Move_To_Semi_Finish ON dbo.P_P_P_Move_To_Semi_Finish_Placement.P_P_P_MTS_RefID = dbo.P_P_P_Move_To_Semi_Finish.EntryID INNER JOIN
                         dbo.VParts_Production_Processwise ON dbo.P_P_P_Move_To_Semi_Finish.P_P_P_RefID = dbo.VParts_Production_Processwise.EntryID
                         LEFT OUTER JOIN VItems ON VParts_Production_Processwise.ItemID_Main_SF=VItems.ItemID 
						 LEFT OUTER JOIN VItems AS VItems_Parts ON VParts_Production_Processwise.ItemID_Part_Pro=VItems_Parts.ItemID
			LEFT OUTER JOIN 
			(SELECT ItemID,COUNT(*) AS TotalPro FROM ItemProcesses GROUP BY ItemID) TPro ON VParts_Production_Processwise.ItemID_Part=TPro.ItemID
			LEFT OUTER JOIN 
			(SELECT ItemID_Part,COUNT(*) AS TotalPro FROM VParts_Production_Processwise WHERE Accepted=1 GROUP BY ItemID_Part) TDone ON VParts_Production_Processwise.ItemID_Part=TDone.ItemID_Part
GO

-- Object: dbo.[VP_P_P_Move_To_Semi_Finish_Placement_Partwise] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VP_P_P_Move_To_Semi_Finish_Placement_Partwise
CREATE OR ALTER VIEW dbo.VP_P_P_Move_To_Semi_Finish_Placement_Partwise
AS
SELECT     ItemID_Part, ItemID, MainItemName, ProcessName, StoreName, RackNo, ShelfNo, Shelf_RefID, Remarks, SUM(NetQty) AS NetQty
FROM         dbo.VP_P_P_Move_To_Semi_Finish_Placement_New
GROUP BY ItemID_Part, ItemID, MainItemName, ProcessName, StoreName, RackNo, ShelfNo, Shelf_RefID, Remarks
GO

-- Object: dbo.[VParts_Finish_Stock_Shelfwise] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Finish_Stock_Shelfwise
CREATE OR ALTER VIEW [dbo].[VParts_Finish_Stock_Shelfwise]
AS

SELECT T1.*,VStoreShelfs.StoreName,VStoreShelfs.ShelfNo,VStoreShelfs.RackNo FROM (

SELECT        ItemID, Shelf_RefID, SUM(NetQty) AS NetQty
FROM            dbo.VParts_Main_Items_Adjustment_Stock_Placement
GROUP BY ItemID, Shelf_RefID) T1

INNER JOIN VStoreShelfs ON T1.Shelf_RefID=VStoreShelfs.EntryID
GO

-- Object: dbo.[VParts_Finish_Stock] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Finish_Stock
CREATE OR ALTER VIEW [dbo].[VParts_Finish_Stock]
AS
SELECT        ItemID, SUM(NetQty) AS NetQty
FROM            dbo.VParts_Finish_Stock_Shelfwise
GROUP BY ItemID
GO

-- Object: dbo.[VParts_For_WorkOrder] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_For_WorkOrder
CREATE OR ALTER VIEW [dbo].[VParts_For_WorkOrder]
AS
SELECT        dbo.VendIssdDetail.OrderNo, dbo.VendIssdDetail.ItemCode, SUM(dbo.VendIssdDetail.IssQty) AS IssQty, TParts.Production_Qty
FROM            dbo.VendIssued INNER JOIN
                         dbo.VendIssdDetail ON dbo.VendIssued.EntryID = dbo.VendIssdDetail.RefID LEFT OUTER JOIN
                             (SELECT        OrderNo, ItemID, SUM(Production_Qty) AS Production_Qty
                               FROM            dbo.VParts_Work_Order_Items
                               GROUP BY OrderNo, ItemID) AS TParts ON dbo.VendIssdDetail.ItemCode = TParts.ItemID AND dbo.VendIssdDetail.OrderNo = TParts.OrderNo
WHERE        (dbo.VendIssued.VendID = 1505) AND (dbo.VendIssued.MasterPONo IS NOT NULL)
GROUP BY dbo.VendIssdDetail.OrderNo, dbo.VendIssdDetail.ItemCode, TParts.Production_Qty
GO

-- Object: dbo.[VParts_Production_Assembly] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Production_Assembly
CREATE OR ALTER VIEW [dbo].[VParts_Production_Assembly]
AS
SELECT        TMain.EntryID,TMain.P_P_P_RefID, T1.P_P_A_RefID, TMain.DT, T1.ProcessID, 
TMain.Qty,TMain.Qty_Closed, TMain.Qty_Stock, TMain.UserName, TMain.MachineName, TMain.DTEntry
		
,TMain.Forward,TMain.UserName_Forward,TMain.MachineName_Forward,TMain.DTEntry_Forward

						,Processes.Description AS ProcessName
						
						,TPP.AssetID, TPP.FA_Description, 
                         TPP.RMID, TPP.RMID1, TPP.RMName, TPP.DeptID, TPP.DeptName, TPP.name, TPP.EmpID
						 
						 ,TPWOIP.ItemID,TPWOIP.ItemName
						 ,T1.P_W_O_I_P_RefID,TPWOIP.PWOI_RefID
						 ,TPWOIP.ItemID_Part,TPWOIP.CustCode,TPWOIP.OrderNo, T2.FA_RefID
						 ,ISNULL(TAssembled.Assembled_Qty,0) AS Assembled_Qty
						 ,ItemsParts.ItemName AS ItemName_Part,
						 ISNULL(TMain.Qty,0)-ISNULL(TAssembled.Assembled_Qty,0) AS BalanceQty
FROM         Parts_Production_Assembly TMain INNER JOIN
Parts_Production_Processwise T1 ON TMain.P_P_P_RefID=T1.EntryID 
INNER JOIN VParts_Work_Order_Items_Parts TPWOIP ON T1.P_W_O_I_P_RefID=TPWOIP.EntryID
LEFT JOIN
                         VParts_Production_Association T2 ON T1.P_P_A_RefID = T2.EntryID INNER JOIN
                         ItemProcesses ON T1.ProcessID = ItemProcesses.ProcessID AND TPWOIP.ItemID_Part = ItemProcesses.ItemID INNER JOIN
                         Processes ON T1.ProcessID = Processes.ProcessID LEFT JOIN
                         VParts_Production TPP ON T2.P_P_RefID = TPP.EntryID
						 LEFT OUTER JOIN
						 Items ItemsParts ON TPWOIP.ItemID_Part=ItemsParts.ItemID
						 LEFT OUTER JOIN (SELECT P_P_A_RefID,SUM(Qty) AS Assembled_Qty FROM Parts_Main_Items_PPA GROUP BY P_P_A_RefID) TAssembled ON TMain.EntryID=TAssembled.P_P_A_RefID
GO

-- Object: dbo.[VParts_Production_Processwise_New] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Production_Processwise_New
CREATE OR ALTER VIEW [dbo].[VParts_Production_Processwise_New]
AS
SELECT        T1.EntryID, T1.P_P_A_RefID, T1.DT, T1.ProcessID, T1.Qty, T1.Rejection, T1.ReWork, T1.UserName, T1.MachineName, T1.DTEntry, T1.DT_QC, T1.Rejection_QC, T1.ReWork_QC, T1.UserName_QC, T1.MachineName_QC, 
                         T1.DTEntry_QC
,T1.Forward,T1.UserName_Forward,T1.MachineName_Forward,T1.DTEntry_Forward,T1.Forward_From_Production_Done

						,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNP.NextProcessID ELSE TNextP.ProcessID_New END AS NextProcessID
						,Processes.Description AS ProcessName
						,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNPDetail.Description ELSE TNextPDetail.Description END AS ProcessName_Next
						,TPP.AssetID, TPP.FA_Description, 
                         TPP.RMID, TPP.RMID1, TPP.RMName
						--,TPP.ItemName AS ItemName_Part
						,ItemsForParts_I.ItemName AS ItemName_Part
						 ,TPP.DeptID, TPP.DeptName, TPP.name, TPP.EmpID
						 ,T1.Accepted,T1.UserName_Accepted,T1.MachineName_Accepted,T1.DTEntry_Accepted
						 ,T1.Accepted_QC,T1.UserName_Accepted_QC,T1.MachineName_Accepted_QC,T1.DTEntry_Accepted_QC
						 ,T1.Accepted_Next,T1.P_P_P_RefID					 
						 ,T1.Move_To_SF
						 ,T1.P_W_O_I_P_RefID
						 ,ISNULL(TPWOIP.ItemID_Part,T1.ItemID_Part_SF) AS ItemID_Part
						 ,TPWOIP.CustCode, TPWOIP.OrderNo
						 ,TPWOIP.ItemID,TPWOIP.ItemName
						 ,T2.FA_RefID
						 ,T1.ItemID_Part_SF,T1.ItemID_Main_SF
						 ,T2.ItemID_Part AS ItemID_Part_Pro,ItemsForParts.ItemName AS ItemName_Part_Pro
FROM            Parts_Production_Processwise T1 
LEFT JOIN VParts_Work_Order_Items_Parts TPWOIP ON T1.P_W_O_I_P_RefID=TPWOIP.EntryID
LEFT JOIN
                         VParts_Production_Association T2 ON T1.P_P_A_RefID = T2.EntryID 
						 LEFT JOIN VP_P_P_Move_To_Production TMTP ON T1.P_P_P_M_T_P_RefID=TMTP.EntryID
						 LEFT JOIN
                         ItemProcesses ON T1.ProcessID = ItemProcesses.ProcessID AND TPWOIP.ItemID_Part = ItemProcesses.ItemID OUTER APPLY
                             (SELECT        TOP 1 IPN.ProcessID AS NextProcessID--MIN(ProcessID) AS NextProcessID
                               FROM            ItemProcesses IPN
                               WHERE        TPWOIP.ItemID_Part = IPN.ItemID AND IPN.SNo > ItemProcesses.SNo ORDER BY IPN.SNo) TNP INNER JOIN
                         Processes ON T1.ProcessID = Processes.ProcessID LEFT JOIN
                         VParts_Production TPP ON T2.P_P_RefID = TPP.EntryID
						 LEFT JOIN (SELECT P_P_P_RefID,ProcessID_New FROM (
										SELECT P_P_P_RefID,ProcessID_New,ROW_NUMBER() OVER(Partition BY P_P_P_RefID ORDER BY EntryID DESC) AS RowNo FROM P_P_P_Skip_Process) T1 WHERE RowNo=1) TNextP ON T1.EntryID=TNextP.P_P_P_RefID

						LEFT JOIN
                         Processes TNPDetail ON TNP.NextProcessID = TNPDetail.ProcessID
						LEFT JOIN Processes TNextPDetail ON TNextP.ProcessID_New=TNextPDetail.ProcessID
						LEFT OUTER JOIN Items AS ItemsForParts ON T2.ItemID_Part=ItemsForParts.ItemID
						LEFT OUTER JOIN Items AS ItemsForParts_I ON ISNULL(TPWOIP.ItemID_Part,T1.ItemID_Part_SF)=ItemsForParts_I.ItemID
GO

-- Object: dbo.[VParts_Semi_Finish_Stock_Shelfwise] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Semi_Finish_Stock_Shelfwise
CREATE OR ALTER VIEW [dbo].[VParts_Semi_Finish_Stock_Shelfwise]
AS

SELECT T1.*,VStoreShelfs.StoreName,VStoreShelfs.ShelfNo,VStoreShelfs.RackNo FROM (

SELECT        ItemID_Part, Shelf_RefID, SUM(NetQty) AS NetQty
FROM            dbo.VP_P_P_Move_To_Semi_Finish_Placement
GROUP BY ItemID_Part, Shelf_RefID) T1

INNER JOIN VStoreShelfs ON T1.Shelf_RefID=VStoreShelfs.EntryID
GO

-- Object: dbo.[VParts_Semi_Finish_Stock] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Semi_Finish_Stock
CREATE OR ALTER VIEW [dbo].[VParts_Semi_Finish_Stock]
AS
SELECT        ItemID_Part, SUM(NetQty) AS NetQty
FROM            dbo.VParts_Semi_Finish_Stock_Shelfwise
GROUP BY ItemID_Part
GO

-- Object: dbo.[VParts_Work_Order_Items_Parts_Adjustment_LeftProcess] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Work_Order_Items_Parts_Adjustment_LeftProcess
CREATE OR ALTER VIEW [dbo].[VParts_Work_Order_Items_Parts_Adjustment_LeftProcess]
AS
SELECT        TOP (100) PERCENT dbo.Parts_Work_Order_Items_Parts.EntryID, dbo.Parts_Work_Order_Items_Parts.ItemID_Part, ISNULL(dbo.Parts_Work_Order_Items_Parts.Production_Qty, 0) AS Part_ProductionQty, 
                         ISNULL(T1.P_P_P_M_T_P_RefID, 0) AS P_P_P_M_T_P_RefID, ISNULL(T1.MINEntryID, 0) AS MINEntryID, ISNULL(T1.AdjQty, 0) AS AdjQty, 
						 T1.ProcessID AS Adjustd_ProcessID, dbo.ItemProcesses.ItemID, dbo.ItemProcesses.SNO, 
                         dbo.ItemProcesses.ProcessID, dbo.Processes.Description AS ProcessName, ItemProcesses_1.SNO AS PSSno
FROM            dbo.Parts_Work_Order_Items_Parts LEFT OUTER JOIN
                             (SELECT        P_W_O_I_P_RefID, MIN(ProcessID) AS ProcessID, MIN(P_P_P_M_T_P_RefID) AS P_P_P_M_T_P_RefID, SUM(Qty) AS AdjQty, MIN(EntryID) AS MINEntryID
                               FROM            dbo.Parts_Production_Processwise
                               WHERE        (ISNULL(P_P_P_M_T_P_RefID, 0) > 0)
                               GROUP BY P_W_O_I_P_RefID) AS T1 ON dbo.Parts_Work_Order_Items_Parts.EntryID = T1.P_W_O_I_P_RefID INNER JOIN
                         dbo.ItemProcesses AS ItemProcesses_1 ON dbo.Parts_Work_Order_Items_Parts.ItemID_Part = ItemProcesses_1.ItemID AND T1.ProcessID = ItemProcesses_1.ProcessID INNER JOIN
                         dbo.ItemProcesses ON dbo.Parts_Work_Order_Items_Parts.ItemID_Part = dbo.ItemProcesses.ItemID 
						 AND dbo.ItemProcesses.SNO >= ItemProcesses_1.SNO INNER JOIN
                         dbo.Processes ON dbo.ItemProcesses.ProcessID = dbo.Processes.ProcessID
ORDER BY PSSno
GO

-- Object: dbo.[VParts_Work_Order_Items_Parts_OLd] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VParts_Work_Order_Items_Parts_Old
CREATE OR ALTER VIEW [dbo].[VParts_Work_Order_Items_Parts_OLd]
AS
--SELECT        T1.EntryID, T1.PWOI_RefID, T1.ItemID_Part, T1.Production_Qty, 
--T1.Parts_Type, T1.PVG_RefID, T2.PWO_RefID, T2.FOI_RefID, T3.CustCode, T3.OrderNo, T3.DT, T3.DT_Promise
--				,T2.ItemID_Main AS ItemID,FCustomerOrders.InternalRefNo,Items.ItemName,
--				CASE WHEN T1.PVG_RefID >0 then
--					ISNULL(Items_Parts_Details.Qty,0) 
--				ELSE
--					ISNULL(T4.Qty,0) 
--				END 
--				AS PartQty,
--				ISNULL(TAdj.TotalAdj,0) AS TotalAdj,ISNULL(TSF_Open.TotalSF_Open,0) AS TotalSF_Open,
--				PartsVariableGroups.GroupName,ItemParts.ItemName AS ItemName_Part,T2.ItemID_Main,
--				ISNULL(TPro.TotalDone,0) AS TotalDone,
--				ISNULL(TSF_Open.TotalSF_Open,0)-ISNULL(TAdj.TotalAdj,0) AS TotalSF_Balance,
--				ISNULL(TMTP.TotalMTP_Qty,0) AS TotalMTP_Qty,
--				ISNULL(TSF_Open.TotalSF_Open,0)-ISNULL(TMTP.TotalMTP_Qty,0) AS StockBalance_SF,
--				ISNULL(T1.Production_Qty,0)-ISNULL(TAdj.TotalAdj,0)-(ISNULL(TFSA.Finished_Stock_Adj_Qty,0)*T4.Qty) AS ProductionQty
--				,T4.Qty AS Parts_Qty_Ratio
--				,ISNULL(TFSA.Finished_Stock_Adj_Qty,0) AS Finished_Stock_Adj_Qty,
--				ISNULL(T_T_Process.TotalProcess,0) AS TotalProcess
--				--,ISNULL(TProduction.ProcessID,ItemProcess.ProcessID) 
--				,0 AS ProcessID,
--				--ISNULL(TProduction.ProcessName,ItemProcess.ProcessName) 
--				'' AS ProcessName
--FROM            dbo.Parts_Work_Order_Items_Parts AS T1 INNER JOIN
--                         dbo.Parts_Work_Order_Items AS T2 ON T1.PWOI_RefID = T2.EntryID INNER JOIN
--                         dbo.Parts_Work_Order AS T3 ON T2.PWO_RefID = T3.EntryID
--						 INNER JOIN FCustomerOrders ON T3.OrderNo=FCustomerOrders.OrderNo
--						 INNER JOIN Items ON T2.ItemID_Main=Items.ItemID
--						 LEFT OUTER JOIN PartsVariableGroups ON T1.PVG_RefID=PartsVariableGroups.EntryID
--						 LEFT OUTER JOIN PartsVariableGroups_Items ON PartsVariableGroups.EntryID=PartsVariableGroups_Items.PVG_RefID 
--						 AND T1.ItemID_Part=PartsVariableGroups_Items.ItemID
--						 LEFT OUTER JOIN Items_Parts_Details ON PartsVariableGroups.EntryID=Items_Parts_Details.PVG_RefID
--						 AND T2.ItemID_Main=Items_Parts_Details.ItemID
--						LEFT OUTER JOIN Items_Parts_Details 
--						T4 ON T1.ItemID_Part=T4.ItemID_Part
--						AND T2.ItemID_Main=T4.ItemID
--						LEFT OUTER JOIN 
--						(SELECT PWOIP_RefID,SUM(Qty) AS TotalAdj FROM P_P_P_Move_To_Production GROUP BY P_P_P_Move_To_Production.PWOIP_RefID) TAdj ON
--						--(SELECT ItemID_Part,SUM(Qty) AS TotalAdj FROM P_P_P_Move_To_Production INNER JOIN 
--						--Parts_Work_Order_Items_Parts ON P_P_P_Move_To_Production.PWOIP_RefID=Parts_Work_Order_Items_Parts.EntryID	
--						--GROUP BY ItemID_Part) TAdj ON
--						--T1.ItemID_Part=TAdj.ItemID_Part
--						T1.EntryID=TAdj.PWOIP_RefID 
						
--						LEFT OUTER JOIN 
--						(SELECt ItemID_Part_SF,SUM(P_P_P_Move_To_Semi_Finish.Qty) AS TotalSF_Open FROM P_P_P_Move_To_Semi_Finish 
--						INNER JOIN Parts_Production_Processwise ON
--						P_P_P_Move_To_Semi_Finish.P_P_P_RefID=Parts_Production_Processwise.EntryID
--						WHERE Opening=1
--						GROUP BY ItemID_Part_SF) TSF_Open ON
--						T1.ItemID_Part =TSF_Open.ItemID_Part_SF
--						LEFT OUTER JOIN 
--						(SELECT Parts_Work_Order_Items_Parts.ItemID_Part,SUM(Qty) AS TotalMTP_Qty FROM P_P_P_Move_To_Production INNER JOIN 
--						Parts_Work_Order_Items_Parts ON P_P_P_Move_To_Production.PWOIP_RefID=Parts_Work_Order_Items_Parts.EntryID
--						GROUP BY Parts_Work_Order_Items_Parts.ItemID_Part) TMTP ON 
--						T1.ItemID_Part=TMTP.ItemID_Part

--						LEFT OUTER JOIN Items AS ItemParts ON T1.ItemID_Part=ItemParts.ItemID
--						LEFT OUTER JOIN (SELECT P_W_O_I_P_RefID,SUM(Qty) AS TotalDone FROM Parts_Production_Association 
--						GROUP BY P_W_O_I_P_RefID) TPro ON
--						T1.EntryID=TPro.P_W_O_I_P_RefID
--						LEFT OUTER JOIN (SELECT PWOI_RefID,SUM(Qty) AS Finished_Stock_Adj_Qty FROM P_M_I_W_O_I_Adjustment GROUP BY PWOI_RefID) TFSA ON T1.PWOI_RefID=TFSA.PWOI_RefID
--						LEFT OUTER JOIN 
--						(SELECT ItemID,COUNT(*) AS TotalProcess From ItemProcesses GROUP BY ItemID) T_T_Process ON 
--						T1.ItemID_Part=T_T_Process.ItemID
--						--LEFT OUTER JOIN
--						--(SELECT P_W_O_I_P_RefID,OrderNo,ItemID,ItemID_Part From VParts_Production_Processwise GROUP BY ItemID) TProduction ON 
--						--T1.ItemID_Part=T_T_Process.ItemID
						
--						LEFT OUTER JOIN 
--						--(SELECT ItemID,ProcessID From ItemProcesses WHERE SNO IN (SELECT MIN (SNO) FROM ItemProcesses GROUP BY ItemID) GROUP BY ItemID) T_T_Process ON 
--						(SELECT ItemID,ItemProcesses.ProcessID,Processes.Description AS ProcessName From ItemProcesses 
--						INNER JOIN Processes ON ItemProcesses.ProcessID=Processes.ProcessID WHERE ItemProcesses.SNO=1) ItemProcess ON 
--						T1.ItemID_Part=ItemProcess.ItemID
						
--						--LEFT OUTER JOIN 
--						--(SELECT ItemID_Part,P_W_O_I_P_RefID,ProcessID,ProcessName,ProcessName_Next,SUM(Qty) AS ProductionQty From VParts_Production_Processwise 
--						--WHERE ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1
--						--AND EntryID IN (SELECT MAX(EntryID) FROM VParts_Production_Processwise GROUP BY ItemID_Part) 
--						--GROUP BY ItemID_Part,P_W_O_I_P_RefID,ProcessID,ProcessName,ProcessName_Next) TProduction ON 
--						--T1.ItemID_Part=TProduction.ItemID_Part
--						--AND T1.EntryID=TProduction.P_W_O_I_P_RefID


SELECT  T1.EntryID, T1.PWOI_RefID, T1.ItemID_Part, T1.Production_Qty, 
		T1.Parts_Type, T1.PVG_RefID, T2.PWO_RefID, T2.FOI_RefID, T3.CustCode, T3.OrderNo, T3.DT, T3.DT_Promise
		,T2.ItemID_Main AS ItemID,FCustomerOrders.InternalRefNo,Items.ItemName,
		CASE WHEN T1.PVG_RefID >0 then
			ISNULL(Items_Parts_Details.Qty,0) 
		ELSE
			ISNULL(T4.Qty,0) 
		END 
		AS PartQty,
		ISNULL(TAdj.TotalAdj,0) AS TotalAdj,ISNULL(TSF_Open.TotalSF_Open,0) AS TotalSF_Open,
		PartsVariableGroups.GroupName,ItemParts.ItemName AS ItemName_Part,T2.ItemID_Main,
		ISNULL(TPro.TotalDone,0) AS TotalDone,
		ISNULL(TSF_Open.TotalSF_Open,0)-ISNULL(TAdj.TotalAdj,0) AS TotalSF_Balance,
		ISNULL(TMTP.TotalMTP_Qty,0) AS TotalMTP_Qty,
		ISNULL(TSF_Open.TotalSF_Open,0)-ISNULL(TMTP.TotalMTP_Qty,0) AS StockBalance_SF,
		ISNULL(T1.Production_Qty,0)-ISNULL(TAdj.TotalAdj,0)-(ISNULL(TFSA.Finished_Stock_Adj_Qty,0)*T4.Qty) AS ProductionQty
		,T4.Qty AS Parts_Qty_Ratio
		,ISNULL(TFSA.Finished_Stock_Adj_Qty,0) AS Finished_Stock_Adj_Qty,
		ISNULL(T_T_Process.TotalProcess,0) AS TotalProcess
		,ISNULL(TProduction.ProcessID,ItemProcess.ProcessID)  AS ProcessID,
		ISNULL(TProduction.ProcessName,ItemProcess.ProcessName)  AS ProcessName
		,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNP.NextProcessID ELSE TNextP.ProcessID_New END AS NextProcessID
		,CASE WHEN TNextP.P_P_P_RefID IS NULL THEN TNPDetail.Description ELSE TNextPDetail.Description END AS ProcessName_Next,
		TProduction_QC.ProcessName AS ProcessName_QC,ISNULL(TProduction_QC.FORQC,0) AS QCDashBoard,ISNULL(TProduction.EntryID,0) AS P_P_P_RefID ,
		ISNULL(TDone_Process.DoneProcess,0) AS DoneProcess,ISNULL(TPrv_Done.ProcessName,'') AS ProcessName_Last,
		ISNULL(TSF_Store.TotalSF_StoreQty,0) AS PartSF_StoreQty
		--,ISNULL(TAdjusted.TotlAdjusted,0) AS AAdjustQty
		--,ISNULL(TInHand.AAdjustQty,0)-ISNULL(TAdjusted.TotlAdjusted,0) AS StockInHand
		,ISNULL(dbo.F_Parts_StockQty(T1.ItemID_Part),0) AS InHand
		,ISNULL(dbo.F_Parts_Stock_Adjusted(T1.EntryID),0) AS lAlreadyAdjQty
	
FROM    dbo.Parts_Work_Order_Items_Parts AS T1 INNER JOIN
                         dbo.Parts_Work_Order_Items AS T2 ON T1.PWOI_RefID = T2.EntryID INNER JOIN
                         dbo.Parts_Work_Order AS T3 ON T2.PWO_RefID = T3.EntryID
						 INNER JOIN FCustomerOrders ON T3.OrderNo=FCustomerOrders.OrderNo
						 INNER JOIN Items ON T2.ItemID_Main=Items.ItemID
						 LEFT OUTER JOIN PartsVariableGroups ON T1.PVG_RefID=PartsVariableGroups.EntryID
						 LEFT OUTER JOIN PartsVariableGroups_Items ON PartsVariableGroups.EntryID=PartsVariableGroups_Items.PVG_RefID 
						 AND T1.ItemID_Part=PartsVariableGroups_Items.ItemID
						 LEFT OUTER JOIN Items_Parts_Details ON PartsVariableGroups.EntryID=Items_Parts_Details.PVG_RefID
						 AND T2.ItemID_Main=Items_Parts_Details.ItemID
						LEFT OUTER JOIN Items_Parts_Details 
						T4 ON T1.ItemID_Part=T4.ItemID_Part
						AND T2.ItemID_Main=T4.ItemID
						LEFT OUTER JOIN 
						(SELECT PWOIP_RefID,SUM(Qty) AS TotalAdj FROM P_P_P_Move_To_Production GROUP BY P_P_P_Move_To_Production.PWOIP_RefID) TAdj ON
						--(SELECT ItemID_Part,SUM(Qty) AS TotalAdj FROM P_P_P_Move_To_Production INNER JOIN 
						--Parts_Work_Order_Items_Parts ON P_P_P_Move_To_Production.PWOIP_RefID=Parts_Work_Order_Items_Parts.EntryID	
						--GROUP BY ItemID_Part) TAdj ON
						--T1.ItemID_Part=TAdj.ItemID_Part
						T1.EntryID=TAdj.PWOIP_RefID 
						
						LEFT OUTER JOIN 
						(SELECt ItemID_Part_SF,SUM(P_P_P_Move_To_Semi_Finish.Qty) AS TotalSF_Open FROM P_P_P_Move_To_Semi_Finish 
						INNER JOIN Parts_Production_Processwise ON
						P_P_P_Move_To_Semi_Finish.P_P_P_RefID=Parts_Production_Processwise.EntryID
						WHERE Opening=1
						GROUP BY ItemID_Part_SF) TSF_Open ON
						T1.ItemID_Part =TSF_Open.ItemID_Part_SF
						LEFT OUTER JOIN 
						(SELECT Parts_Work_Order_Items_Parts.ItemID_Part,SUM(Qty) AS TotalMTP_Qty FROM P_P_P_Move_To_Production INNER JOIN 
						Parts_Work_Order_Items_Parts ON P_P_P_Move_To_Production.PWOIP_RefID=Parts_Work_Order_Items_Parts.EntryID
						GROUP BY Parts_Work_Order_Items_Parts.ItemID_Part) TMTP ON 
						T1.ItemID_Part=TMTP.ItemID_Part

						LEFT OUTER JOIN Items AS ItemParts ON T1.ItemID_Part=ItemParts.ItemID
						LEFT OUTER JOIN (SELECT P_W_O_I_P_RefID,SUM(Qty) AS TotalDone FROM Parts_Production_Association 
						GROUP BY P_W_O_I_P_RefID) TPro ON
						T1.EntryID=TPro.P_W_O_I_P_RefID
						LEFT OUTER JOIN (SELECT PWOI_RefID,SUM(Qty) AS Finished_Stock_Adj_Qty FROM P_M_I_W_O_I_Adjustment GROUP BY PWOI_RefID) TFSA ON T1.PWOI_RefID=TFSA.PWOI_RefID
						LEFT OUTER JOIN 
						(SELECT ItemID,COUNT(*) AS TotalProcess From ItemProcesses GROUP BY ItemID) T_T_Process ON 
						T1.ItemID_Part=T_T_Process.ItemID
						--LEFT OUTER JOIN
						--(SELECT P_W_O_I_P_RefID,OrderNo,ItemID,ItemID_Part From VParts_Production_Processwise GROUP BY ItemID) TProduction ON 
						--T1.ItemID_Part=T_T_Process.ItemID
						
						LEFT OUTER JOIN 
						--(SELECT ItemID,ProcessID From ItemProcesses WHERE SNO IN (SELECT MIN (SNO) FROM ItemProcesses GROUP BY ItemID) GROUP BY ItemID) T_T_Process ON 
						(SELECT ItemID,ItemProcesses.ProcessID,Processes.Description AS ProcessName From ItemProcesses 
						INNER JOIN Processes ON ItemProcesses.ProcessID=Processes.ProcessID WHERE ItemProcesses.SNO=1) ItemProcess ON 
						T1.ItemID_Part=ItemProcess.ItemID
						
						--LEFT OUTER JOIN 
						--(SELECT ItemID_Part,P_W_O_I_P_RefID,ProcessID,ProcessName,ProcessName_Next,SUM(Qty) AS ProductionQty From VParts_Production_Processwise 
						--WHERE ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1
						--AND EntryID IN (SELECT MAX(EntryID) FROM VParts_Production_Processwise GROUP BY ItemID_Part) 
						--GROUP BY ItemID_Part,P_W_O_I_P_RefID,ProcessID,ProcessName,ProcessName_Next) TProduction ON 
						--T1.ItemID_Part=TProduction.ItemID_Part
						--AND T1.EntryID=TProduction.P_W_O_I_P_RefID
						LEFT OUTER JOIN 
						(SELECT Parts_Production_Processwise.EntryID,Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description AS ProcessName,
						SUM(Parts_Production_Processwise.Qty) AS ProductionQty FROM Parts_Production_Processwise 
						INNER JOIN Processes ON Parts_Production_Processwise.ProcessID=Processes.ProcessID
						WHERE Parts_Production_Processwise.EntryID IN (SELECT MAX(Parts_Production_Processwise.EntryID) FROM Parts_Production_Processwise 
						INNER JOIN Parts_Work_Order_Items_Parts ON Parts_Production_Processwise.P_W_O_I_P_RefID=Parts_Work_Order_Items_Parts.EntryID
						GROUP BY P_W_O_I_P_RefID)
						GROUP BY Parts_Production_Processwise.EntryID,Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description) TProduction ON 
						T1.EntryID=TProduction.P_W_O_I_P_RefID


						LEFT OUTER JOIN 
						(SELECT Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description AS ProcessName,
						COUNT(*) AS FORQC FROM Parts_Production_Processwise 
						INNER JOIN Processes ON Parts_Production_Processwise.ProcessID=Processes.ProcessID
						WHERE Parts_Production_Processwise.EntryID IN (SELECT MAX(Parts_Production_Processwise.EntryID) FROM Parts_Production_Processwise 
						INNER JOIN Parts_Work_Order_Items_Parts ON Parts_Production_Processwise.P_W_O_I_P_RefID=Parts_Work_Order_Items_Parts.EntryID
						GROUP BY ItemID_Part)
						AND ISNULL(Forward,0)=0 AND ISNULL(Accepted,0)=1 AND ISNULL(Accepted_Next,0)=0
						GROUP BY Parts_Production_Processwise.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,Processes.Description) TProduction_QC ON 
						T1.EntryID=TProduction_QC.P_W_O_I_P_RefID

						LEFT JOIN
                         ItemProcesses ON ItemProcess.ProcessID = ItemProcesses.ProcessID AND T1.ItemID_Part = ItemProcesses.ItemID 

						 OUTER APPLY
                         (SELECT        TOP 1 IPN.ProcessID AS NextProcessID
                         FROM            ItemProcesses IPN
                         WHERE        T1.ItemID_Part = IPN.ItemID AND IPN.SNo > ItemProcesses.SNo ORDER BY IPN.SNo) TNP LEFT JOIN --INNER JOIN
                         Processes ON TProduction.ProcessID = Processes.ProcessID
						 
						 LEFT JOIN (SELECT P_P_P_RefID,ProcessID_New FROM (
						SELECT P_P_P_RefID,ProcessID_New,ROW_NUMBER() OVER(Partition BY P_P_P_RefID ORDER BY EntryID DESC) 
						AS RowNo FROM P_P_P_Skip_Process) T1 WHERE RowNo=1) TNextP ON TProduction.EntryID=TNextP.P_P_P_RefID

						LEFT JOIN
                         Processes TNPDetail ON TNP.NextProcessID = TNPDetail.ProcessID
						LEFT JOIN Processes TNextPDetail ON TNextP.ProcessID_New=TNextPDetail.ProcessID

						LEFT OUTER JOIN 
						(SELECT P_W_O_I_P_RefID,COUNT(*) AS DoneProcess FROM Parts_Production_Processwise 
						--WHERE ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1 GROUP BY P_W_O_I_P_RefID) TDone_Process
						WHERE ISNULL(Accepted,0)=1 AND ISNULL(DTEntry,'')<>'' GROUP BY P_W_O_I_P_RefID) TDone_Process
						ON T1.EntryID=TDone_Process.P_W_O_I_P_RefID

						LEFT OUTER JOIN 
						(SELECT P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,TP.Description AS ProcessName FROM Parts_Production_Processwise 
						INNER JOIN Processes TP ON Parts_Production_Processwise.ProcessID=TP.ProcessID
						WHERE EntryID IN (SELECt MAX(EntryID) FROM Parts_Production_Processwise WHERE 
						--ISNULL(Accepted,0)=1 AND ISNULL(Accepted_QC,0)=1 AND ISNULL(Accepted_Next,0)=1 GROUP BY P_W_O_I_P_RefID)) TPrv_Done ON 
						ISNULL(Accepted,0)=1 AND ISNULL(DTEntry,'')<>'' GROUP BY P_W_O_I_P_RefID)) TPrv_Done ON 
						T1.EntryID=TPrv_Done.P_W_O_I_P_RefID

						LEFT OUTER JOIN 
						(SELECt Parts_Production_Processwise.P_W_O_I_P_RefID,SUM(P_P_P_Move_To_Semi_Finish.Qty) AS TotalSF_StoreQty FROM P_P_P_Move_To_Semi_Finish 
						INNER JOIN Parts_Production_Processwise ON
						P_P_P_Move_To_Semi_Finish.P_P_P_RefID=Parts_Production_Processwise.EntryID
						WHERE Opening=0
						GROUP BY P_W_O_I_P_RefID) TSF_Store ON
						T1.EntryID =TSF_Store.P_W_O_I_P_RefID

						--LEFT OUTER JOIN 
						--(SELECT Parts_Production_Processwise.ItemID_Part_SF,SUM(Parts_Production_Processwise.Qty) AS AAdjustQty FROM P_P_P_Move_To_Semi_Finish INNER JOIN 
						--Parts_Production_Processwise ON P_P_P_Move_To_Semi_Finish.P_P_P_RefID=Parts_Production_Processwise.EntryID
						--WHERE P_P_P_Move_To_Semi_Finish.Opening=1
						--GROUP BY ItemID_Part_SF) TInHand ON 
						--T1.ItemID_Part=TInHand.ItemID_Part_SF

						--LEFT OUTER JOIN 
						--(SELECT PWOIP_RefID,SUM(P_P_P_Move_To_Production_Detail.Qty) AS TotlAdjusted FROM P_P_P_Move_To_Production INNER JOIN P_P_P_Move_To_Production_Detail ON 
						--P_P_P_Move_To_Production.EntryID=P_P_P_Move_To_Production_Detail.P_P_P_MTP_RefID
						--GROUP BY PWOIP_RefID) TAdjusted ON 
						--T1.EntryID=TAdjusted.PWOIP_RefID
GO

-- Object: dbo.[VPartsVariableGroups_Items] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VPartsVariableGroups_Items
CREATE OR ALTER VIEW [dbo].[VPartsVariableGroups_Items]
AS
SELECT        dbo.PartsVariableGroups.GroupName, dbo.PartsVariableGroups_Items.PVG_RefID, dbo.PartsVariableGroups_Items.ItemID, dbo.PartsVariableGroups_Items.Qty, dbo.VItems.ItemName, 
                         dbo.PartsVariableGroups_Items.EntryID
FROM            dbo.PartsVariableGroups INNER JOIN
                         dbo.PartsVariableGroups_Items ON dbo.PartsVariableGroups.EntryID = dbo.PartsVariableGroups_Items.PVG_RefID INNER JOIN
                         dbo.VItems ON dbo.PartsVariableGroups_Items.ItemID = dbo.VItems.ItemID
GO

-- Object: dbo.[VPaySlip] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VPaySlip]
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

-- Object: dbo.[VProcesses] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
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
GO

-- Object: dbo.[VRawMaterialIssuanceList] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VRawMaterialIssuanceList]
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

-- Object: dbo.[VRM_Parts] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- View: dbo.VRM_Parts
CREATE OR ALTER VIEW [dbo].[VRM_Parts]
AS
SELECT        ISNULL(dbo.VRMAvgRate.AvgRate, 0) AS AvgRate, dbo.RMGroups.Description AS GroupName, dbo.RMGroups.GrpColor AS GroupColor, dbo.RM.RMID, dbo.RM.GroupID, dbo.RM.RMID1, dbo.RM.RMName, dbo.RM.Unit, 
                         dbo.RM.RMSize, dbo.RM.SizeUnit, dbo.RM.Rate, dbo.RM.RMUsage, dbo.RM.AssetAccNo, dbo.RM.SaleAccNo, dbo.RM.SRTAccNo, dbo.RM.InActive, dbo.RM.ReorderPoint, dbo.RM.MinLevel, dbo.RM.MaxLevel, 
                         dbo.RM.OpeningStock, dbo.RM.Description, dbo.RM.MaterialCode, dbo.RM.TechnicalDrawing, dbo.RM.Pic, dbo.RM.AnnealingStock, dbo.RM.MachiningStock, dbo.RM.MakerRate, dbo.RM.UrduName, Tab1.QtyInStock, 
                         dbo.RM.RequiresMaleGrinding, dbo.RM.MaleGrindingStock, 
						 dbo.RMGroupIDsForForging.Group_ID AS ForgingGroupID, Tab1.SheetsInStock, dbo.RM.Returnable, dbo.RM.Item_Catalog_Type,
						 
						 ISNULL(CAST(RM.RMSize AS REAL),0) AS ConversionSize
FROM            dbo.RM LEFT OUTER JOIN
                         dbo.RMGroupIDsForForging ON dbo.RM.GroupID = dbo.RMGroupIDsForForging.Group_ID LEFT OUTER JOIN
                         dbo.RMGroups ON dbo.RM.GroupID = dbo.RMGroups.ID LEFT OUTER JOIN
                         dbo.VRMAvgRate ON dbo.RM.RMID = dbo.VRMAvgRate.RMID LEFT OUTER JOIN
                             (SELECT        MaterialID, SUM(QtyPlaced - QtyIssued) AS QtyInStock, SUM(ISNULL(SheetsPlaced, 0) - ISNULL(SheetsIssued, 0)) AS SheetsInStock
                               FROM            dbo.VMaterialLocationWiseStatus
                               GROUP BY MaterialID) AS Tab1 ON dbo.RM.RMID1 = Tab1.MaterialID
				WHERE dbo.RM.Item_Catalog_Type=1
GO

-- Object: dbo.[VRMWithRMOpenPOs] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VrptCustomInvoiceDetail] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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
         ,dbo.ForeignCustomers.ShowCustomerRef,dbo.ForeignCustomers.ShowCustomerRef_Code
         ,dbo.CustomInvoice.Gate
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

-- Object: dbo.[VrptOrders] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VrptOrders]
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

-- Object: dbo.[VrptOrders_ForProduction_Simple] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VRunningLots_POI] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VRunningLots_POI_Old] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VRunningLots_POI_Old]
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

-- Object: dbo.[VRunningLots_Simple_WPP] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VRunningLots_StockOrder] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW dbo.VRunningLots_StockOrder
AS
SELECT     OrderNo, ItemCode, RunningQty
FROM        dbo.VRunningLots_Summary
WHERE     (OrderNo IN ('Stock-Order', 'Stock-OrderIss'))
GO

-- Object: dbo.[VSalariedEmps] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO


CREATE OR ALTER VIEW [dbo].[VSalariedEmps]
AS
SELECT     
dbo.Employees.empid, dbo.Employees.deptid, 
                      dbo.Employees.name, dbo.Employees.EmpType, 
dbo.VEmpSettings.AbsAllowed, dbo.VEmpSettings.TimeAllowed, dbo.VEmpSettings.NTimes, dbo.VEmpSettings.OverTime, dbo.VSalTaxes.Deduction, 
                      dbo.VEmpSettings.ShortTermPer, dbo.VEmpSettings.AdvSalPer, dbo.VEmpSettings.TotalAbsAllowed AS WeeklyAbs, dbo.VEmpSettings.EnterTime, 
                      dbo.VEmpSettings.ExitTime, dbo.VEmpSettings.BGHoliday, dbo.VEmpSettings.AGHoliday, dbo.VEmpSettings.BPHoliday, dbo.VEmpSettings.APHoliday, 
                      dbo.VEmpSettings.LongTermTime, dbo.VEmpSettings.LongTermLimit, dbo.VEmpSettings.SocialAmt, dbo.VEmpSettings.WorkingHrs, dbo.VEmpSettings.DeductAbsents, 
                      dbo.VEmpSettings.DeductLHrs, ISNULL(dbo.Employees.MinQty, 0) / 8 AS QtyPerHour, F_EmpMinSalary.EmpMinSalary, dbo.VEmpSettings.EmpAttCat_RefID, 
                      dbo.VEmpSettings.DeductionSpecialAbsents, dbo.VEmpSettings.OverTimePaid, dbo.VEmpSettings.OTRate, 
                      dbo.Employees.Rel, dbo.Employees.fname, dbo.Employees.dob, dbo.Employees.Religion, dbo.Employees.Age, 
                      dbo.Employees.sex, dbo.Employees.Address, dbo.Employees.NIC, dbo.Employees.NTN, dbo.Employees.Phone1, dbo.Employees.Phone2, 
                      dbo.Employees.Designation, dbo.Employees.refName, dbo.Employees.refFName, dbo.Employees.refPhone1, dbo.Employees.refphone2, dbo.Employees.refAddress, 
                      dbo.Employees.TempAddress, dbo.Employees.IdentityMark, dbo.Employees.lastEmpFirm, dbo.Employees.lastEmpDesig, dbo.Employees.lastempReason, 
                      dbo.Employees.JoinDate, dbo.Employees.retirement, dbo.Employees.Salary, dbo.Employees.PProfit, dbo.Employees.StartingSalary, dbo.Employees.oldage, 
                      dbo.Employees.social, dbo.Employees.taxPayee, dbo.Employees.remarks, dbo.Employees.GInfo, dbo.Employees.SocialNo, dbo.Employees.SocialSal, 
                      dbo.Employees.OldAgeNo, dbo.Employees.OldAgeSal, dbo.Employees.Status, dbo.Employees.Active, dbo.Employees.Bonus, dbo.Employees.DiscontinuedOn, 
                      dbo.Employees.Transport, dbo.Employees.ExemptSettings, dbo.Employees.EmployeeID, dbo.Employees.BloodGroup, dbo.Employees.ProcessID, 
                      dbo.Employees.BankPymt, dbo.Employees.ShowInExternal, dbo.Employees.EmergencyName, dbo.Employees.EmergencyFName, dbo.Employees.EmergencyPhone1, 
                      dbo.Employees.EmergencyPhone2, dbo.Employees.EmergencyAddress, dbo.Employees.OTByQty, dbo.Employees.MinQty, dbo.Employees.UnionFund, 
                      dbo.Employees.Lunch, dbo.Employees.TaxAmt, dbo.Employees.InsurableDT, dbo.Employees.ArmyRetired, dbo.Employees.EmpAccNo, dbo.Employees.PerPieceRate, 
                      dbo.Employees.Rate, dbo.Employees.MainContractorID, dbo.Employees.EntryDT, dbo.Employees.EmpIDVision, dbo.Employees.EmpIDOld, 
                      dbo.Employees.ProbationPeriod, dbo.Employees.FixAllowance, dbo.Employees.EOBIAmt, dbo.Employees.SocialSecurityAmt, dbo.Employees.EmpLunchAmt, 
                      dbo.Employees.BondPeriod, dbo.Employees.RelationWithCompEmp, dbo.Employees.RelativeEmpID, dbo.VEmpSettings.DeductionPercentage
FROM         dbo.Employees INNER JOIN
                      dbo.Departments ON dbo.Employees.deptid = dbo.Departments.deptid LEFT OUTER JOIN
                      dbo.F_EmpMinSalary() F_EmpMinSalary ON dbo.Employees.empid = F_EmpMinSalary.EmpID LEFT OUTER JOIN
                      dbo.VSalTaxes ON dbo.Employees.empid = dbo.VSalTaxes.empid LEFT OUTER JOIN
                      dbo.VEmpSettings ON dbo.Employees.empid = dbo.VEmpSettings.empid
WHERE     (ISNULL(dbo.Departments.TempDept, 0) = 0)
GO

-- Object: dbo.[VSFStockTransaction] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- ============================================================================
-- Fix VSFStockTransaction View: Ensure LotNo is populated for manual SF open receiving
-- Fallback to StockOrderOpening.LotNo_Manual when VendRcvdDetail.LotNo is null
-- ============================================================================
CREATE OR ALTER VIEW [dbo].[VSFStockTransaction]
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

-- Object: dbo.[VStockRcvd] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VStockLedger] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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
        vmi.IssNo AS TransactionID,
        vmi.DT AS TransactionDate,
        vmi.RMID1 AS MaterialID,
        'Issued to ' + ISNULL(vmi.IssdToEmpID, '') + CASE WHEN ISNULL(vmi.Remarks, '') <> '' THEN ' ' + vmi.Remarks ELSE '' END AS Description,
        CASE
            WHEN ISNULL(vmi.VO_OrderNo, '') <> '' THEN vmi.AccTitle
            WHEN ISNULL(vmi.IssdToEmpID, '') <> '' THEN vmi.EmpName
            ELSE COALESCE(NULLIF(LTRIM(RTRIM(vmi.VenderName)), ''), vm_direct.AccTitle, rmi.Vendor_AccNo)
        END AS Reference,
        -vmi.Qty AS Quantity,
        0 AS TransactionType,
        0 AS Rate,
        vmi.UserName,
        CASE WHEN vmi.VI_RefID = 0 THEN ISNULL(NULLIF(vmi.VO_OrderNo, ''), ISNULL(rmi.Vendor_PO_No, '')) ELSE vmi.RecieptID END AS RecieptID,
        CASE WHEN vmi.ForgingGroupID IS NOT NULL THEN CASE WHEN vmi.RequiresMaleGrinding = 1 THEN 3 ELSE 2 END ELSE 0 END AS IssuanceType,
        0 AS POIssuance,
        vmi.Sheets
    FROM dbo.VMaterialIssued vmi
    LEFT OUTER JOIN dbo.RawMaterialIssuance rmi
        ON rmi.IssNo = vmi.IssNo
    LEFT OUTER JOIN dbo.VVendersAndMakers vm_direct
        ON vm_direct.AccNo = rmi.Vendor_AccNo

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

-- Object: dbo.[VStockTransactions] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VStockTransactions]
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

-- Object: dbo.[VTransferredToReadyFinishLotsDetail] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VTransferredToReadyFinishLotsDetail]
AS
SELECT dbo.vendRcvdDetail.LotNo, dbo.TransferredToReadyFinishLotsDetail.Qty, dbo.TransferredToReadyFinishLotsDetail.EntryID, dbo.TransferredToReadyFinishLotsDetail.RefID, dbo.TransferredToReadyFinishLotsDetail.VRD_RefID, dbo.TransferredToReadyFinishLots.DT, dbo.TransferredToReadyFinishLots.UserName, dbo.TransferredToReadyFinishLots.MachineName, 
         dbo.vendRcvdDetail.ItemCode, dbo.TransferredToReadyFinishLots.ItemID, dbo.TransferredToReadyFinishLots.Remarks
         
		 ,VRcvItemsSimpleDetail_Placement.Shelf_RefID,VRcvItemsSimpleDetail_Placement.StoreName,VRcvItemsSimpleDetail_Placement.ShelfNo,VRcvItemsSimpleDetail_Placement.RackNo
FROM  dbo.TransferredToReadyFinishLots INNER JOIN
         dbo.TransferredToReadyFinishLotsDetail ON dbo.TransferredToReadyFinishLots.EntryID = dbo.TransferredToReadyFinishLotsDetail.RefID INNER JOIN
         dbo.vendRcvdDetail ON dbo.TransferredToReadyFinishLotsDetail.VRD_RefID = dbo.vendRcvdDetail.EntryID
         LEFT JOIN VRcvItemsSimpleDetail_Placement ON dbo.TransferredToReadyFinishLots.EntryID=VRcvItemsSimpleDetail_Placement.TTRFLD_RefID
GO

-- Object: dbo.[VVenderAdvancesShortDeduction] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VVenderAssItems] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVenderAssItems]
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

-- Object: dbo.[VVendIssued] (V)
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
                  ,TabValue.TotalOrderQty
FROM        dbo.VendIssued INNER JOIN
                  dbo.Items ON dbo.VendIssued.ItemID = dbo.Items.ItemID INNER JOIN
                  dbo.Processes ON dbo.VendIssued.ProcessID = dbo.Processes.ProcessID LEFT OUTER JOIN
                  dbo.Makers ON dbo.VendIssued.VendID = dbo.Makers.VendID LEFT OUTER JOIN
                  dbo.FCustomerOrders RIGHT OUTER JOIN
                      (SELECT     dbo.VVendIssdDetailWithValueWORcving.OrderNo, dbo.VVendIssdDetailWithValueWORcving.EntryID, dbo.VVendIssdDetailWithValueWORcving.RefID, dbo.VVendIssdDetailWithValueWORcving.ReWorkLot, 
                                         dbo.VVendIssdDetailWithValueWORcving.BookMarkEntryID, SUM(dbo.VVendIssdDetailWithValueWORcving.IssValue) AS TotalValue, SUM(dbo.VVendIssdDetailWithValueWORcving.IssQty) AS TotalIssQty, 
                                         MAX(dbo.VVendIssdDetailWithValueWORcving.LotNo) AS LotNo, SUM(TRcv.RcvRcvdQty) AS RcvdQty, MAX(TRcv.RcvDT) AS LastRcvDT
                                         ,dbo.VVendIssdDetailWithValueWORcving.Batch_No
                                         ,SUM(OrderQty) AS TotalOrderQty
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

-- Object: dbo.[VVendIssued_rpt] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VVendRcvdDetail_QC_Report_PIP] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER VIEW [dbo].[VVendRcvdDetail_QC_Report_PIP]
AS
SELECT dbo.VendRcvdDetail_QC_Report_PIP.VRD_RefID, dbo.VendRcvdDetail_QC_Report_PIP.PIP_RefID, dbo.VendRcvdDetail_QC_Report_PIP.DT, dbo.VendRcvdDetail_QC_Report_PIP.EmpID, dbo.VendRcvdDetail_QC_Report_PIP.Pieces, dbo.VendRcvdDetail_QC_Report_PIP.Remarks, dbo.VendRcvdDetail_QC_Report_PIP.Action, dbo.Process_Inspection_Points.Point_Description, 
         dbo.VEmp.name, dbo.VEmp.Designation, dbo.VEmp.DeptName
FROM  dbo.VendRcvdDetail_QC_Report_PIP INNER JOIN
         dbo.Process_Inspection_Points ON dbo.VendRcvdDetail_QC_Report_PIP.PIP_RefID = dbo.Process_Inspection_Points.EntryID LEFT OUTER JOIN
         dbo.VEmp ON dbo.VendRcvdDetail_QC_Report_PIP.EmpID = dbo.VEmp.empid
GO

-- Object: dbo.[VVendRcvdDetailWastageDetail] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER OFF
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
         (SELECT Rcvd_RefID, SUM(Rate) AS TotalRate FROM dbo.VMakerRepair GROUP BY Rcvd_RefID) AS MR ON dbo.VendRcvdDetailWastageDetail.VRD_RefID = MR.Rcvd_RefID;
GO

-- Object: dbo.[VVendReceivingList] (V)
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

-- Object: dbo.[VVisitors] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[vw_WorkflowApprovalHistory] (V)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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


/* =========================================================================
   SECTION 6C: STORED PROCEDURES (43)
   ========================================================================= */
-- Object: dbo.[DailyAttendanceStatus_SP] (P)
SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER OFF
GO




CREATE OR ALTER PROCEDURE [dbo].[DailyAttendanceStatus_SP](@DT AS DATETIME) AS

BEGIN
	SELECT @DT AS DT,VEmp.EmpID,Name,FName,Rel,DeptiD,DeptName,FirstInTime,SecondOutTime
		,CASE WHEN T1.EmpID IS NULL THEN 'Absent' ELSE 'Present' END AS AttendanceStatus,Designation 
		,VEmp.Social,VEmp.oldage
		FROM VEmp
		LEFT OUTER JOIN (SELECT EmpID,FirstInTime,SecondOutTime FROM VEmpTimes2 WHERE DT=@DT) T1 ON VEmp.EmpID=T1.EmpID
		WHERE Active=1 
END
GO

-- Object: dbo.[EmpGatePassSheet_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[EmployeeLoanBalanceReport_SP] (P)
SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER OFF
GO

CREATE OR ALTER PROCEDURE [dbo].[EmployeeLoanBalanceReport_SP] (@DT AS DATETIME,@InActive AS BIT) AS
SET @DT=CAST(CONVERT(VARCHAR(50),@DT,6) AS DATETIME)

SELECT     ISNULL(LT.LongTermBalance, 0) AS LongTermBalance, dbo.VEmp.deptid, dbo.VEmp.DeptName, dbo.VEmp.empid, dbo.VEmp.name, dbo.VEmp.fname, dbo.VEmp.dob, 
                      dbo.VEmp.Religion, dbo.VEmp.Age, dbo.VEmp.sex, dbo.VEmp.Address, dbo.VEmp.NIC, dbo.VEmp.NTN, dbo.VEmp.Phone1, dbo.VEmp.Phone2, dbo.VEmp.AbsAllowed, 
                      dbo.VEmp.TimeAllowed, dbo.VEmp.NTimes, dbo.VEmp.OverTime, dbo.VEmp.StartingSalary, dbo.VEmp.Salary, dbo.VEmp.PProfit, dbo.VEmp.Active, 
                      dbo.VEmp.EmpType, dbo.VEmp.DiscontinuedOn, dbo.VEmp.JoinDate, dbo.VEmp.Bonus, dbo.VEmp.Designation, dbo.VEmp.Rel, dbo.VEmp.Status, dbo.VEmp.Transport, 
                      dbo.VEmp.EnterTime, dbo.VEmp.ExitTime, dbo.VEmp.BGHoliday, dbo.VEmp.AGHoliday, dbo.VEmp.BPHoliday, dbo.VEmp.APHoliday, dbo.VEmp.Emp_ID, 
                      dbo.VEmp.LunchTime, dbo.VEmp.EmergencyName, dbo.VEmp.EmergencyFName, dbo.VEmp.EmergencyPhone1, dbo.VEmp.EmergencyPhone2, 
                      dbo.VEmp.EmergencyAddress, dbo.VEmp.BloodGroup, dbo.VEmp.OTByQty, dbo.VEmp.MinQty, dbo.VEmp.UnionFund, dbo.VEmp.Lunch, dbo.VEmp.social, 
                      dbo.VEmp.oldage, dbo.VEmp.SocialNo, dbo.VEmp.OldAgeNo, dbo.VEmp.InsurableDT, dbo.VEmp.ArmyRetired, dbo.VEmp.EmpAccNo, dbo.VEmp.BankPymt, 
                      dbo.VEmp.TempDept, dbo.VEmp.EmployeeID, dbo.VEmp.EmpPic, dbo.VEmp.PerPieceRate, dbo.VEmp.Rate, dbo.VEmp.EmpMinSalary, dbo.VEmp.EmpIDOld, 
                      dbo.VEmp.ProbationPeriod, dbo.VEmp.EmpAttCat_RefID, dbo.VEmp.ExemptSettings, dbo.VEmp.TempEmp, dbo.VEmp.intGuarantorId,STLoan,strFullName,strAddress,LTLoanDed
                      
FROM         dbo.VEmp LEFT OUTER JOIN GuarantorList_Imported ON VEmp.intGuarantorId=GuarantorList_Imported.intGuarantorId
LEFT OUTER JOIN
                          (SELECT     EmpID, SUM(amount) AS LongTermBalance
                            FROM          VLongTermLoans WHERE DT<=@DT
                            GROUP BY EmpID) LT ON dbo.VEmp.empid = LT.EmpID 
		--LEFT OUTER JOIN (SELECT EmpID,SUM(Amount) AS STLoan FROM Advances WHERE MONTH(DT)=MONTH(@DT) AND YEAR(DT)=YEAR(@DT) GROUP BY EmpID) TShortTerm ON VEmp.EmpID=TShortTerm.EmpID
		LEFT OUTER JOIN (SELECT EmpID,SUM(Amount) AS STLoan FROM Advances WHERE DT<=@DT AND Cleared=0 AND Type=0 GROUP BY EmpID) TShortTerm ON VEmp.EmpID=TShortTerm.EmpID
		LEFT OUTER JOIN (SELECT EmpID,DAmount AS LTLoanDed FROM Advances WHERE EntryID IN(SELECT MAX(EntryID) FROM Advances WHERE Type=1 GROUP BY EmpID)) TMonthlyDed ON VEmp.EmpID=TMonthlyDed.EmpID
	WHERE (Active=0 OR @InActive=0)
GO

-- Object: dbo.[Employees_Targets_Report_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[Employees_Targets_Report_SP](@DTFrom DATETIME,@DTTo DATETIME)
	
AS
BEGIN
	
	SET NOCOUNT ON;
	
	SELECT T2.*,EmpDailyTargets.Qty AS TargetQty FROM EmpDailyTargets INNER JOIN (
	SELECT T1.EmpID,VEmp.Name,VEmp.Designation,VEmp.DeptName,T1.ProcessID,T1.GroupID,T1.RcvdQty
	,ItemGroups.Description AS ItemGroup,Processes.Description AS Process,T1.OverTime
	,dbo.VEmp.oldage,dbo.VEmp.Social
	FROM (
	SELECT EmpID,ProcessID,GroupID,OverTime,SUM(RcvdQty) AS RcvdQty
			--,SUM(CASE WHEN OverTime=0 THEN RcvdQty ELSE 0 END) AS RcvdQty
			--,SUM(CASE WHEN OverTime=1 THEN RcvdQty ELSE 0 END) AS RcvdQty_OverTime

	FROM VVendRcvdDetail_Simple INNER JOIN VendReceived_Employees ON VendReceived_Employees.VR_RefID=VVendRcvdDetail_Simple.RefID
	WHERE VVendRcvdDetail_Simple.DT BETWEEN @DTFrom AND @DTTo
	GROUP BY EmpID,ProcessID,GroupID,OverTime) T1 
	INNER JOIN VEmp ON T1.EmpID=VEmp.EmpID
	INNER JOIN ItemGroups ON ItemGroups.ID=T1.GroupID
	INNER JOIN Processes ON T1.ProcessID=Processes.ProcessID) T2 ON
	T2.EmpID=EmpDailyTargets.EmpID AND T2.GroupID=EmpDailyTargets.GroupID AND T2.ProcessID=EmpDailyTargets.ProcessID AND T2.OverTime=EmpDailyTargets.OverTime
    
END
GO

-- Object: dbo.[Financial_Budgeting_Report_Glance] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[FinancialBudgeting_Expenses_Report_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[FinancialBudgeting_Expenses_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[FinancialBudgeting_Monthwise_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[FinancialBudgeting_Report_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[InsertChequeDetails_SP] (P)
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

-- Object: dbo.[InsertChqBookData_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[InsertChqBookDetailData_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[InsertVoucherHead_SP] (P)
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

-- Object: dbo.[InsertVoucherLineItems_SP] (P)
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

-- Object: dbo.[MakerBilling_RcvingWise_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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
,100 AS PercentRcvd
,TabRcvd.RepairAmt,ItemName,ItemNameUrdu,Wastage,Accounts.Balance As AccBalance,TabRcvd.OrderNo,
Issue_RefID,TabRcvd.EntryID AS RcvDetailEntryID,TabRcvd.RecieptID AS RcvRecieptID,TabRcvd.LotNo,
BillingProcRcvdQty - CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(WastageQtyFromRepair,0) END AS BillingProcRcvdQty,
BillingProcAmount - (CASE WHEN @IncludeRejected = 1 THEN 0 ELSE ISNULL(WastageQtyFromRepair,0) END * TabIssd.Rate) AS BillingProcAmount
,OnlyDT,TabRcvd.ProcessID,Processes.Description,
CatID,TabRcvd.MasterPONo,MasterRecieptID,MainIssuanceEntryID,LotClearDT
,WastageQtyFromRepair,WastageQtyFromRepair*VendAssItems.Rate AS WastageValueFromRepair,RcvDT,ItemGroups.Description AS ItemGroupName,Audited,BillQtyDirect,BillQtyInDirect,FCustomerOrders.CustCode
,VendIssued.BillingDays,TRunningLots.Lot_Current_Process
,FCustomerOrders.InternalRefNo
FROM VendIssued
LEFT OUTER JOIN VendIssdDetail TabIssd ON VendIssued.EntryID=TabIssd.RefID
LEFT OUTER JOIN (SELECT VVendRcvdDetail.EntryID,Issuance_RefID,VVendRcvdDetail.Issue_RefID,VVendRcvdDetail.OrderNo,ISNULL(VRD_Base.Not_Available_For_Billing, 0) AS Not_Available_For_Billing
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

WHERE (VVendRcvdDetail.VendID=@MakerID OR @MakerID=0) AND OnlyDT BETWEEN @DTFrom AND @DTTo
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
ORDER BY FCustomerOrders.InternalRefNo
END
GO

-- Object: dbo.[MonthlyAttendanceRegister_SP] (P)
SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER ON
GO



CREATE OR ALTER PROCEDURE [dbo].[MonthlyAttendanceRegister_SP] (@DTFrom AS DATETIME,@DTTo AS DATETIME,@DeptID AS VARCHAR(50)='0') AS
--@ReportType;0=With Time;1=With Sign;2=InComplete;3=Late Comers
SET NOCOUNT ON
SET @DTFrom=CONVERT(varchar(50),@DTFrom,6)
IF @DTTo>getDate() 
	SET @DTTo=getDate()
SET @DTTo=CONVERT(varchar(50),@DTTo,6)

DECLARE @TempDT AS DATETIME
DECLARE @myDTTBL TABLE(DT DATETIME)
DECLARE @myUpdateQry AS NVARCHAR(1000)
DECLARE @TotalSundays AS INT,@TotalHolidays AS INT
SET @TotalSundays=0
SET @TotalHolidays=0
CREATE TABLE #myTBL (EmpID VARCHAR(50),Date1 varchar(50),Date2 varchar(50),Date3 varchar(50),Date4 varchar(50),Date5 varchar(50),Date6 varchar(50),Date7 varchar(50),
				Date8 varchar(50),Date9 varchar(50),Date10 varchar(50),Date11 varchar(50),Date12 varchar(50),Date13 varchar(50),Date14 varchar(50),Date15 varchar(50),
				Date16 varchar(50),Date17 varchar(50),Date18 varchar(50),Date19 varchar(50),Date20 varchar(50),Date21 varchar(50),Date22 varchar(50),Date23 varchar(50),
				Date24 varchar(50),Date25 varchar(50),Date26 varchar(50),Date27 varchar(50),Date28 varchar(50),Date29 varchar(50),Date30 varchar(50),Date31 varchar(50),PayableDays REAL,SundayOrHolidayLeaves REAL)

--DECLARE @EmpSundays TABLE(EmpID VARCHAR(50),Sundays INT)

INSERT INTO #myTBL(Employees.EmpID) SELECT DISTINCT Employees.EmpID FROM AttendanceSheet INNER JOIN Employees ON AttendanceSheet.EmpID=Employees.EmpID 
	WHERE (DeptID=@DeptID OR @DeptID='0') AND DT BETWEEN @DTFrom AND @DTTo 

DECLARE @EmpSundays TABLE(EmpID VARCHAR(50),Sundays INT,Holidays INT)
INSERT INTO @EmpSundays SELECT EmpID,0,0 FROM #myTBL

SET @TempDT=@DTFrom

WHILE @TempDT<=@DTTo
	BEGIN
		INSERT INTO @myDTTBL(DT) VALUES(@TempDT)
		/*IF @ReportType=0 	--With Time
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=T1.InTime + CHAR(13) + ISNULL(T1.OutTime,'''') FROM #myTBL myTBL INNER JOIN (SELECT EmpID,MIN(InTime) AS InTime,MAX(OutTime) AS OutTime FROM EmpTimes WHERE DT=''' + CONVERT(VARCHAR(50),@TempDT,6) +  ''' GROUP BY EmpID) T1 ON myTBL.EmpID=T1.EmpID'
		ELSE IF @ReportType=1	--With Sign
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''P'' FROM #myTBL myTBL INNER JOIN AttendanceSheet ON myTBL.EmpID=AttendanceSheet.EmpID WHERE AttendanceSheet.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''
		ELSE IF @ReportType=2	--Incomplete
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'='''' FROM #myTBL myTBL INNER JOIN AttendanceSheet ON myTBL.EmpID=AttendanceSheet.EmpID WHERE AttendanceSheet.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''
		ELSE IF @ReportType=3	--Late Comers
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=T1.InTime FROM #myTBL myTBL INNER JOIN (SELECT EmpTimes.EmpID,MIN(InTime) AS InTime FROM EmpTimes INNER JOIN AttendanceSheet ON EmpTimes.EmpID=AttendanceSheet.EmpID AND EmpTimes.DT=AttendanceSheet.DT WHERE EmpTimes.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) +  ''' AND AttendanceSheet.LateHours>0 GROUP BY EmpTimes.EmpID) T1 ON myTBL.EmpID=T1.EmpID'*/
		SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=T1.InTime + CHAR(13) + ISNULL(T1.OutTime,'''')+ CHAR(13) + CAST(T1.PayableHrs AS VARCHAR(50)) FROM #myTBL myTBL INNER JOIN (SELECT EmpID,MIN(InTime) AS InTime,MAX(OutTime) AS OutTime,SUM(PayableHrs) AS PayableHrs FROM EmpTimes WHERE DT=''' + CONVERT(VARCHAR(50),@TempDT,6) +  ''' GROUP BY EmpID) T1 ON myTBL.EmpID=T1.EmpID'
		EXEC(@myUpdateQry)

		/*SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''P'' FROM #myTBL myTBL INNER JOIN AttendanceSheet ON myTBL.EmpID=AttendanceSheet.EmpID WHERE AttendanceSheet.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''
		EXEC(@myUpdateQry)*/
		
		SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=CASE WHEN CL IS NOT NULL THEN ''C'' WHEN SL IS NOT NULL THEN ''S'' END FROM #myTBL myTBL INNER JOIN Leaves ON myTBL.EmpID=Leaves.EmpID WHERE Leaves.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''
		
		EXEC(@myUpdateQry)
		
		/*SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=CASE WHEN SL IS NOT NULL THEN ''S'' END FROM #myTBL myTBL INNER JOIN Leaves ON myTBL.EmpID=Leaves.EmpID WHERE Leaves.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''
		EXEC(@myUpdateQry)*/
		
		/*IF @ReportType=2		
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'='''' FROM #myTBL myTBL,Holidays WHERE Holidays.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''
		ELSE*/
		SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''H'' FROM #myTBL myTBL,Holidays WHERE Holidays.DT=''' + CONVERT(VARCHAR(50),@TempDT,6) + ''''

		EXEC(@myUpdateQry)
		
		IF DateName(weekday,@TempDT)='Sunday' 
			BEGIN
				--SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''S'' WHERE ISNULL(Date' + CAST(Day(@TempDT) AS VARCHAR(2)) + ','''')<>''L'''
				SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''S''  WHERE Date' + CAST(Day(@TempDT) AS VARCHAR(2)) + ' IS NULL'
				EXEC(@myUpdateQry)
				SET @TotalSundays=@TotalSundays+1
				UPDATE @EmpSundays SET Sundays=Sundays+CASE WHEN (DiscontinuedOn IS NULL OR DiscontinuedOn>@TempDT) AND (JoinDate<=@TempDT) AND (VEmpLastInActiveDate.InActiveDT IS NULL OR VEmpLastInActiveDate.InActiveDT>@TempDT) THEN 1 ELSE 0 END FROM @EmpSundays EmpSundays 
				 INNER JOIN Employees ON Employees.EmpID=EmpSundays.EmpID
				LEFT OUTER JOIN VEmpLastInActiveDate ON Employees.EmpID=VEmpLastInActiveDate.EmpID
		
			END
		/*IF @ReportType=3
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''''  WHERE Date' + CAST(Day(@TempDT) AS VARCHAR(2)) + ' IS NULL'
		ELSE*/
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=''A''  WHERE Date' + CAST(Day(@TempDT) AS VARCHAR(2)) + ' IS NULL'

		EXEC(@myUpdateQry)

		
		
		/*IF (SELECT COUNT(DT) FROM Holidays WHERE DT=@TempDT)>0
			BEGIN
				UPDATE @EmpSundays SET Holidays=Holidays+CASE WHEN (DiscontinuedOn IS NULL OR DiscontinuedOn>@TempDT) AND JoinDate<=@TempDT THEN 1 ELSE 0 END FROM @EmpSundays EmpSundays INNER JOIN Employees ON Employees.EmpID=EmpSundays.EmpID --WHERE DiscontinuedOn IS NULL OR DiscontinuedOn<=@TempDT				
			END*/
		SET @TempDT=DATEADD(d,1,@TempDT)
		
	END

	--Leaves On Sunday Or Holiday
/*UPDATE #myTBL SET SundayOrHolidayLeaves=T1.TotalLeaves FROM #myTBL myTBL INNER JOIN (SELECT EmpID,COUNT(DT) AS TotalLeaves FROM Leaves 
			WHERE (DT BETWEEN @DTFrom AND @DTTo) AND (DateName(WeekDay,DT)='Sunday' OR DT IN(SELECT DT FROM Holidays)) GROUP BY EmpID) T1 ON myTBL.EmpID=T1.EmpID*/

/*UPDATE #myTBL SET PayableDays=ISNULL(T1.TotalPresents,0) FROM #myTBL myTBL LEFT OUTER JOIN(SELECT EmpID,COUNT(EmpID) AS TotalPresents FROM AttendanceSheet 
						WHERE DT BETWEEN @DTFrom AND @DTTo AND Attendance=1 AND DateName(WeekDay,DT)<>'Sunday' AND DT NOT IN(SELECT DT FROM Holidays) GROUP BY EmpID) T1 ON myTBL.EmpID=T1.EmpID*/

/*UPDATE #myTBL SET PayableDays=PayableDays+ISNULL(T1.TotalLeaves,0) FROM #myTBL myTBL INNER JOIN(SELECT EmpID,COUNT(EmpID) AS TotalLeaves FROM Leaves
						WHERE DT BETWEEN @DTFrom AND @DTTo AND LWP IS NULL  GROUP BY EmpID) T1 ON myTBL.EmpID=T1.EmpID*/






/*SELECT @TotalHolidays=COUNT(DT) FROM Holidays WHERE DT BETWEEN @DTFrom AND @DTTo*/

/*UPDATE #myTBL SET PayableDays=PayableDays+Sundays+Holidays FROM #myTBL myTBL INNER JOIN @EmpSundays EmpSundays ON EmpSundays.EmpID=myTBL.EmpID*/

/*UPDATE #myTBL SET PayableDays=PayableDays-ISNULL(SundayOrHolidayLeaves,0)*/

SELECT #myTBL.*,Name,Rel,FName,Designation,DOB,Religion,DeptID,DeptName 
	,VEmp.Social,VEmp.oldage
	FROM #myTBL 
	INNER JOIN VEmp ON #myTBL.EmpID=VEmp.EmpID
	ORDER BY VEmp.EmpID
GO

-- Object: dbo.[MonthlyAttendanceStatus_SP] (P)
SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER OFF
GO

CREATE OR ALTER PROCEDURE [dbo].[MonthlyAttendanceStatus_SP] (@DTFrom AS DATETIME,@DTTo AS DATETIME,@DeptID AS VARCHAR(50)='0') AS

SET @DTFrom=CONVERT(varchar(50),@DTFrom,6)
/*IF @DTTo>getDate() 
	SET @DTTo=getDate()*/
SET @DTTo=CONVERT(varchar(50),@DTTo,6)

DECLARE @TempDT AS DATETIME
DECLARE @myDTTBL TABLE(DT DATETIME)
DECLARE @myUpdateQry AS NVARCHAR(1000)
DECLARE @TotalSundays AS INT,@TotalHolidays AS INT
SELECT @TotalSundays=COUNT(*) FROM DateLookup WHERE WeekDayName='Sunday' AND DateFull BETWEEN @DTFrom AND @DTTo
SELECT @TotalHolidays=COUNT(*) FROM Holidays WHERE DT BETWEEN @DTFrom AND @DTTo
DECLARE @WorkingDays AS INT
SET @WorkingDays=DATEDIFF(day,@DTFrom,@DTTo)-@TotalSundays-@TotalHolidays

SELECT VEmp.EmpID,VEmp.Name,VEmp.FName,VEmp.DeptID,VEmp.DeptName,@TotalSundays AS TotalSundays,@TotalHolidays AS TotalHolidays,Leaves,Presents
	,@WorkingDays AS WorkingDays,OTHrs,JoinDate,DiscontinuedON 
	,VEmp.Social,VEmp.oldage
	FROM VEmp 
	LEFT OUTER JOIN (SELECT EmpID,COUNT(EmpID) AS Leaves FROM Leaves WHERE DT BETWEEN @DTFrom AND @DTTo GROUP BY EmpID) T1 ON VEmp.EmpID=T1.EmpID
	LEFT OUTER JOIN (SELECT EmpID,COUNT(EmpID) AS Presents FROM AttendanceSheet WHERE DT BETWEEN @DTFrom AND @DTTo AND Attendance=1 GROUP BY EmpID) T2 ON VEmp.EmpID=T2.EmpID
	LEFT OUTER JOIN (SELECT EmpID,SUM(OTHrs) AS OTHrs FROM EmpOTHrs WHERE DT BETWEEN @DTFrom AND @DTTo GROUP BY EmpID) T3 ON VEmp.EmpID=T3.EmpID
	WHERE JoinDate <=@DTTo AND (DiscontinuedOn IS NULL OR DiscontinuedOn BETWEEN @DTFrom AND @DTTo) AND (DeptID=@DeptID OR @DeptID='0')
GO

-- Object: dbo.[MonthlyOverTimeRegister_SP] (P)
SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER OFF
GO


CREATE OR ALTER PROCEDURE [dbo].[MonthlyOverTimeRegister_SP] (@DTFrom AS DATETIME,@DTTo AS DATETIME,@AttGate AS Varchar(50)='',@ReportType AS TinyInt=0,@MainUnit AS Varchar(50),@DeptID AS VARCHAR(50)='',@EmpID AS VARCHAR(50)='') AS

SET @DTFrom=CAST(CONVERT(varchar(50),@DTFrom,6) AS DATETIME)
SET @DTTo=CAST(CONVERT(varchar(50),@DTTo,6) AS DATETIME)

DECLARE @TempDT AS DATETIME
DECLARE @myDTTBL TABLE(DT DATETIME)
DECLARE @myUpdateQry AS NVARCHAR(1000)
CREATE TABLE #myTBL (EmpID VARCHAR(50),Date1 Real,Date2 Real,Date3 Real,Date4 Real,Date5 Real,Date6 Real,Date7 Real,
				Date8 Real,Date9 Real,Date10 Real,Date11 Real,Date12 Real,Date13 Real,Date14 Real,Date15 Real,
				Date16 Real,Date17 Real,Date18 Real,Date19 Real,Date20 Real,Date21 Real,Date22 Real,Date23 Real,
				Date24 Real,Date25 Real,Date26 Real,Date27 Real,Date28 Real,Date29 Real,Date30 Real,Date31 Real)

--DECLARE @EmpSundays TABLE(EmpID VARCHAR(50),Sundays INT)

INSERT INTO #myTBL(EmpID) SELECT DISTINCT EmpID FROM EmpTimes WHERE OverTime=1 AND EmpID IN(SELECT EmpID FROM Employees WHERE (DeptID=@DeptID OR @DeptID='') AND (EmpID=@EmpID OR @EmpID='')) AND DT BETWEEN @DTFrom AND @DTTo --AND EmpID='00060'

SET @TempDT=@DTFrom

WHILE @TempDT<=@DTTo
	BEGIN
		INSERT INTO @myDTTBL(DT) VALUES(@TempDT)
		IF @ReportType=0 	--With Time
			SET @myUpdateQry='UPDATE #myTBL SET Date' + CAST(Day(@TempDT) AS VARCHAR(2)) +'=AppHrs FROM #myTBL myTBL INNER JOIN (SELECT EmpID,SUM(PayableHrs) AS AppHrs FROM EmpTimes WHERE OverTime=1 AND DT=''' + CONVERT(VARCHAR(50),@TempDT,6) +  ''' GROUP BY EmpID) T1 ON myTBL.EmpID=T1.EmpID'
		EXEC(@myUpdateQry)
				
		SET @TempDT=DATEADD(d,1,@TempDT)
		
	END

SELECT #myTBL.*,Name,Rel,FName,Designation,DOB,Religion,DeptID,DeptName 
	,VEmp.Social,VEmp.oldage
	FROM #myTBL 
	INNER JOIN VEmp ON #myTBL.EmpID=VEmp.EmpID
	ORDER BY VEmp.EmpID
GO

-- Object: dbo.[OrderPlanningReport_SP] (P)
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

-- Object: dbo.[PrintItemLabelsCustomerWise_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[Production_Order_Reprot_Parts_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- Procedure: dbo.Production_Order_Reprot_Parts_SP
/****** Object:  StoredProcedure [dbo].[ProductionOrderReportPHF_SP]    Script Date: 03/10/2014 09:45:10 ******/
/*SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER ON
GO*/

CREATE OR ALTER PROCEDURE [dbo].[Production_Order_Reprot_Parts_SP] (@OrderNo AS VARCHAR(255)) AS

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
FROM         dbo.VrptOrders WITH (NOLOCK) LEFT OUTER JOIN Companies WITH (NOLOCK)ON VrptOrders.CompanyRefID=Companies.EntryID LEFT OUTER JOIN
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
	(SELECT MIN(EntryID) AS MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE OrderNo=@OrderNo AND ProcessID IN(172,212) 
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
SELECT DISTINCT OrderNo,FOrderItems.CompItemCode,
(STUFF((SELECT CHAR(13)+CHAR(10)+CAST(CartonNo AS VARCHAR(10)) + '(' + CAST(SUM(Qty) AS VARCHAR(10)) + ')' FROM VDispatchListDetail_Adv WITH (NOLOCK) WHERE OrderNo=@OrderNo
	AND VDispatchListDetail_Adv.OrderNo=FOrderItems.OrderNo AND VDispatchListDetail_Adv.ItemCode=FOrderItems.CompItemCode GROUP BY OrderNo,ItemCode,CartonNo
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS Cartons
	FROM FOrderItems WHERE OrderNo=@OrderNo) TCartons ON VrptOrders.OrderNo=TCartons.OrderNo AND VrptOrders.CompItemID=TCartons.CompItemCode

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
	(SELECT MIN(EntryID) MINEntryID FROM dbo.VVendIssdDetail_Simple WITH (NOLOCK) WHERE ProcessID IN(172,212) AND VVendIssdDetail_Simple.OrderNo=@OrderNo AND VVendIssdDetail_Simple.OrderNo=FOrderItems.OrderNo AND VVendIssdDetail_Simple.ItemCode=ForderItems.CompItemCode GROUP BY OrderNo,ItemCode,ProcessID) T1 ON VendIssdDetail.EntryID=T1.MinEntryID
	FOR XML PATH(''), TYPE, ROOT).value('root[1]','nvarchar(max)'),1,1,'')) AS POMakerName
	FROM FOrderItems WHERE OrderNo=@OrderNo) TPOMN ON VrptOrders.OrderNo=TPOMN.OrderNo AND VrptOrders.ItemID=TPOMN.ItemCode
	WHERE VrptOrders.OrderNo=@OrderNo
	AND dbo.VrptOrders.CompItemID IN(SELECT ItemID FROM Items_Parts)

END
GO

-- Object: dbo.[ProductionOrderReport_WithSet_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE [dbo].[ProductionOrderReport_WithSet_SP] (@OrderNo AS VARCHAR(255)) AS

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

-- Object: dbo.[ProductionOrderReportPHF_SP] (P)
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

-- Object: dbo.[ProductionOrderReportPHF_SP_Old] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[PTC_Parts_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- Procedure: dbo.PTC_Parts_SP
CREATE OR ALTER PROCEDURE [dbo].[PTC_Parts_SP] (@WorkOrder_EntryID AS INT) AS

BEGIN
SET ANSI_WARNINGS OFF

--IF @Repair=0
	BEGIN

			SELECT Parts_Work_Order.EntryID,TPro.CustCode,TPro.OrderNo,TPro.DT AS WODT,TPro.DT_Promise AS WODeliveryDT,
			T1.EntryID AS EntryID_PWOI,T1.FOI_RefID,T1.Production_Qty,T1.ItemID_Main,T3.ItemName as ItemName_Main,
			T2.EntryID AS EntryID_PWOIP,T2.ItemID_Part,T4.ItemName,T5.EntryID AS IP_EntryID,T6.ProcessID,T6.Description AS ProcessName,
			ISNULL(TAss.TotalAssociated,0) AS TotalAssociated,ISNULL(TPro.ProductionQty,0) AS ProductionQty,TPro.InternalRefNo,
			
			ISNULL(TProduction.TotalRejection,0) AS TotalRejection,ISNULL(TProduction.TotalReWork,0) AS TotalReWork,
			CASE WHEN ISNULL(TAss.TotalAccepted_QC,0)=0 THEN
				0
			ELSE
				ISNULL(TAss.TotalAccepted_QC,0)-ISNULL(TProduction.TotalRejection,0) 
			END
			AS PassQty,
			ISNULL(Tass.TotalAccepted_QC,0) AS TotalAccepted_QC,
			ISNULL(TProduction.TotalRejection_QC,0) AS TotalRejection_QC,ISNULL(TProduction.ReWork_QC,0) AS TotalReWork_QC,
			TProduction.DTEntry_Accepted_QC,
			TProduction.DTStart AS DTEntry,Accepted_QC
			,T5.SNo,0 AS TotalAdjusted,0 AS EntryType
			FROM Parts_Work_Order
			INNER JOIN Parts_Work_Order_Items AS T1 ON Parts_Work_Order.EntryID=T1.PWO_RefID
			INNER JOIN Parts_Work_Order_Items_Parts AS T2 ON T1.EntryID=T2.PWOI_RefID 
			INNER JOIN VParts_Work_Order_Items_Parts AS TPro ON T1.EntryID=TPro.PWOI_RefID
			AND T1.ItemID_Main=TPro.ItemID_Main
			AND T2.EntryID=TPro.EntryID
			INNER JOIN Items AS T3 ON T1.ItemID_Main=T3.ItemID
			INNER JOIN Items AS T4 ON T2.ItemID_Part=T4.ItemID
			INNER JOIN ItemProcesses AS T5 ON T2.ItemID_Part=T5.ItemID
			INNER JOIN Processes AS T6 ON T5.ProcessID=T6.ProcessID 

			LEFT OUTER JOIN 
			(SELECT VParts_Production_Association.PWOI_RefID,VParts_Production_Association.P_W_O_I_P_RefID,VParts_Production_Processwise.ProcessID,
			SUM(VParts_Production_Processwise.Qty) TotalAssociated,SUM(TotalAccepted_QC) AS TotalAccepted_QC 
			FROM VParts_Production_Association
			INNER JOIN VParts_Production_Processwise ON VParts_Production_Association.EntryID=VParts_Production_Processwise.P_P_A_RefID
			GROUP BY VParts_Production_Association.PWOI_RefID,VParts_Production_Association.P_W_O_I_P_RefID,VParts_Production_Processwise.ProcessID) TAss ON 
			T1.EntryID=TAss.PWOI_RefID AND T2.EntryID=TAss.P_W_O_I_P_RefID
			AND T5.ProcessID=TAss.ProcessID

			LEFT OUTER JOIN 
			(SELECT Parts_Production_Processwise.EntryID,Parts_Production_Association.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,
			SUM(Parts_Production.ReWork) AS TotalReWork,
			SUM(Parts_Production.Rejection) AS TotalRejection,SUM(Parts_Production_Processwise.Rejection_QC) AS TotalRejection_QC,
			SUM(Parts_Production_Processwise.ReWork_QC) AS ReWork_QC,DTEntry_Forward AS DTEntry_Accepted_QC,
			Parts_Production_Processwise.DTEntry AS DTStart,Accepted_QC
			FROM Parts_Production_Association LEFT OUTER JOIN
			Parts_Production_Association_Detail ON Parts_Production_Association.EntryID=Parts_Production_Association_Detail.P_P_A_RefID
			LEFT OUTER JOIN
			Parts_Production ON Parts_Production_Association_Detail.P_P_RefID=Parts_Production.EntryID
			AND Parts_Production_Association_Detail.P_P_A_RefID=Parts_Production_Association.EntryID
			LEFT OUTER JOIN Parts_Production_Processwise ON Parts_Production_Association.EntryID=Parts_Production_Processwise.P_P_A_RefID
			AND Parts_Production_Association.P_W_O_I_P_RefID=Parts_Production_Processwise.P_W_O_I_P_RefID
			WHERE ISNULL(Parts_Production_Processwise.Accepted_QC,0)=1
			GROUP BY Parts_Production_Processwise.EntryID,Parts_Production_Association.P_W_O_I_P_RefID,
			Parts_Production_Processwise.ProcessID,DTEntry_Forward,Parts_Production_Processwise.DTEntry,Accepted_QC) TProduction ON 
			T2.EntryID=TProduction.P_W_O_I_P_RefID
			AND T5.ProcessID=TProduction.ProcessID

--- ADJUSTMENT
			--LEFT OUTER JOIN 
			--(SELECT P_W_O_I_P_RefID,ProcessID,SUM(Qty) AS TotalAdjusted FROM Parts_Production_Processwise WHERE ISNULL(P_P_A_RefID,0)=0 GROUP BY P_W_O_I_P_RefID,ProcessID) TAdjust ON 
			--T2.EntryID=TAdjust.P_W_O_I_P_RefID AND T5.ProcessID=TAdjust.ProcessID
			----WHERE Parts_Work_Order.EntryID=@WorkOrder_EntryID
			WHERE T1.EntryID=@WorkOrder_EntryID

--UNION ALL

--			SELECT Parts_Work_Order.EntryID,TPro.CustCode,TPro.OrderNo,TPro.DT AS WODT,TPro.DT_Promise AS WODeliveryDT,
--			T1.EntryID AS EntryID_PWOI,T1.FOI_RefID,T1.Production_Qty,T1.ItemID_Main,T3.ItemName as ItemName_Main,
--			T2.EntryID AS EntryID_PWOIP,T2.ItemID_Part,T4.ItemName,T5.EntryID AS IP_EntryID,T6.ProcessID,T6.Description AS ProcessName,
--			ISNULL(TAss.TotalAssociated,0) AS TotalAssociated,ISNULL(TPro.ProductionQty,0) AS ProductionQty,TPro.InternalRefNo,
--			ISNULL(TProduction.TotalRejection,0) AS TotalRejection,ISNULL(TProduction.TotalReWork,0) AS TotalReWork,
--			CASE WHEN ISNULL(TAss.TotalAccepted_QC,0)=0 THEN
--				0
--			ELSE
--				ISNULL(TAss.TotalAccepted_QC,0)-ISNULL(TProduction.TotalRejection,0) 
--			END
--			AS PassQty,
--			ISNULL(Tass.TotalAccepted_QC,0) AS TotalAccepted_QC,
--			ISNULL(TProduction.TotalRejection_QC,0) AS TotalRejection_QC,ISNULL(TProduction.ReWork_QC,0) AS TotalReWork_QC,
--			TProduction.DTEntry_Accepted_QC,
--			ISNULL(TProduction.DTStart,T7.DT) AS DTEntry,Accepted_QC
--			,T5.SNo,ISNULL(TAdjust.TotalAdjusted,0) AS TotalAdjusted,1 AS EntryType

--			FROM Parts_Work_Order
--			INNER JOIN Parts_Work_Order_Items AS T1 ON Parts_Work_Order.EntryID=T1.PWO_RefID
--			INNER JOIN Parts_Work_Order_Items_Parts AS T2 ON T1.EntryID=T2.PWOI_RefID 
--			INNER JOIN VParts_Work_Order_Items_Parts AS TPro ON T1.EntryID=TPro.PWOI_RefID
--			INNER JOIN P_P_P_Move_To_Production ON T2.EntryID=P_P_P_Move_To_Production.PWOIP_RefID
--			AND T1.ItemID_Main=TPro.ItemID_Main
--			AND T2.EntryID=TPro.EntryID
--			INNER JOIN Items AS T3 ON T1.ItemID_Main=T3.ItemID
--			INNER JOIN Items AS T4 ON T2.ItemID_Part=T4.ItemID
--			INNER JOIN VParts_Work_Order_Items_Parts_Adjustment_LeftProcess AS T5 ON T2.ItemID_Part=T5.ItemID
--			LEFT OUTER JOIN (SELECT DT,P_P_P_M_T_P_RefID,P_W_O_I_P_RefID,ProcessID FROM Parts_Production_Processwise WHERE ISNULL(P_P_P_M_T_P_RefID,0)>0) T7 ON 
--			T5.P_P_P_M_T_P_RefID=T7.P_P_P_M_T_P_RefID AND T5.ProcessID=T7.ProcessID
--			INNER JOIN Processes AS T6 ON T5.ProcessID=T6.ProcessID 

--			LEFT OUTER JOIN 
--			(SELECT PWOI_RefID,VParts_Production_Association.P_W_O_I_P_RefID,VParts_Production_Processwise.ProcessID,
--			SUM(VParts_Production_Processwise.Qty) TotalAssociated,SUM(TotalAccepted_QC) AS TotalAccepted_QC 
--			FROM VParts_Production_Association
--			INNER JOIN VParts_Production_Processwise ON VParts_Production_Association.EntryID=VParts_Production_Processwise.P_P_A_RefID
--			GROUP BY PWOI_RefID,VParts_Production_Association.P_W_O_I_P_RefID,VParts_Production_Processwise.ProcessID) TAss ON 
--			T1.EntryID=TAss.PWOI_RefID AND T2.EntryID=TAss.P_W_O_I_P_RefID
--			AND T5.ProcessID=TAss.ProcessID

--			LEFT OUTER JOIN 
--			(SELECT Parts_Production_Processwise.EntryID,Parts_Production_Association.P_W_O_I_P_RefID,Parts_Production_Processwise.ProcessID,
--			SUM(Parts_Production.ReWork) AS TotalReWork,
--			SUM(Parts_Production.Rejection) AS TotalRejection,SUM(Parts_Production_Processwise.Rejection_QC) AS TotalRejection_QC,
--			SUM(Parts_Production_Processwise.ReWork_QC) AS ReWork_QC,DTEntry_Forward AS DTEntry_Accepted_QC,
--			Parts_Production_Processwise.DTEntry AS DTStart,Accepted_QC
--			FROM Parts_Production_Association LEFT OUTER JOIN
--			Parts_Production_Association_Detail ON Parts_Production_Association.EntryID=Parts_Production_Association_Detail.P_P_A_RefID
--			LEFT OUTER JOIN
--			Parts_Production ON Parts_Production_Association_Detail.P_P_RefID=Parts_Production.EntryID
--			AND Parts_Production_Association_Detail.P_P_A_RefID=Parts_Production_Association.EntryID
--			LEFT OUTER JOIN Parts_Production_Processwise ON Parts_Production_Association.EntryID=Parts_Production_Processwise.P_P_A_RefID
--			AND Parts_Production_Association.P_W_O_I_P_RefID=Parts_Production_Processwise.P_W_O_I_P_RefID
--			INNER JOIN  P_P_P_Move_To_Production ON Parts_Production_Processwise.P_P_P_M_T_P_RefID=P_P_P_Move_To_Production.EntryID
--			AND Parts_Production_Processwise.P_W_O_I_P_RefID=P_P_P_Move_To_Production.PWOIP_RefID
--			WHERE ISNULL(Parts_Production_Processwise.Accepted_QC,0)=1
--			GROUP BY Parts_Production_Processwise.EntryID,Parts_Production_Association.P_W_O_I_P_RefID,
--			Parts_Production_Processwise.ProcessID,DTEntry_Forward,Parts_Production_Processwise.DTEntry,Accepted_QC) TProduction ON 
--			T2.EntryID=TProduction.P_W_O_I_P_RefID
--			AND T5.ProcessID=TProduction.ProcessID

----- ADJUSTMENT
--			LEFT OUTER JOIN 
--			(SELECT P_W_O_I_P_RefID,ProcessID,SUM(Qty) AS TotalAdjusted FROM Parts_Production_Processwise WHERE ISNULL(P_P_A_RefID,0)=0 GROUP BY P_W_O_I_P_RefID,ProcessID) TAdjust ON 
--			T2.EntryID=TAdjust.P_W_O_I_P_RefID AND T5.ProcessID=TAdjust.ProcessID
--			--WHERE Parts_Work_Order.EntryID=@WorkOrder_EntryID
--			WHERE T1.EntryID=@WorkOrder_EntryID	
			
			END

SET ANSI_WARNINGS ON
END
GO

-- Object: dbo.[PTC_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE [dbo].[PTC_SP] (@LotNo AS VARCHAR(50)) AS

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

-- Object: dbo.[Running_Lots_Summary_Hubwise] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[SP_BookedInventoryValuation_Lotwise] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- ============================================================================
-- 3. Customer-wise Booked Inventory Valuation — Lot-wise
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

-- Object: dbo.[SP_BookedInventoryValuation_Orderwise] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- ============================================================================
-- 4. Customer-wise Booked Inventory Valuation — Order-wise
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

-- Object: dbo.[SP_GetProductionItemList] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[SP_OrderStatusValuation_Packed] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- ============================================================================
-- 2. Order Status Valuation — Packed / Un-Packed (GeneralData: PackingProcessID)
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

-- Object: dbo.[SP_OrderStatusValuation_Shipped] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- ============================================================================
-- Order Status Valuation & Customer-wise Booked Inventory Valuation Reports
-- 4 Stored Procedures for Crystal Reports (database-independent & idempotent)
-- Uses dbo.GeneralData (DataName = 'PackingProcessID') instead of hardcoded ProcessID.
-- ============================================================================

-- ============================================================================
-- 1. Order Status Valuation — Shipped / Un-Shipped (Finalized Dispatch)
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

-- Object: dbo.[SP_VendAssItem] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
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

-- Object: dbo.[Track_Remaining_Qty_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- =============================================
-- Author:		<Author,,Name>
-- Create date: <Create Date,,>
-- Description:	<Description,,>
-- =============================================
CREATE OR ALTER PROCEDURE [dbo].[Track_Remaining_Qty_SP] (@OrderNo VARCHAR(50))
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

-- Object: dbo.[Trial_Balance_SP] (P)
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

-- Object: dbo.[Trial_Balance_SP_Ex] (P)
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

-- Object: dbo.[Update_Parts_Finish_Stock_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- Procedure: dbo.Update_Parts_Finish_Stock_SP
CREATE OR ALTER PROCEDURE [dbo].[Update_Parts_Finish_Stock_SP](@PMISWOI_AD_EntryID INT,@ItemID VARCHAR(50),@LocationID INT,@Qty REAL) AS

DECLARE @TempQty AS REAL,@TempTot AS REAL
DECLARE @EntryID AS INT,@CurrQty AS REAL
DECLARE @Rcvd_RefID AS INT,@RefID AS INT
DECLARE Cursor_UpdateLocation CURSOR
FOR 
	SELECT T1.EntryID,T1.NetQty FROM VParts_Main_Items_Adjustment_Stock_Placement T1
		WHERE T1.NetQty>0 AND T1.ItemID=@ItemID AND T1.Shelf_RefID=@LocationID ORDER BY T1.EntryID

OPEN Cursor_UpdateLocation
FETCH NEXT FROM Cursor_UpdateLocation INTO @EntryID,@CurrQty

SET @TempTot=0
SET @TempQty=0

WHILE @@FETCH_STATUS = 0
	BEGIN	

		IF (@CurrQty>@Qty-@TempTot)   --For Remaining
			SET @TempQty=@Qty-@TempTot
   		ELSE
			SET @TempQty=@CurrQty
		
		
		INSERT INTO P_M_I_W_O_I_Adjustment_Detail(PMIASP_RefID,PMIWOIA_RefID,Qty)
			VALUES(@EntryID,@PMISWOI_AD_EntryID,@TempQty)

		SET @TempTot=@TempTot+@TempQty	
		FETCH NEXT FROM Cursor_UpdateLocation INTO @EntryID,@CurrQty
	END

CLOSE Cursor_UpdateLocation
DEALLOCATE Cursor_UpdateLocation
GO

-- Object: dbo.[Update_Parts_SF_Stock_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- Procedure: dbo.Update_Parts_SF_Stock_SP
CREATE OR ALTER PROCEDURE [dbo].[Update_Parts_SF_Stock_SP](@PPP_MTP_EntryID INT,@ItemID_Part VARCHAR(50),@LocationID INT,@Qty REAL) AS

DECLARE @TempQty AS REAL,@TempTot AS REAL
DECLARE @EntryID AS INT,@CurrQty AS REAL
DECLARE @Rcvd_RefID AS INT,@RefID AS INT
DECLARE Cursor_UpdateLocation CURSOR
FOR 
	SELECT T1.EntryID,T1.NetQty FROM VP_P_P_Move_To_Semi_Finish_Placement T1
		WHERE T1.NetQty>0 AND T1.ItemID_Part=@ItemID_Part AND T1.Shelf_RefID=@LocationID ORDER BY T1.EntryID

OPEN Cursor_UpdateLocation
FETCH NEXT FROM Cursor_UpdateLocation INTO @EntryID,@CurrQty

SET @TempTot=0
SET @TempQty=0

WHILE @@FETCH_STATUS = 0
	BEGIN	

		IF (@CurrQty>@Qty-@TempTot)   --For Remaining
			SET @TempQty=@Qty-@TempTot
   		ELSE
			SET @TempQty=@CurrQty
		
		
		INSERT INTO P_P_P_Move_To_Production_Detail(P_P_P_MTSFP_RefID,P_P_P_MTP_RefID,Qty)
			VALUES(@EntryID,@PPP_MTP_EntryID,@TempQty)

		SET @TempTot=@TempTot+@TempQty	
		FETCH NEXT FROM Cursor_UpdateLocation INTO @EntryID,@CurrQty
	END

CLOSE Cursor_UpdateLocation
DEALLOCATE Cursor_UpdateLocation
GO

-- Object: dbo.[UpdateMaterialLocation] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[UpdateMaterialLocation_Deletion_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[User_Activity_Report_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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

-- Object: dbo.[VAdvanceSalary] (P)
SET ANSI_NULLS OFF
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE [dbo].[VAdvanceSalary]( @ParDate Datetime,@EmpID varchar(255)) AS
(
SELECT VSalariedEmps.*, VAbsentDays.AbsentDays, VLateHours.Hours
,VOverTime.OverTimeHours,VOverTime.SAOverTimeHours
--,VOverTime.TotalOTHrs AS OverTimeHours,VOverTime.TotalOTHrs AS SAOverTimeHours,VOverTime.TotalOTHrs
,
 VPresentDays.PresentDays, VPayed.Payed, VLongDeduct.DedAmt, VLongDeduct.TotAmt, 
VLongDeduct.ClsAmt,0 as AdvSalPaid, VLeaves.Leaves, ApprovedLeaves,VFine.TotalFine, VBonus.TotalBonus,VLongDeduct.CurrentLong,
CasualLeaves, SickLeaves, CompensatoryLeaves, AnnualLeaves, WPLeaves, MaternityLeaves,FOTByQty.OTQtyWorked,VScholorships.ScholorshipAmt,
--IsNull(LunchAmt,0) as LunchAmt
0 AS LunchAmt
,HrsWorked,ISNULL(LeaveHours,0) AS ShortLeaveHrs,SundayOTHrs,SPAbsentDays,DeductionSpecialAbsents,HoldAmt,AmtToDeduct,LateComingHrs,AmtPaid,GPHrs,DinnerCount,ExtraHrsToDeduct,HalfLeaves,VLeaves.HL
--,LateComingHrs_Adjusted
,0 AS LateComingHrs_Adjusted
FROM VSalariedEmps
LEFT JOIN FAbsentDays(@ParDATE) as VAbsentDays ON VSalariedEmps.empid = VAbsentDays.EmpID
LEFT JOIN FLateHours(@pardate) as VLateHours ON VSalariedEmps.empid = VLateHours.EmpID
LEFT JOIN FOverTime(@pardate) as VOverTime ON VSalariedEmps.empid = VOverTime.EmpID
--LEFT JOIN dbo.OverTimeHrs_Authorized_F(@pardate) as VOverTime ON VSalariedEmps.empid = VOverTime.EmpID
LEFT JOIN FPresentDays(@pardate) as VPresentDays ON VSalariedEmps.empid = VPresentDays.EmpID
LEFT JOIN FPayed(@parDate) as VPayed ON VSalariedEmps.empid = VPayed.EmpID
LEFT JOIN FLongDeduct(@ParDate) as VLongDeduct ON VSalariedEmps.empid = VLongDeduct.EmpID
LEFT JOIN FLeaves(@ParDate) as VLeaves ON VSalariedEmps.empid = VLeaves.EmpID
LEFT JOIN FFine(@ParDate) as VFine ON VSalariedEmps.empid = VFine.EmpID
LEFT JOIN FBonus(@ParDate) as VBonus ON VSalariedEmps.empid = VBonus.EmpID
LEFT JOIN FScholorships(@ParDate) as VScholorships ON VSalariedEmps.empid = VScholorships.EmpID
LEFT JOIN FOverTimeByQty(@ParDate) as FOTByQty ON VSalariedEmps.empid = FOTByQty.EmpID
LEFT JOIN FEmpLunchAmt(@ParDate) as VEmpLunchAmt ON VSalariedEmps.empid = VEmpLunchAmt.EmpID
LEFT JOIN FHrsWorked(@ParDate) as VHrsWorked ON VSalariedEmps.empid = VHrsWorked.EmpID
LEFT JOIN FShortLeavesAmt(@ParDate) as VShortLeavesAmt ON VSalariedEmps.empid = VShortLeavesAmt.EmpID
LEFT JOIN FSundayOTHrs(@ParDate) as VSundayOTHrs ON VSalariedEmps.empid = VSundayOTHrs.EmpID
LEFT JOIN FSandwichLeaves_Frgz(@ParDate) AS FExtraDeduction ON VSalariedEmps.empid = FExtraDeduction.EmpID
LEFT JOIN FHoldedSalaries(@ParDate) AS VHoldedSalaries ON VSalariedEmps.empid = VHoldedSalaries.EmpID
LEFT JOIN FLateComingHrs(@ParDate) AS VLateComingHrs ON VSalariedEmps.EmpID=VLateComingHrs.EmpID
LEFT JOIN (SELECT EmpID,AmtToDeduct FROM LongTermDeductionsMonthly WHERE MONTH(DedMonth)=MONTH(@ParDate) AND YEAR(DedMonth)=YEAR(@ParDate)) Tab1 ON VSalariedEmps.EmpID=Tab1.EmpID
LEFT JOIN (SELECT EmpID,AmtPaid FROM SalaryAlreadyPaid WHERE MONTH(ForMonth)=MONTH(@ParDate) AND YEAR(ForMonth)=YEAR(@ParDate)) Tab2 ON VSalariedEmps.EmpID=Tab2.EmpID
LEFT JOIN GPHrs_F(@ParDate) AS VGPHrs ON VSalariedEmps.EmpID=VGPHrs.EmpID
LEFT JOIN FOverTimeDinnerCount(@ParDate) AS VOTDinnerCount ON VSalariedEmps.EmpID=VOTDinnerCount.EmpID
LEFT JOIN SpecialHoursDeduction_Fn(@ParDate) AS VSpecialHourDeduction ON VSalariedEmps.EmpID=VSpecialHourDeduction.EmpID
WHERE (VSalariedEmps.JoinDate<=@Pardate AND VHrsWorked.HrsWorked>0 OR (VSalariedEmps.DeptID='VDRS' AND VSalariedEmps.Active=1) ) AND (VSalariedEmps.EmpID like @EmpID+'%') 
AND Active=1
AND (VSalariedEmps.EmpID Not In(Select EmpID From EmpSettlements Where Month(DT)=Month(@ParDate)  AND Year(DT)=Year(@ParDate))))

--OR (VSalariedEmps.DeptID='VDRS'))
GO

-- Object: dbo.[VendorLoanBalanceReport_SP] (P)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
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


/* =========================================================================
   SECTION 6D: TRIGGERS (2)
   ========================================================================= */
-- Object: dbo.[TR_VendIssdDetail_PreventDuplicateLotProcess] (TR)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER TRIGGER dbo.TR_VendIssdDetail_PreventDuplicateLotProcess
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

-- Object: dbo.[TR_VendRcvdDetail_PreventDuplicateLotProcess] (TR)
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER TRIGGER dbo.TR_VendRcvdDetail_PreventDuplicateLotProcess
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

/* =========================================================================
   SECTION 7: SEED / CONFIG DATA (IDEMPOTENT IF NOT EXISTS)
   ========================================================================= */
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
-- 7A. MenuOptions (44 missing)
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'AccVoucherApproval')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'AccVoucherApproval', N'Voucher Deletion Approvals', N'Accounts', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'BudDashboard')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'BudDashboard', N'Budgeting Analytics & Performance', N'Budgeting', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'BudExpenseEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'BudExpenseEntry', N'Expense Budget Entry', N'Budgeting', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'BudHub')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'BudHub', N'Budgeting Hub', N'Budgeting', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'BudIncomeEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'BudIncomeEntry', N'Income Budget Entry', N'Budgeting', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'BudIncomeRevisions')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'BudIncomeRevisions', N'Income Budget Revisions', N'Budgeting', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'BudReports')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'BudReports', N'Budget Reports & Variance', N'Budgeting', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'CmpSecurity')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'CmpSecurity', N'Security Passwords', N'Company', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'CourierIssuance')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'CourierIssuance', N'Courier Issuance', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'CourierIssuanceEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'CourierIssuanceEntry', N'New Courier Pass', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FAAdjustment')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FAAdjustment', N'Fixed Asset Adjustment', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FADashboard')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FADashboard', N'Fixed Assets Dashboard', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FADisposal')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FADisposal', N'Asset Disposal', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FAHub')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FAHub', N'Fixed Assets Hub', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FAList')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FAList', N'Fixed Assets List', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FAMove')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FAMove', N'Asset Relocation & Move', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FANewAsset')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FANewAsset', N'New Asset Profile / Entry', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FARegister')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FARegister', N'Depreciation Register', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'FAReports')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'FAReports', N'Fixed Assets Reports', N'FixedAssets', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateDashboard')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateDashboard', N'Gate Operations Dashboard', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateHub')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateHub', N'Gate Management Hub', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateIn')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateIn', N'Gate In (Inward Register)', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateInEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateInEntry', N'Gate In Pass Entry', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GatePassPermanent')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GatePassPermanent', N'Gate Pass Permanent (Outward)', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GatePassPermanentEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GatePassPermanentEntry', N'Permanent Gate Pass Entry', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GatePassReturnable')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GatePassReturnable', N'Gate pass Returnable', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GatePassReturnableEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GatePassReturnableEntry', N'Returnable Gate Pass Entry', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GatePassTypes')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GatePassTypes', N'Gate Pass Types Setup', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateReports')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateReports', N'Gate Security Reports', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateVehicleEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateVehicleEntry', N'Vehicle Entry / Exit', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateVehicles')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateVehicles', N'Vehicle Movement Log', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateVisitorCheckout')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateVisitorCheckout', N'Visitor Gate Out Checkout', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateVisitorEntry')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateVisitorEntry', N'Visitor Pass Entry', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'GateVisitors')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'GateVisitors', N'Visitor Management Register', N'GateManagement', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'OfficeCreateTask')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'OfficeCreateTask', N'Create New Task (Task Board)', N'IntraOffice', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'OfficeExecutiveBriefing')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'OfficeExecutiveBriefing', N'Executive Morning Briefing (WhatsApp)', N'IntraOffice', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrdApprovalHistory')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrdApprovalHistory', N'Approval History', N'Production', N'ApprovalHistory');
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrdAuthRejection')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrdAuthRejection', N'Auth. Rejection', N'Production', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrdIssuanceDeletionApproval')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrdIssuanceDeletionApproval', N'Issuance Deletion Approvals', N'Production', N'IssuanceDeletionApproval');
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrdLotDeletionApproval')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrdLotDeletionApproval', N'Lot Deletion Approvals', N'Production', N'LotDeletionApproval');
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrdMakerRateApproval')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrdMakerRateApproval', N'Maker Rate Approvals', N'Production', N'MakerRateApproval');
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrdSkipProcessApproval')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrdSkipProcessApproval', N'Skip Process Approvals', N'Production', N'SkipProcessApproval');
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'PrlAttendanceApproval')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'PrlAttendanceApproval', N'Attendance Approvals', N'Payroll', NULL);
IF NOT EXISTS (SELECT 1 FROM [dbo].[MenuOptions] WHERE [OptionId] = N'SetupAuditLog')
    INSERT INTO [dbo].[MenuOptions] ([OptionID], [OptionName], [ModuleName], [FormName]) VALUES (N'SetupAuditLog', N'System Audit Trail', N'Setup', NULL);
GO

-- 7B. WorkflowConfigurations (2 missing)
IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = N'VoucherCreation')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole], [UpdatedDate], [UpdatedBy]) VALUES (N'VoucherCreation', N'Financial Voucher Approval', N'Accounts', N'Require approval before posting financial vouchers (BPV, BRV, CPV, CRV, JV, OPV, ADJ) into the ledger.', 0, N'Director', '2026-12-17T01:25:55.247', N'System');
IF NOT EXISTS (SELECT 1 FROM [dbo].[WorkflowConfigurations] WHERE [WorkflowCode] = N'VoucherDeletion')
    INSERT INTO [dbo].[WorkflowConfigurations] ([WorkflowCode], [WorkflowName], [Module], [Description], [IsEnabled], [ApproverRole], [UpdatedDate], [UpdatedBy]) VALUES (N'VoucherDeletion', N'Voucher Deletion Approval', N'Accounts', N'Requires approval when non-exempt users request deletion of an accounting voucher.', 1, N'Director', '2026-11-27T14:37:46.613', NULL);
GO

-- 7C. Security settings (named keys only, empty password so client admin configures them)
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Access_Receiving')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Access_Receiving', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'CloseTask')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'CloseTask', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Clsose_Lots')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Clsose_Lots', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Delete_Purchase_Order')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Delete_Purchase_Order', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Delete_RM_Receiving')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Delete_RM_Receiving', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Delete_Vendor_Bill')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Delete_Vendor_Bill', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'DeleteTask')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'DeleteTask', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Edit_Purchase_Order')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Edit_Purchase_Order', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'EditTask')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'EditTask', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Mark_Move_To_Store')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Mark_Move_To_Store', N'', 0);
IF NOT EXISTS (SELECT 1 FROM [dbo].[Security] WHERE [SettingName] = N'Rejection_Store_Issue_All')
    INSERT INTO [dbo].[Security] ([SettingName], [Password], [PasswordEncrypted]) VALUES (N'Rejection_Store_Issue_All', N'', 0);
GO

-- 7D. Universal GeneralData feature flags (safe defaults, no Metro-specific accounts/paths/IDs)
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'AllowManualInternalRefNo')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'AllowManualInternalRefNo', N'False');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'AutoGenerateProformaOnOrderSave')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'AutoGenerateProformaOnOrderSave', N'True');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'HideCustomerName')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'HideCustomerName', N'False');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'HideUnauthorizedMenuLinks')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'HideUnauthorizedMenuLinks', N'1');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'IdleTimeoutEnabled')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'IdleTimeoutEnabled', N'True');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'IdleTimeoutMinutes')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'IdleTimeoutMinutes', N'30');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'MakerBilling_IncludeRejectedQty')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'MakerBilling_IncludeRejectedQty', N'False');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'OrderPlanningReport_ExcludeReWorkLots')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'OrderPlanningReport_ExcludeReWorkLots', N'False');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'PPC_DefaultExcessQtyPercentage')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'PPC_DefaultExcessQtyPercentage', N'50');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'ReceivingList_ClosingProcessID')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'ReceivingList_ClosingProcessID', N'');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'RestrictByUserCustomers')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'RestrictByUserCustomers', N'False');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'SalarySheet_Profile')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'SalarySheet_Profile', N'Default');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'ShowSSEOBIFilterOnPayrollReports')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'ShowSSEOBIFilterOnPayrollReports', N'False');
IF NOT EXISTS (SELECT 1 FROM [dbo].[GeneralData] WHERE [DataName] = N'SystemKillSwitch')
    INSERT INTO [dbo].[GeneralData] ([DataName], [DataValue]) VALUES (N'SystemKillSwitch', N'False');
GO

-- =============================================================================
-- SECTION 8: Newer / Missing Objects from MASTER_MIGRATION_ALL_SCRIPTS.sql
-- (Not present in local Impulse_AWM_Metro backup)
-- =============================================================================

-- 8A. 2026-12-24: Update dbo.IssueItems_SP for Maker Purchase Orders
-- - Uses Processes_Purchase dynamically instead of hardcoded GeneralData process IDs
-- - Removes legacy FCO_Acknowledged = 1 filter (blocks orders on web-only clients)
-- - Fixes Stock-OrderIss OR precedence so it stays scoped to @ItemID & @ProcessID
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

-- 8B. Normalize CustCode ('Stock') and filter positive net qty in VItemsWithShelfWiseStock_Customerwise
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

-- 8C. QMS Claims Statistics view (referenced by MainLayout Claims Statistics report)
CREATE OR ALTER VIEW [dbo].[VClaims_Statistics]
AS
SELECT DispatchListNo,CustCode,DT,TotalQty AS DispatchQty,0 AS ClaimQty FROM VDispatchList
UNION ALL
SELECT CustomerComplaints.ComplaintNo,CustomerComplaints.CustCode,CustomerComplaints.DT,0,CustomerComplaints_Detail.Qty FROM CustomerComplaints
    INNER JOIN CustomerComplaints_Detail ON CustomerComplaints.EntryID=CustomerComplaints_Detail.RefID;
GO
