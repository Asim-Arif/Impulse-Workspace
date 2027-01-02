-- ============================================================================
-- Add_AppAuditLog_ScreenName_2026-12-31.sql
-- Date: 2026-12-31
-- Purpose: Add nullable ScreenName column to dbo.AppAuditLog so every audit
--          entry captures the human-readable Blazor page / screen caption.
-- Safe: Database-independent (no USE statement) and 100% idempotent.
-- ============================================================================
IF OBJECT_ID(N'dbo.AppAuditLog', N'U') IS NOT NULL
   AND COL_LENGTH(N'dbo.AppAuditLog', N'ScreenName') IS NULL
BEGIN
    ALTER TABLE dbo.AppAuditLog
        ADD ScreenName NVARCHAR(150) NULL;
END
GO
