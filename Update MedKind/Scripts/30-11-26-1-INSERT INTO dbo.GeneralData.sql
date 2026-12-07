IF EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'AllowManualInternalRefNo')
    UPDATE dbo.GeneralData SET DataValue = 'False' WHERE DataName = 'AllowManualInternalRefNo';
ELSE
    INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES ('AllowManualInternalRefNo', 'False');