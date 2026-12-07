-- Safe, idempotent EnumValues seed for Bank Payment Voucher
IF NOT EXISTS (SELECT 1 FROM dbo.EnumValues WHERE EnumName = 'BPV_Cheque_Type' AND EnumValue = 0)
    INSERT INTO dbo.EnumValues (EnumName, EnumValue, EnumDescription)
    VALUES ('BPV_Cheque_Type', 0, 'Open');

IF NOT EXISTS (SELECT 1 FROM dbo.EnumValues WHERE EnumName = 'BPV_Cheque_Type' AND EnumValue = 1)
    INSERT INTO dbo.EnumValues (EnumName, EnumValue, EnumDescription)
    VALUES ('BPV_Cheque_Type', 1, 'Payees A/C Only');

IF NOT EXISTS (SELECT 1 FROM dbo.EnumValues WHERE EnumName = 'BPV_Payment_Types' AND EnumValue = 0)
    INSERT INTO dbo.EnumValues (EnumName, EnumValue, EnumDescription)
    VALUES ('BPV_Payment_Types', 0, 'Cheque');