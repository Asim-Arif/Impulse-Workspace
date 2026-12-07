IF EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'PPC_DefaultExcessQtyPercentage')
    UPDATE dbo.GeneralData SET DataValue = '5' WHERE DataName = 'PPC_DefaultExcessQtyPercentage';
ELSE
    INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES ('PPC_DefaultExcessQtyPercentage', '5');