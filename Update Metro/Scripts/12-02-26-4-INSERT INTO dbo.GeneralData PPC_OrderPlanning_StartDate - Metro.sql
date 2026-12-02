IF EXISTS (SELECT 1 FROM dbo.GeneralData WHERE DataName = 'PPC_OrderPlanning_StartDate')
    UPDATE dbo.GeneralData SET DataValue = '2026-12-02' WHERE DataName = 'PPC_OrderPlanning_StartDate';
ELSE
    INSERT INTO dbo.GeneralData (DataName, DataValue) VALUES ('PPC_OrderPlanning_StartDate', '2026-12-02');

