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
