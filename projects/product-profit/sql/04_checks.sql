/* 4. Controls: compares the raw files with the finished tables. Every row should say OK. */
USE ProductProfitDemo;
GO
CREATE OR ALTER VIEW rpt.DataCheck AS
WITH c AS (
    SELECT 1 AS n, 'Order lines read = loaded + left out' AS CheckName, CAST((SELECT COUNT(*) FROM stg.OrderLines) AS decimal(18,2)) AS A,
           CAST((SELECT COUNT(*) FROM dw.FactSales) + (SELECT COUNT(*) FROM dw.DataIssue WHERE Source = 'Order lines' AND Treatment NOT LIKE 'Included%') AS decimal(18,2)) AS B
    UNION ALL SELECT 2, 'Refunds read = loaded + left out', (SELECT COUNT(*) FROM stg.Refunds), (SELECT COUNT(*) FROM dw.FactRefunds) + (SELECT COUNT(*) FROM dw.DataIssue WHERE Source = 'Refunds')
    UNION ALL SELECT 3, 'Ad rows read = loaded + left out', (SELECT COUNT(*) FROM stg.AdSpend), (SELECT COUNT(*) FROM dw.FactAds) + (SELECT COUNT(*) FROM dw.DataIssue WHERE Source = 'Ad spend')
    UNION ALL SELECT 4, 'Channel fees in file = fees on products', (SELECT SUM(dbo.CleanAmount(ChannelFee)) FROM stg.OrderCharges), (SELECT ROUND(SUM(ChannelFee), 2) FROM dw.FactSales)
    UNION ALL SELECT 5, 'Shipping in file = shipping on products', (SELECT SUM(dbo.CleanAmount(ShippingCost)) FROM stg.OrderCharges), (SELECT ROUND(SUM(ShippingCost), 2) FROM dw.FactSales)
    UNION ALL SELECT 6, 'Ad spend in file less left out = ad spend loaded', (SELECT SUM(dbo.CleanAmount(Spend)) FROM stg.AdSpend) - (SELECT ISNULL(SUM(Amount), 0) FROM dw.DataIssue WHERE Source = 'Ad spend'), (SELECT SUM(AdSpend) FROM dw.FactAds)
    UNION ALL SELECT 7, 'Refunds in file less left out = refunds loaded', (SELECT SUM(dbo.CleanAmount(RefundAmount)) FROM stg.Refunds) - (SELECT ISNULL(SUM(Amount), 0) FROM dw.DataIssue WHERE Source = 'Refunds'), (SELECT SUM(RefundAmount) FROM dw.FactRefunds)
    UNION ALL SELECT 8, 'Listed products with no cost on a sale (should be 0)', 0, (SELECT COUNT(*) FROM dw.FactSales f JOIN dw.DimProduct p ON p.ProductKey = f.ProductKey WHERE f.ProductCost = 0 AND p.Category <> 'Unknown code'))
SELECT n AS CheckNo, CheckName, A AS FigureA, B AS FigureB, A - B AS Difference, CASE WHEN ABS(A - B) < 0.02 THEN 'OK' ELSE 'CHECK' END AS Result FROM c;
GO
SELECT CheckNo, CheckName, FigureA, FigureB, Result FROM rpt.DataCheck ORDER BY CheckNo;
GO
