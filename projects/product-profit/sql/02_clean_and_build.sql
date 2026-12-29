/* 2. Clean the raw text and fill the star schema. Runs as one transaction: all of it succeeds, or nothing changes. */
USE ProductProfitDemo;
GO
/* Small helpers, so each cleaning rule is written once. */
CREATE OR ALTER FUNCTION dbo.CleanAmount(@t varchar(50)) RETURNS decimal(12,2) AS
BEGIN RETURN TRY_CONVERT(decimal(12,2), REPLACE(REPLACE(REPLACE(@t, '$', ''), ',', ''), ' ', '')); END
GO
CREATE OR ALTER FUNCTION dbo.CleanDate(@t varchar(50)) RETURNS date AS          -- 2026-11-05 or 05/11/2026 (day first)
BEGIN RETURN CASE WHEN @t LIKE '%/%' THEN TRY_CONVERT(date, TRIM(@t), 103) ELSE TRY_CONVERT(date, TRIM(@t), 23) END; END
GO
CREATE OR ALTER PROCEDURE dw.BuildAll AS
BEGIN
    SET NOCOUNT ON; SET XACT_ABORT ON;
    BEGIN TRANSACTION;
    DELETE dw.FactSales; DELETE dw.FactRefunds; DELETE dw.FactAds; DELETE dw.ProductCost; DELETE dw.DataIssue; DELETE dw.DimProduct; DELETE dw.DimChannel; DELETE dw.DimDate;

    /* Order lines: clean every column, and number repeated copies of the same order line. */
    SELECT RowNo, TRY_CONVERT(int, OrderID) AS OrderID, TRY_CONVERT(tinyint, Line) AS Line, dbo.CleanDate(OrderDate) AS OrderDate,
           CASE REPLACE(LOWER(TRIM(Channel)), ' ', '') WHEN 'webstore' THEN 1 WHEN 'marketplace' THEN 2 END AS ChannelKey,
           UPPER(TRIM(SKU)) AS SKU, TRY_CONVERT(int, Qty) AS Qty, dbo.CleanAmount(UnitPrice) AS UnitPrice, dbo.CleanAmount(Discount) AS Discount
    INTO #L0 FROM stg.OrderLines;
    SELECT *, ROW_NUMBER() OVER (PARTITION BY OrderID, Line ORDER BY RowNo) AS CopyNo,
           FIRST_VALUE(CONCAT(SKU, '|', Qty, '|', UnitPrice, '|', Discount)) OVER (PARTITION BY OrderID, Line ORDER BY RowNo) AS FirstCopy,
           CASE WHEN OrderID IS NULL OR Line IS NULL OR OrderDate IS NULL OR ChannelKey IS NULL OR Qty IS NULL OR UnitPrice IS NULL OR Discount IS NULL THEN 1 ELSE 0 END AS Unreadable
    INTO #L FROM #L0;

    INSERT dw.DataIssue (Source, Reference, Issue, Treatment, Amount)
    SELECT 'Order lines', CONCAT(OrderID, ' line ', Line),
           CASE WHEN Unreadable = 1 THEN 'A value cannot be read' WHEN FirstCopy = CONCAT(SKU, '|', Qty, '|', UnitPrice, '|', Discount) THEN 'Repeated row' ELSE 'Same order line, different details' END,
           CASE WHEN Unreadable = 1 THEN 'Left out, please check' ELSE 'First copy kept' END, Qty * UnitPrice - Discount
    FROM #L WHERE CopyNo > 1 OR Unreadable = 1;
    DELETE #L WHERE CopyNo > 1 OR Unreadable = 1;

    /* Shared tables. The date table stops at the last day of the last month sold, so "same months last year" compares like with like. */
    INSERT dw.DimChannel VALUES (1, 'Web Store'), (2, 'Marketplace');
    DECLARE @from date = (SELECT DATEFROMPARTS(YEAR(MIN(OrderDate)), 1, 1) FROM #L), @to date = (SELECT EOMONTH(MAX(OrderDate)) FROM #L);
    INSERT dw.DimDate SELECT d, YEAR(d), MONTH(d), LEFT(DATENAME(month, d), 3), DATEFROMPARTS(YEAR(d), MONTH(d), 1)
    FROM (SELECT DATEADD(day, value, @from) AS d FROM GENERATE_SERIES(0, DATEDIFF(day, @from, @to))) x;

    INSERT dw.DimProduct (SKU, Product, Category, ListPrice) SELECT UPPER(TRIM(SKU)), TRIM(Product), TRIM(Category), dbo.CleanAmount(ListPrice) FROM stg.Products;
    INSERT dw.DimProduct (SKU, Product, Category) VALUES ('NO-PRODUCT', 'Brand ads (no product)', 'Not a product');
    INSERT dw.DimProduct (SKU, Product, Category) SELECT DISTINCT l.SKU, CONCAT('Unknown code ', l.SKU), 'Unknown code' FROM #L l WHERE NOT EXISTS (SELECT 1 FROM dw.DimProduct p WHERE p.SKU = l.SKU);
    INSERT dw.DataIssue (Source, Reference, Issue, Treatment, Amount)
    SELECT 'Order lines', CONCAT(l.OrderID, ' line ', l.Line, ' ', l.SKU), 'Product code not in product list', 'Included with no product cost, please fix', l.Qty * l.UnitPrice - l.Discount
    FROM #L l JOIN dw.DimProduct p ON p.SKU = l.SKU WHERE p.Category = 'Unknown code';

    /* Each cost applies until the day before the next one starts. */
    INSERT dw.ProductCost
    SELECT p.ProductKey, c.ValidFrom, ISNULL(DATEADD(day, -1, LEAD(c.ValidFrom) OVER (PARTITION BY p.ProductKey ORDER BY c.ValidFrom)), '9999-12-31'), c.UnitCost
    FROM (SELECT UPPER(TRIM(SKU)) AS SKU, dbo.CleanDate(EffectiveFrom) AS ValidFrom, dbo.CleanAmount(UnitCost) AS UnitCost FROM stg.ProductCosts) c JOIN dw.DimProduct p ON p.SKU = c.SKU;

    /* Clean the charges once, so the join below is quick. */
    CREATE TABLE #C (OrderID int PRIMARY KEY, ChannelFee decimal(12,2), ShippingCost decimal(12,2));
    INSERT #C SELECT TRY_CONVERT(int, OrderID), SUM(dbo.CleanAmount(ChannelFee)), SUM(dbo.CleanAmount(ShippingCost)) FROM stg.OrderCharges WHERE TRY_CONVERT(int, OrderID) IS NOT NULL GROUP BY TRY_CONVERT(int, OrderID);

    /* Sales. Fees and shipping arrive per order, so each line takes a share in proportion to its sales value. */
    INSERT dw.FactSales
    SELECT l.OrderID, l.Line, l.OrderDate, p.ProductKey, l.ChannelKey, l.Qty, v.Sales, l.Qty * ISNULL(c.UnitCost, 0),
           ISNULL(ch.ChannelFee, 0) * s.Share, ISNULL(ch.ShippingCost, 0) * s.Share
    FROM (SELECT *, SUM(Qty * UnitPrice - Discount) OVER (PARTITION BY OrderID) AS OrderSales, COUNT(*) OVER (PARTITION BY OrderID) AS OrderLines FROM #L) l
    CROSS APPLY (SELECT CAST(l.Qty * l.UnitPrice - l.Discount AS decimal(12,2)) AS Sales) v
    CROSS APPLY (SELECT CASE WHEN l.OrderSales = 0 THEN 1.0 / l.OrderLines ELSE CAST(v.Sales AS float) / l.OrderSales END AS Share) s
    JOIN dw.DimProduct p ON p.SKU = l.SKU
    LEFT JOIN dw.ProductCost c ON c.ProductKey = p.ProductKey AND l.OrderDate BETWEEN c.ValidFrom AND c.ValidTo
    LEFT JOIN #C ch ON ch.OrderID = l.OrderID;

    INSERT dw.DataIssue (Source, Reference, Issue, Treatment)
    SELECT DISTINCT 'Order charges', CAST(f.OrderID AS varchar(20)), 'Order has no fee or shipping record', 'Included with no charges, please fix' FROM dw.FactSales f
    WHERE NOT EXISTS (SELECT 1 FROM #C c WHERE c.OrderID = f.OrderID);

    /* Refunds count in the month they were paid. Goods that can be resold give their original cost back. */
    SELECT TRIM(r.RefundID) AS RefundID, TRY_CONVERT(int, r.OrderID) AS OrderID, UPPER(TRIM(r.SKU)) AS SKU, dbo.CleanDate(r.RefundDate) AS RefundDate, TRY_CONVERT(int, r.Qty) AS Qty,
           dbo.CleanAmount(r.RefundAmount) AS Amount, UPPER(TRIM(r.BackInStock)) AS BackInStock, ROW_NUMBER() OVER (PARTITION BY TRIM(r.RefundID) ORDER BY RowNo) AS CopyNo
    INTO #R FROM stg.Refunds r;
    INSERT dw.FactRefunds
    SELECT r.RefundID, r.OrderID, r.RefundDate, f.ProductKey, f.ChannelKey, r.Qty, r.Amount, CASE WHEN r.BackInStock = 'Y' THEN r.Qty * f.ProductCost / f.Units ELSE 0 END
    FROM #R r JOIN dw.DimProduct p ON p.SKU = r.SKU
    CROSS APPLY (SELECT TOP (1) * FROM dw.FactSales s WHERE s.OrderID = r.OrderID AND s.ProductKey = p.ProductKey ORDER BY s.Line) f
    WHERE r.CopyNo = 1 AND r.Qty IS NOT NULL AND r.Amount IS NOT NULL AND EXISTS (SELECT 1 FROM dw.DimDate d WHERE d.[Date] = r.RefundDate);
    INSERT dw.DataIssue (Source, Reference, Issue, Treatment, Amount)
    SELECT 'Refunds', RefundID, CASE WHEN CopyNo > 1 THEN 'Repeated row' ELSE 'No matching order line, or a value cannot be read' END, CASE WHEN CopyNo > 1 THEN 'First copy kept' ELSE 'Left out, please check' END, Amount
    FROM #R r WHERE CopyNo > 1 OR NOT EXISTS (SELECT 1 FROM dw.FactRefunds f WHERE f.RefundID = r.RefundID);

    /* Ads. Spend with no product code stays visible as "Brand ads" and is not spread over the products. */
    SELECT TRY_CONVERT(date, CONCAT(TRIM([Month]), '-01'), 23) AS [Date], CASE REPLACE(LOWER(TRIM(Channel)), ' ', '') WHEN 'webstore' THEN 1 WHEN 'marketplace' THEN 2 END AS ChannelKey, TRIM(Campaign) AS Campaign,
           ISNULL(NULLIF(UPPER(TRIM(SKU)), ''), 'NO-PRODUCT') AS SKU, dbo.CleanAmount(Spend) AS Spend,
           ROW_NUMBER() OVER (PARTITION BY [Month], Channel, Campaign, SKU, Spend ORDER BY RowNo) AS CopyNo INTO #A FROM stg.AdSpend;
    INSERT dw.FactAds ([Date], ProductKey, ChannelKey, Campaign, AdSpend)
    SELECT a.[Date], p.ProductKey, a.ChannelKey, a.Campaign, a.Spend FROM #A a JOIN dw.DimProduct p ON p.SKU = a.SKU JOIN dw.DimDate d ON d.[Date] = a.[Date] WHERE a.CopyNo = 1 AND a.ChannelKey IS NOT NULL AND a.Spend IS NOT NULL;
    INSERT dw.DataIssue (Source, Reference, Issue, Treatment, Amount)
    SELECT 'Ad spend', CONCAT(FORMAT(a.[Date], 'yyyy-MM'), ' ', a.Campaign), CASE WHEN a.CopyNo > 1 THEN 'Repeated row' ELSE 'A value cannot be read or matched' END, CASE WHEN a.CopyNo > 1 THEN 'First copy kept' ELSE 'Left out, please check' END, a.Spend
    FROM #A a WHERE a.CopyNo > 1 OR a.ChannelKey IS NULL OR a.Spend IS NULL OR NOT EXISTS (SELECT 1 FROM dw.DimProduct p WHERE p.SKU = a.SKU) OR NOT EXISTS (SELECT 1 FROM dw.DimDate d WHERE d.[Date] = a.[Date]);
    COMMIT;
END
GO
EXEC dw.BuildAll;
GO
