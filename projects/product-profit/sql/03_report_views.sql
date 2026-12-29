/* 3. Views. Power BI reads only the rpt schema, so table changes behind it do not break the report. */
USE ProductProfitDemo;
GO
CREATE OR ALTER VIEW rpt.[Date]   AS SELECT [Date], [Year], MonthNo, MonthName, MonthStart FROM dw.DimDate;
GO
CREATE OR ALTER VIEW rpt.Product  AS SELECT ProductKey, SKU, Product, Category FROM dw.DimProduct;
GO
CREATE OR ALTER VIEW rpt.Channel  AS SELECT ChannelKey, Channel FROM dw.DimChannel;
GO
CREATE OR ALTER VIEW rpt.Sales    AS SELECT OrderID, [Date], ProductKey, ChannelKey, Units, SalesBeforeRefunds, ProductCost, ChannelFee, ShippingCost FROM dw.FactSales;
GO
CREATE OR ALTER VIEW rpt.Refunds  AS SELECT [Date], ProductKey, ChannelKey, RefundUnits, RefundAmount, CostRecovered FROM dw.FactRefunds;
GO
CREATE OR ALTER VIEW rpt.Ads      AS SELECT [Date], ProductKey, ChannelKey, Campaign, AdSpend FROM dw.FactAds;
GO
CREATE OR ALTER VIEW rpt.DataIssue AS SELECT Source, Reference, Issue, Treatment, Amount FROM dw.DataIssue;
GO
/* Profit by month, product and channel in one place: for ad-hoc SQL questions and for testing the dashboard. */
CREATE OR ALTER VIEW rpt.ProfitByMonth AS
WITH moves AS (
    SELECT [Date], ProductKey, ChannelKey, Units, SalesBeforeRefunds, 0 AS RefundAmount, ProductCost, ChannelFee, ShippingCost, 0 AS AdSpend FROM dw.FactSales
    UNION ALL SELECT [Date], ProductKey, ChannelKey, 0, 0, RefundAmount, -CostRecovered, 0, 0, 0 FROM dw.FactRefunds
    UNION ALL SELECT [Date], ProductKey, ChannelKey, 0, 0, 0, 0, 0, 0, AdSpend FROM dw.FactAds)
SELECT d.MonthStart, d.[Year], p.SKU, p.Product, p.Category, c.Channel, SUM(m.Units) AS Units, SUM(SalesBeforeRefunds) AS SalesBeforeRefunds, SUM(RefundAmount) AS Refunds,
       SUM(SalesBeforeRefunds - RefundAmount) AS NetSales, SUM(ProductCost) AS ProductCost, SUM(ChannelFee) AS ChannelFees, SUM(ShippingCost) AS Shipping, SUM(AdSpend) AS Ads,
       SUM(SalesBeforeRefunds - RefundAmount - ProductCost - ChannelFee - ShippingCost - AdSpend) AS Profit
FROM moves m JOIN dw.DimDate d ON d.[Date] = m.[Date] JOIN dw.DimProduct p ON p.ProductKey = m.ProductKey JOIN dw.DimChannel c ON c.ChannelKey = m.ChannelKey
GROUP BY d.MonthStart, d.[Year], p.SKU, p.Product, p.Category, c.Channel;
GO
