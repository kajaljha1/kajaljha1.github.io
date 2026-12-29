/* 1. Create the database and its tables.
   stg = raw text exactly as exported.   dw = clean, typed star schema.   rpt = what Power BI reads.
   Safe to re-run: it never drops the database, and only rebuilds this project's own tables. */
IF DB_ID('ProductProfitDemo') IS NULL CREATE DATABASE ProductProfitDemo;
GO
USE ProductProfitDemo;
GO
IF SCHEMA_ID('stg') IS NULL EXEC('CREATE SCHEMA stg');
GO
IF SCHEMA_ID('dw') IS NULL EXEC('CREATE SCHEMA dw');
GO
IF SCHEMA_ID('rpt') IS NULL EXEC('CREATE SCHEMA rpt');
GO

/* ---- Raw text. Every column is text, so a bad value can never stop the load. */
DROP TABLE IF EXISTS stg.OrderLines, stg.OrderCharges, stg.Refunds, stg.AdSpend, stg.Products, stg.ProductCosts;
CREATE TABLE stg.OrderLines   (RowNo int IDENTITY PRIMARY KEY, SourceFile varchar(60), OrderID varchar(50), Line varchar(50), OrderDate varchar(50), Channel varchar(50), SKU varchar(50), Qty varchar(50), UnitPrice varchar(50), Discount varchar(50));
CREATE TABLE stg.OrderCharges (RowNo int IDENTITY PRIMARY KEY, SourceFile varchar(60), OrderID varchar(50), ChannelFee varchar(50), ShippingCost varchar(50));
CREATE TABLE stg.Refunds      (RowNo int IDENTITY PRIMARY KEY, SourceFile varchar(60), RefundID varchar(50), OrderID varchar(50), SKU varchar(50), RefundDate varchar(50), Qty varchar(50), RefundAmount varchar(50), BackInStock varchar(50));
CREATE TABLE stg.AdSpend      (RowNo int IDENTITY PRIMARY KEY, SourceFile varchar(60), [Month] varchar(50), Channel varchar(50), Campaign varchar(100), SKU varchar(50), Spend varchar(50));
CREATE TABLE stg.Products     (RowNo int IDENTITY PRIMARY KEY, SourceFile varchar(60), SKU varchar(50), Product varchar(100), Category varchar(50), ListPrice varchar(50));
CREATE TABLE stg.ProductCosts (RowNo int IDENTITY PRIMARY KEY, SourceFile varchar(60), SKU varchar(50), EffectiveFrom varchar(50), UnitCost varchar(50));
GO

/* ---- Star schema: three fact tables share the date, product and channel tables. */
DROP TABLE IF EXISTS dw.FactSales, dw.FactRefunds, dw.FactAds, dw.ProductCost, dw.DataIssue;
DROP TABLE IF EXISTS dw.DimProduct, dw.DimChannel, dw.DimDate;
CREATE TABLE dw.DimDate    ([Date] date PRIMARY KEY, [Year] smallint NOT NULL, MonthNo tinyint NOT NULL, MonthName char(3) NOT NULL, MonthStart date NOT NULL);
CREATE TABLE dw.DimChannel (ChannelKey tinyint PRIMARY KEY, Channel varchar(30) NOT NULL UNIQUE);
CREATE TABLE dw.DimProduct (ProductKey int IDENTITY PRIMARY KEY, SKU varchar(20) NOT NULL UNIQUE, Product varchar(100) NOT NULL, Category varchar(50) NOT NULL, ListPrice decimal(10,2) NULL);
CREATE TABLE dw.ProductCost (ProductKey int NOT NULL REFERENCES dw.DimProduct, ValidFrom date NOT NULL, ValidTo date NOT NULL, UnitCost decimal(10,2) NOT NULL, PRIMARY KEY (ProductKey, ValidFrom));
CREATE TABLE dw.FactSales  (OrderID int NOT NULL, Line tinyint NOT NULL, [Date] date NOT NULL REFERENCES dw.DimDate, ProductKey int NOT NULL REFERENCES dw.DimProduct, ChannelKey tinyint NOT NULL REFERENCES dw.DimChannel,
                            Units int NOT NULL, SalesBeforeRefunds decimal(12,2) NOT NULL, ProductCost decimal(12,2) NOT NULL, ChannelFee decimal(18,8) NOT NULL, ShippingCost decimal(18,8) NOT NULL, PRIMARY KEY (OrderID, Line));
CREATE TABLE dw.FactRefunds(RefundID varchar(20) PRIMARY KEY, OrderID int NOT NULL, [Date] date NOT NULL REFERENCES dw.DimDate, ProductKey int NOT NULL REFERENCES dw.DimProduct, ChannelKey tinyint NOT NULL REFERENCES dw.DimChannel,
                            RefundUnits int NOT NULL, RefundAmount decimal(12,2) NOT NULL, CostRecovered decimal(12,2) NOT NULL);
CREATE TABLE dw.FactAds    (AdKey int IDENTITY PRIMARY KEY, [Date] date NOT NULL REFERENCES dw.DimDate, ProductKey int NOT NULL REFERENCES dw.DimProduct, ChannelKey tinyint NOT NULL REFERENCES dw.DimChannel, Campaign varchar(100) NOT NULL, AdSpend decimal(12,2) NOT NULL);
CREATE TABLE dw.DataIssue  (IssueKey int IDENTITY PRIMARY KEY, Source varchar(30) NOT NULL, Reference varchar(60) NOT NULL, Issue varchar(80) NOT NULL, Treatment varchar(80) NOT NULL, Amount decimal(12,2) NULL);
GO
