# SQL-Power-Bi-Project--Sales-Performance-Analysis
# Project Overview
This project explores sales performance through an interactive Power BI dashboard, built to turn raw data into insights that actually inform decisions.

It focuses on three core areas:

 -  Sales overview
 -  Customer insights
 -  Product performance

# Business Request
The business request for this project was to build an executive sales report for the sales manager. The goal is an interactive Power BI dashboard that tracks sales performance against budget over time.

# User Stories
From this business request, user stories were defined to guide delivery and ensure the acceptance criteria stayed consistent throughout the project.

| # | Role           | Request / Demand                              | User Value                                              | Acceptance Criteria                                                                 |
|---|-----------------------|--------------------------------------------------------|----------------------------------------------------------------------|--------------------------------------------------------------------------------------|
| 1 | Sales Manager         | To get a dashboard overview of internet sales          | Can better track which customers and products sell the most         | A Power BI dashboard that updates data once a day                                   |
| 2 | Sales Representative  | A detailed overview of internet sales per customer     | Can follow up on top customers and identify upsell opportunities     | A Power BI dashboard that allows filtering data for each customer                   |
| 3 | Sales Representative  | A detailed overview of internet sales per product      | Can track which products sell the most                              | A Power BI dashboard that allows filtering data for each product                    |
| 4 | Sales Manager         | A dashboard overview of internet sales                 | Can track sales over time against budget                            | A Power BI dashboard with graphs and KPIs comparing performance against budget      |

# Data Cleaning & Transformation SQL
To create the necessary data model for doing analysis and fulfilling the business needs defined in the user stories the following tables were extracted using SQL.

One data source (sales budgets) were provided in Excel format and were connected in the data model in a later step of the process.

Below are the SQL statements for cleansing and transforming necessary data.

```
-- Cleansed DIM_Date Table --
SELECT 
  [DateKey], 
  [FullDateAlternateKey] AS Date, 
  --[DayNumberOfWeek], 
  [EnglishDayNameOfWeek] AS Day, 
  --[SpanishDayNameOfWeek], 
  --[FrenchDayNameOfWeek], 
  --[DayNumberOfMonth], 
  --[DayNumberOfYear], 
  --[WeekNumberOfYear],
  [EnglishMonthName] AS Month, 
  Left([EnglishMonthName], 3) AS MonthShort,   -- Useful for front end date navigation and front end graphs.
  --[SpanishMonthName], 
  --[FrenchMonthName], 
  [MonthNumberOfYear] AS MonthNo, 
  [CalendarQuarter] AS Quarter, 
  [CalendarYear] AS Year --[CalendarSemester], 
  --[FiscalQuarter], 
  --[FiscalYear], 
  --[FiscalSemester] 
  FROM 
 [AdventureWorksDW2019].[dbo].[DimDate]
WHERE 
  CalendarYear >= 2019
```

```
-- Cleansed DIM_Customers Table --
SELECT 
  c.customerkey AS CustomerKey, 
  --      ,[GeographyKey]
  --      ,[CustomerAlternateKey]
  --      ,[Title]
  c.firstname AS [First Name], 
  --      ,[MiddleName]
  c.lastname AS [Last Name], 
  c.firstname + ' ' + lastname AS [Full Name], 
  -- Combined First and Last Name
  --      ,[NameStyle]
  --      ,[BirthDate]
  --      ,[MaritalStatus]
  --      ,[Suffix]
  CASE c.gender WHEN 'M' THEN 'Male' WHEN 'F' THEN 'Female' END AS Gender,
  --      ,[EmailAddress]
  --      ,[YearlyIncome]
  --      ,[TotalChildren]
  --      ,[NumberChildrenAtHome]
  --      ,[EnglishEducation]
--      ,[SpanishEducation]
  --      ,[FrenchEducation]
  --      ,[EnglishOccupation]
  --      ,[SpanishOccupation]
  --      ,[FrenchOccupation]
  --      ,[HouseOwnerFlag]
  --      ,[NumberCarsOwned]
  --      ,[AddressLine1]
  --      ,[AddressLine2]
  --      ,[Phone]
  c.datefirstpurchase AS DateFirstPurchase, 
  --      ,[CommuteDistance]
  g.city AS [Customer City] -- Joined in Customer City from Geography Table
FROM 
  [AdventureWorksDW2019].[dbo].[DimCustomer] as c
  LEFT JOIN dbo.dimgeography AS g ON g.geographykey = c.geographykey 
ORDER BY 
  CustomerKey ASC -- Ordered List by CustomerKey
```

```
-- Cleansed DIM_Products Table --
SELECT 
  p.[ProductKey], 
  p.[ProductAlternateKey] AS ProductItemCode, 
  --      ,[ProductSubcategoryKey], 
  --      ,[WeightUnitMeasureCode]
  --      ,[SizeUnitMeasureCode] 
  p.[EnglishProductName] AS [Product Name], 
  ps.EnglishProductSubcategoryName AS [Sub Category], -- Joined in from Sub Category Table
  pc.EnglishProductCategoryName AS [Product Category], -- Joined in from Category Table
  --      ,[SpanishProductName]
  --      ,[FrenchProductName]
  --      ,[StandardCost]
  --      ,[FinishedGoodsFlag] 
  p.[Color] AS [Product Color], 
  --      ,[SafetyStockLevel]
  --      ,[ReorderPoint]
  --      ,[ListPrice] 
  p.[Size] AS [Product Size], 
  --      ,[SizeRange]
  --      ,[Weight]
  --      ,[DaysToManufacture]
  p.[ProductLine] AS [Product Line],
--     ,[DealerPrice]
  --      ,[Class]
  --      ,[Style] 
  p.[ModelName] AS [Product Model Name], 
  --      ,[LargePhoto]
  p.[EnglishDescription] AS [Product Description], 
  --      ,[FrenchDescription]
  --      ,[ChineseDescription]
  --      ,[ArabicDescription]
  --      ,[HebrewDescription]
  --      ,[ThaiDescription]
  --      ,[GermanDescription]
  --      ,[JapaneseDescription]
  --      ,[TurkishDescription]
  --      ,[StartDate], 
  --      ,[EndDate], 
  ISNULL (p.Status, 'Outdated') AS [Product Status] 
FROM 
  [AdventureWorksDW2019].[dbo].[DimProduct] as p
  LEFT JOIN dbo.DimProductSubcategory AS ps ON ps.ProductSubcategoryKey = p.ProductSubcategoryKey 
  LEFT JOIN dbo.DimProductCategory AS pc ON ps.ProductCategoryKey = pc.ProductCategoryKey 
order by
p.ProductKey asc
```

```
-- Cleansed FACT_InternetSales Table --
SELECT 
  [ProductKey], 
  [OrderDateKey], 
  [DueDateKey], 
  [ShipDateKey], 
  [CustomerKey], 
  --  ,[PromotionKey]
  --  ,[CurrencyKey]
  --  ,[SalesTerritoryKey]
  [SalesOrderNumber], 
  --  [SalesOrderLineNumber], 
  --  ,[RevisionNumber]
  --  ,[OrderQuantity], 
  --  ,[UnitPrice], 
  --  ,[ExtendedAmount]
  --  ,[UnitPriceDiscountPct]
  --  ,[DiscountAmount] 
  --  ,[ProductStandardCost]
  --  ,[TotalProductCost]
 [SalesAmount] --  ,[TaxAmt]
  --  ,[Freight]
  --  ,[CarrierTrackingNumber] 
  --  ,[CustomerPONumber] 
  --  ,[OrderDate] 
  --  ,[DueDate] 
  --  ,[ShipDate] 
FROM 
  [AdventureWorksDW2019].[dbo].[FactInternetSales]
WHERE 
  LEFT (OrderDateKey, 4) >= YEAR(GETDATE()) -2 -- Ensures we always only bring two years of date from extraction.
ORDER BY
  OrderDateKey ASC
```

# Data Model
Below is a screenshot of the data model after cleansed and prepared tables were read into Power BI.

This data model also shows how FACT_Budget hsa been connected to FACT_InternetSales and other necessary DIM tables.

![Data Model](images/data-model.png)

# Tools Used
 - SQL
 - Power BI
 - Data Cleaning & Transformation
 - Data Modeling
 - DAX (Data Analysis Expressions)
 - Data Visualization & Storytelling

# Key Insights

 - Sales exceeded budget overall
   
   Total sales reached 16.35M, outperforming the budget (~15.3M), indicating strong overall performance.

 - Revenue is highly concentrated
   
   One product category (Bikes) contributes ~94% of total sales, showing heavy dependence on a single category.
   
 - Top customers drive a large share of revenue
   
   A small group of customers contributes significantly to total sales, suggesting a high-value customer segment.
   
 - Top products dominate performance
   
   A few products consistently generate the highest revenue, while others contribute far less.
  
 - Sales trend shows mid-year acceleration
   
   Sales increased steadily, with noticeable growth from mid-year onward, often staying above budget in later months.
   
 - Geographic concentration in sales
   
  Sales activity is clustered in specific cities/regions, indicating uneven geographic distribution.

# Strategic Recommendations

  - Reduce dependency on a single category
    
    Expand and promote other product categories to balance revenue streams and reduce risk.
    
  - Strengthen relationships with top customers
    
    Introduce loyalty programs or targeted offers to retain and grow high-value customers.
    
  - Optimize product portfolio
    
    Focus on high-performing products while reviewing underperforming ones for improvement or discontinuation.
    
  - Leverage peak sales periods
    
    Identify what drove mid-year growth and replicate those strategies across other periods.
    
  - Expand into underperforming regions
    
    Explore marketing or distribution strategies to grow sales in less active locations.

 # Conclusion
The business is performing well overall, with sales surpassing budget targets. However, growth is driven by a narrow set of products and customers.

Sustaining this performance will depend on diversifying revenue sources, strengthening customer relationships, and expanding reach across products and regions.
