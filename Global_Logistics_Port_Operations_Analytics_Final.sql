/*=============================================================================
  GLOBAL LOGISTICS & PORT OPERATIONS ANALYTICS
  Final SQL Views and Validation Script

  Database: GlobalLogisticsDB
  Purpose : Clean, consolidated final definitions for the 9 project views,
            followed by validation queries.

  IMPORTANT:
  - This is a FINAL VIEWS + VALIDATION script for the existing populated database.
  - The 10 tables and their data must already exist in dbo schema.
  - This script does NOT import Excel data or recreate the tables/constraints.
  - It is safe to rerun against the existing database because it uses
    CREATE OR ALTER VIEW.
  - Do not run the old development-history script from top to bottom against
    the populated database; it contains initial CREATE TABLE / ALTER TABLE
    statements and obsolete view attempts.

  Data limitations to retain in project documentation:
  - 19 referenced Port_ID values are absent from Port_Master; port foreign keys
    were therefore not created.
  - Warehouse_Master has no warehouse relationship in the other source tables.
  - Warehouse utilization, container utilization, port congestion, and carrier
    SLA compliance cannot be directly measured with the available fields.
  - Currency is not specified in the source data; costs are shown in source
    cost units.
  - Customs elapsed days are Shipment_Date-to-Clearance_Date, not a measured
    customs-processing duration.
=============================================================================*/

USE GlobalLogisticsDB;
GO

/*=============================================================================
  SECTION 1 — FINAL ANALYTICAL VIEWS
=============================================================================*/

/* 1. Executive Overview */
CREATE OR ALTER VIEW dbo.vw_Executive_Overview
AS
SELECT
    (SELECT COUNT(*)
     FROM dbo.Shipment_Details) AS Total_Shipments,

    (SELECT COUNT(*)
     FROM dbo.Shipment_Details
     WHERE Shipment_Status = 'Delivered') AS Delivered_Shipments,

    (SELECT COUNT(*)
     FROM dbo.Shipment_Details
     WHERE Shipment_Status = 'In Transit') AS In_Transit_Shipments,

    (SELECT COUNT(*)
     FROM dbo.Shipment_Details
     WHERE Shipment_Status = 'Delayed') AS Delayed_Shipments,

    (SELECT COUNT(*)
     FROM dbo.Shipment_Details
     WHERE Shipment_Status = 'Cancelled') AS Cancelled_Shipments,

    (SELECT CAST(AVG(Delay_Days) AS DECIMAL(10,2))
     FROM dbo.Shipment_Details) AS Average_Delay_Days,

    (SELECT CAST(SUM(Total_Logistics_Cost) AS DECIMAL(18,2))
     FROM dbo.Cost_Analysis) AS Total_Logistics_Cost,

    (SELECT CAST(AVG(Shipment_Cost) AS DECIMAL(18,2))
     FROM
     (
         SELECT Shipment_ID,
                SUM(Total_Logistics_Cost) AS Shipment_Cost
         FROM dbo.Cost_Analysis
         GROUP BY Shipment_ID
     ) AS CostSummary) AS Average_Cost_Per_Shipment;
GO

/* 2. Shipment Performance */
CREATE OR ALTER VIEW dbo.vw_Shipment_Performance
AS
SELECT
    Shipment_ID,
    Customer_ID,
    Container_ID,
    Carrier_ID,
    Vessel_ID,
    Origin_Port_ID,
    Destination_Port_ID,
    Shipment_Date,
    Actual_Delivery_Date,
    Shipment_Status,
    Shipment_Weight,
    Delay_Days,
    CASE
        WHEN Delay_Days > 0 THEN 'Late'
        WHEN Delay_Days = 0 THEN 'On Time'
        WHEN Delay_Days < 0 THEN 'Early'
        ELSE 'Unknown'
    END AS Delivery_Performance
FROM dbo.Shipment_Details;
GO

/* 3. Port Operations: origin and destination counts are separate rows. */
CREATE OR ALTER VIEW dbo.vw_Port_Operations
AS
SELECT
    Origin_Port_ID AS Port_ID,
    'Origin' AS Port_Role,
    COUNT(*) AS Total_Shipments
FROM dbo.Shipment_Details
GROUP BY Origin_Port_ID

UNION ALL

SELECT
    Destination_Port_ID AS Port_ID,
    'Destination' AS Port_Role,
    COUNT(*) AS Total_Shipments
FROM dbo.Shipment_Details
GROUP BY Destination_Port_ID;
GO

/* 4. Carrier Performance */
CREATE OR ALTER VIEW dbo.vw_Carrier_Performance
AS
SELECT
    S.Carrier_ID,
    C.Carrier_Name,
    COUNT(*) AS Total_Shipments,
    SUM(CASE
        WHEN S.Shipment_Status = 'Delivered' THEN 1
        ELSE 0
    END) AS Delivered_Shipments,
    SUM(CASE
        WHEN S.Delay_Days > 0 THEN 1
        ELSE 0
    END) AS Late_Shipments,
    SUM(CASE
        WHEN S.Delay_Days <= 0 THEN 1
        ELSE 0
    END) AS On_Time_Or_Early_Shipments,
    AVG(CAST(S.Delay_Days AS DECIMAL(10,2))) AS Average_Delay_Days
FROM dbo.Shipment_Details AS S
INNER JOIN dbo.Carrier_Master AS C
    ON S.Carrier_ID = C.Carrier_ID
GROUP BY
    S.Carrier_ID,
    C.Carrier_Name;
GO

/* 5. Customs Clearance.
   Average days measures Shipment_Date to Clearance_Date, not processing time. */
CREATE OR ALTER VIEW dbo.vw_Customs_Clearance
AS
SELECT
    CC.Clearance_Status,
    COUNT(*) AS Total_Records,
    COUNT(CC.Clearance_Date) AS Records_With_Clearance_Date,
    SUM(CASE
        WHEN CC.Clearance_Date IS NULL THEN 1
        ELSE 0
    END) AS Missing_Clearance_Dates,
    AVG(
        CASE
            WHEN CC.Clearance_Date IS NOT NULL
                 AND SD.Shipment_Date IS NOT NULL
            THEN CAST(
                DATEDIFF(DAY, SD.Shipment_Date, CC.Clearance_Date)
                AS DECIMAL(10,2)
            )
        END
    ) AS Average_Shipment_To_Clearance_Days
FROM dbo.Customs_Clearance AS CC
INNER JOIN dbo.Shipment_Details AS SD
    ON CC.Shipment_ID = SD.Shipment_ID
GROUP BY CC.Clearance_Status;
GO

/* 6. Delivery Tracking: latest available tracking event per shipment.
   When Delivery_Date ties or is NULL, Tracking_ID is used as tie-breaker. */
CREATE OR ALTER VIEW dbo.vw_Delivery_Tracking
AS
WITH Ranked_Tracking AS
(
    SELECT
        Shipment_ID,
        Tracking_ID,
        Tracking_Status,
        Delivery_Date,
        ROW_NUMBER() OVER
        (
            PARTITION BY Shipment_ID
            ORDER BY Delivery_Date DESC, Tracking_ID DESC
        ) AS Row_Num
    FROM dbo.Delivery_Tracking
)
SELECT
    Shipment_ID,
    Tracking_ID,
    Tracking_Status AS Latest_Tracking_Status,
    Delivery_Date AS Latest_Tracking_Date
FROM Ranked_Tracking
WHERE Row_Num = 1;
GO

/* 7. Warehouse Performance: capacity profile only; no utilization metric. */
CREATE OR ALTER VIEW dbo.vw_Warehouse_Performance
AS
SELECT
    Warehouse_ID,
    Warehouse_Name,
    Warehouse_Location,
    Warehouse_Capacity,
    Warehouse_Type
FROM dbo.Warehouse_Master;
GO

/* 8. Route Performance */
CREATE OR ALTER VIEW dbo.vw_Route_Performance
AS
SELECT
    Origin_Port_ID,
    Destination_Port_ID,
    COUNT(*) AS Total_Shipments,
    SUM(CASE
        WHEN Delay_Days > 0 THEN 1
        ELSE 0
    END) AS Late_Shipments,
    SUM(CASE
        WHEN Delay_Days = 0 THEN 1
        ELSE 0
    END) AS On_Time_Shipments,
    SUM(CASE
        WHEN Delay_Days < 0 THEN 1
        ELSE 0
    END) AS Early_Shipments,
    AVG(CAST(Delay_Days AS DECIMAL(10,2))) AS Average_Delay_Days
FROM dbo.Shipment_Details
GROUP BY
    Origin_Port_ID,
    Destination_Port_ID;
GO

/* 9. Cost Analysis: aggregate all cost records to one row per shipment. */
CREATE OR ALTER VIEW dbo.vw_Cost_Analysis
AS
SELECT
    Shipment_ID,
    COUNT(*) AS Cost_Records,
    SUM(Transportation_Cost) AS Total_Transportation_Cost,
    SUM(Warehouse_Cost) AS Total_Warehouse_Cost,
    SUM(Customs_Cost) AS Total_Customs_Cost,
    SUM(Total_Logistics_Cost) AS Total_Logistics_Cost
FROM dbo.Cost_Analysis
GROUP BY Shipment_ID;
GO

/*=============================================================================
  SECTION 2 — VIEW INVENTORY
=============================================================================*/
SELECT
    TABLE_SCHEMA,
    TABLE_NAME AS View_Name
FROM INFORMATION_SCHEMA.VIEWS
WHERE TABLE_SCHEMA = 'dbo'
ORDER BY TABLE_NAME;
GO

/*=============================================================================
  SECTION 3 — TABLE ROW-COUNT VALIDATION
  Expected total across the 10 imported tables: 126,417 rows.
=============================================================================*/
SELECT 'Shipment_Details' AS Table_Name, COUNT(*) AS Total_Rows FROM dbo.Shipment_Details
UNION ALL SELECT 'Container_Master', COUNT(*) FROM dbo.Container_Master
UNION ALL SELECT 'Port_Master', COUNT(*) FROM dbo.Port_Master
UNION ALL SELECT 'Vessel_Schedule', COUNT(*) FROM dbo.Vessel_Schedule
UNION ALL SELECT 'Warehouse_Master', COUNT(*) FROM dbo.Warehouse_Master
UNION ALL SELECT 'Carrier_Master', COUNT(*) FROM dbo.Carrier_Master
UNION ALL SELECT 'Customer_Master', COUNT(*) FROM dbo.Customer_Master
UNION ALL SELECT 'Customs_Clearance', COUNT(*) FROM dbo.Customs_Clearance
UNION ALL SELECT 'Delivery_Tracking', COUNT(*) FROM dbo.Delivery_Tracking
UNION ALL SELECT 'Cost_Analysis', COUNT(*) FROM dbo.Cost_Analysis
ORDER BY Table_Name;
GO

/*=============================================================================
  SECTION 4 — PRIMARY-KEY VALIDATION
=============================================================================*/
SELECT
    TABLE_NAME,
    CONSTRAINT_NAME
FROM INFORMATION_SCHEMA.TABLE_CONSTRAINTS
WHERE CONSTRAINT_TYPE = 'PRIMARY KEY'
  AND TABLE_SCHEMA = 'dbo'
ORDER BY TABLE_NAME;
GO

/*=============================================================================
  SECTION 5 — FOREIGN-KEY VALIDATION
=============================================================================*/
SELECT
    OBJECT_NAME(fk.parent_object_id) AS Child_Table,
    COL_NAME(fkc.parent_object_id, fkc.parent_column_id) AS Child_Column,
    OBJECT_NAME(fk.referenced_object_id) AS Parent_Table,
    COL_NAME(fkc.referenced_object_id, fkc.referenced_column_id) AS Parent_Column
FROM sys.foreign_keys AS fk
INNER JOIN sys.foreign_key_columns AS fkc
    ON fk.object_id = fkc.constraint_object_id
ORDER BY Child_Table, Child_Column;
GO

/*=============================================================================
  SECTION 6 — KEY VIEW TOTALS / SMOKE TESTS
=============================================================================*/
SELECT * FROM dbo.vw_Executive_Overview;
GO

SELECT COUNT(*) AS Shipment_Performance_Rows
FROM dbo.vw_Shipment_Performance;
GO

SELECT COUNT(*) AS Port_Operations_Rows
FROM dbo.vw_Port_Operations;
GO

SELECT COUNT(*) AS Carrier_Performance_Rows
FROM dbo.vw_Carrier_Performance;
GO

SELECT COUNT(*) AS Customs_Clearance_Status_Groups
FROM dbo.vw_Customs_Clearance;
GO

SELECT COUNT(*) AS Delivery_Tracking_Shipments
FROM dbo.vw_Delivery_Tracking;
GO

SELECT COUNT(*) AS Warehouse_Performance_Rows
FROM dbo.vw_Warehouse_Performance;
GO

SELECT COUNT(*) AS Route_Performance_Rows
FROM dbo.vw_Route_Performance;
GO

SELECT
    COUNT(*) AS Unique_Shipments,
    SUM(Cost_Records) AS Total_Cost_Records,
    SUM(Total_Transportation_Cost) AS Transportation_Cost,
    SUM(Total_Warehouse_Cost) AS Warehouse_Cost,
    SUM(Total_Customs_Cost) AS Customs_Cost,
    SUM(Total_Logistics_Cost) AS Total_Logistics_Cost,
    AVG(Total_Logistics_Cost) AS Average_Cost_Per_Shipment
FROM dbo.vw_Cost_Analysis;
GO

/* End of final views and validation script. */
