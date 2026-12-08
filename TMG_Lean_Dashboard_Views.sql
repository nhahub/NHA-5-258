/* =====================================================================
   TMG Real Estate – BI Layer (SQL Server / T-SQL)
   ---------------------------------------------------------------------
   Source tables (imported from TMG_Ready.xlsx, schema dbo, same names as sheets):
     CRM_Leads_2021_2026 | ERP_Inventory_Master | Sales_Contracts_Raw
     Leasing_Agreements  | Finance_AR_Ledger    | Finance_GL_Expenses
     Helpdesk_Tickets_Raw| Engineering_Milestones

   Output objects (schema bi):
     bi.Config / bi.ProjectMaster / bi.ProjectAlias   -> settings & mapping tables
     bi.dim_Project                                   -> project dimension (relationship key = ProjectKey)
     bi.stg_*                                         -> cleaned staging views (do not load into the model)
     bi.vw_*                                          -> reporting views (load these into Power BI)
     bi.KPI_Catalog                                   -> KPI dictionary

   Conventions:
     * All ratios are returned as FRACTIONS (0.25 = 25%) -> format as % in Power BI.
     * Money is EGP. Every view joins to bi.dim_Project on ProjectKey.
     * "As-of" date comes from bi.Config.AsOfDate (the extract ends 2026-11-18).
       In production: UPDATE bi.Config SET AsOfDate = CAST(GETDATE() AS DATE);
   Run the script top to bottom (each batch is separated by GO).
   ===================================================================== */

IF NOT EXISTS (SELECT 1 FROM sys.schemas WHERE name = 'bi') EXEC('CREATE SCHEMA bi');
GO

/* ---------------------------------------------------------------------
   0.1  Config – every threshold / assumption lives here (edit freely)
   --------------------------------------------------------------------- */
DROP TABLE IF EXISTS bi.Config;
CREATE TABLE bi.Config (
    Config_ID                    INT           NOT NULL PRIMARY KEY,
    AsOfDate                     DATE          NOT NULL,   -- reporting date
    Expiry_Window_Days           INT           NOT NULL,   -- lease-expiry alert window (screen 4)
    Long_Vacancy_Days            INT           NOT NULL,   -- vacancy considered "long"
    Slow_Mover_Months_Inventory  DECIMAL(9,2)  NOT NULL,   -- months of inventory above which a segment is slow
    Stale_Lead_Days              INT           NOT NULL,   -- open lead with no closure after N days
    Discount_Alert_Pct           DECIMAL(9,4)  NOT NULL,   -- single deal discount alert (fraction of list price)
    Discount_Sigma               DECIMAL(9,2)  NOT NULL,   -- rep flagged if avg discount > company avg + N std-dev
    SPI_On_Track                 DECIMAL(9,2)  NOT NULL,   -- schedule performance index thresholds
    SPI_Delayed                  DECIMAL(9,2)  NOT NULL,
    Delay_Penalty_Rate_Per_Month DECIMAL(9,4)  NOT NULL,   -- ASSUMPTION: % of contract value per month of delay
    Material_Cost_Share          DECIMAL(9,2)  NOT NULL    -- ASSUMPTION: share of remaining construction cost that is materials
);
INSERT INTO bi.Config VALUES (1, '2026-11-18', 90, 180, 18, 90, 0.07, 1.0, 0.95, 0.85, 0.0025, 0.60);

/* ---------------------------------------------------------------------
   0.2  Project master + alias table (fixes the 40+ spellings of 12 projects)
   --------------------------------------------------------------------- */
DROP TABLE IF EXISTS bi.ProjectMaster;
CREATE TABLE bi.ProjectMaster (
    ProjectKey        CHAR(3)       NOT NULL PRIMARY KEY,  -- = first 3 letters of Unit_Code / Milestone_Code
    Project_Name      NVARCHAR(100) NOT NULL,
    City              NVARCHAR(60)  NOT NULL,
    Region_EN         NVARCHAR(60)  NOT NULL,
    Region_AR         NVARCHAR(60)  NOT NULL,
    Project_Category  NVARCHAR(80)  NOT NULL,
    Primary_Use       NVARCHAR(30)  NOT NULL
);
INSERT INTO bi.ProjectMaster VALUES
 ('CEL', 'Celia',                              'New Administrative Capital', 'New Capital',  N'العاصمة',    'Integrated Residential',          'Residential'),
 ('FSN', 'Four Seasons Nile Plaza Residences', 'Cairo',                      'Cairo',        N'القاهرة',    'Ultra-Luxury Branded Residences', 'Residential'),
 ('FSS', 'Four Seasons San Stefano',           'Alexandria',                 'Alexandria',   N'الإسكندرية', 'Mixed-Use Waterfront',            'Mixed-Use'),
 ('MDN', 'Madinaty',                           'New Cairo',                  'New Cairo',    N'التجمع',     'Integrated Mega City',            'Residential'),
 ('MSP', 'Madinaty Spine Commercial',          'New Cairo',                  'New Cairo',    N'التجمع',     'Commercial & Retail Hub',         'Commercial'),
 ('MYF', 'May Fair',                           'El Shorouk',                 'Shorouk',      N'الشروق',     'Boutique Villa Compound',         'Residential'),
 ('NOR', 'Noor Smart City',                    'Capital Gardens',            'New Capital',  N'العاصمة',    'Smart Eco-City',                  'Residential'),
 ('PRV', 'Privado',                            'New Cairo',                  'New Cairo',    N'التجمع',     'Luxury Gated Community',          'Residential'),
 ('RBW', 'Al Rabwa',                           'Sheikh Zayed',               'Sheikh Zayed', N'زايد',       'Golf & Villa Community',          'Residential'),
 ('RHB', 'Al Rehab',                           'New Cairo',                  'New Cairo',    N'التجمع',     'Integrated Residential City',     'Residential'),
 ('SMD', 'SouthMED',                           'North Coast',                'North Coast',  N'الساحل',     'Coastal Luxury Resort',           'Resort'),
 ('VGB', 'Virginia Beach',                     'North Coast',                'North Coast',  N'الساحل',     'Coastal Resort',                  'Resort'),
 ('LEG', 'Legacy Units (not in ERP)',         'Unknown',                    'Unknown',      N'غير محدد',   'Legacy',                          'Unknown'),
 ('UNK', 'Unmapped',                           'Unknown',                    'Unknown',      N'غير محدد',   'Unknown',                         'Unknown');

DROP TABLE IF EXISTS bi.ProjectAlias;
CREATE TABLE bi.ProjectAlias (
    Alias_Lower NVARCHAR(150) NOT NULL PRIMARY KEY,   -- LOWER(TRIM(raw project name))
    ProjectKey  CHAR(3)       NOT NULL
);
INSERT INTO bi.ProjectAlias VALUES
  ('al rabwa','RBW'),
  ('al rehab','RHB'),
  ('al rehab phase ii','RHB'),
  ('al-rabwa zayed','RBW'),
  ('al-rehab','RHB'),
  ('al-rehab city','RHB'),
  ('al-rehab phase ii','RHB'),
  ('celia','CEL'),
  ('celia nac','CEL'),
  ('celia new capital','CEL'),
  ('four seasons cairo','FSN'),
  ('four seasons nile plaza','FSN'),
  ('four seasons nile plaza residences','FSN'),
  ('four seasons san stefano','FSS'),
  ('fs nile plaza','FSN'),
  ('fs san stefano','FSS'),
  ('fs_nile','FSN'),
  ('mdn commercial hub','MSP'),
  ('madinaty','MDN'),
  ('madinaty - residential','MDN'),
  ('madinaty res.','MDN'),
  ('madinaty spine','MSP'),
  ('madinaty spine commercial','MSP'),
  ('may fair','MYF'),
  ('may-fair','MYF'),
  ('mayfair shorouk','MYF'),
  ('noor','NOR'),
  ('noor - capital gardens','NOR'),
  ('noor city','NOR'),
  ('noor smart city','NOR'),
  ('privado','PRV'),
  ('privado - luxury','PRV'),
  ('privado madinaty','PRV'),
  ('rabwa compound','RBW'),
  ('rehab','RHB'),
  ('san stefano alex','FSS'),
  ('san_stefano','FSS'),
  ('south med','SMD'),
  ('south med - north coast','SMD'),
  ('southmed','SMD'),
  ('the spine (madinaty)','MSP'),
  ('virginia','VGB'),
  ('virginia beach','VGB'),
  ('virginia north coast','VGB');
GO

/* ---------------------------------------------------------------------
   0.3  dim_Project  (relationship key for every view)
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.dim_Project AS
SELECT p.ProjectKey, p.Project_Name, p.City, p.Region_EN, p.Region_AR,
       p.Project_Category, p.Primary_Use,
       u.Latitude, u.Longitude, u.Total_Units
FROM bi.ProjectMaster p
LEFT JOIN (SELECT LEFT(Unit_Code, 3) AS ProjectKey,
                  AVG(Lat) AS Latitude, AVG([Long]) AS Longitude, COUNT(*) AS Total_Units
           FROM dbo.ERP_Inventory_Master
           GROUP BY LEFT(Unit_Code, 3)) u
       ON u.ProjectKey = p.ProjectKey;
GO
/* =====================================================================
   1. STAGING VIEWS  (clean keys, flags and derived columns – used by all reports)
   ===================================================================== */

/* 1.1 Units ---------------------------------------------------------- */
CREATE OR ALTER VIEW bi.stg_Units AS
SELECT i.Unit_Code,
       LEFT(i.Unit_Code, 3)                                   AS ProjectKey,
       i.Unit_Type,
       CASE WHEN i.Unit_Type IN ('Retail Shop', 'Admin Office') THEN 'Commercial' ELSE 'Residential' END AS Unit_Segment,
       CAST(i.Area_Sqm AS DECIMAL(12,2))                      AS Area_Sqm,
       i.Current_Status,
       CASE WHEN i.Current_Status IN ('Sold', 'Delivered') THEN 'Sold'
            WHEN i.Current_Status = 'Reserved'             THEN 'Reserved'
            WHEN i.Current_Status = 'Available'            THEN 'Available'
            ELSE 'Pipeline (Under Construction)' END           AS Inventory_Bucket,
       i.Listing_Date,
       DATEDIFF(DAY, i.Listing_Date, c.AsOfDate)              AS Days_Since_Listing,
       CAST(i.Base_Price_EGP AS DECIMAL(19,2))                AS Base_Price_EGP,
       CAST(i.Base_Price_EGP AS FLOAT) / NULLIF(i.Area_Sqm, 0) AS Target_Price_Per_Sqm
FROM dbo.ERP_Inventory_Master i
CROSS JOIN bi.Config c;
GO

/* 1.2 Contracts ------------------------------------------------------ */
CREATE OR ALTER VIEW bi.stg_Contracts AS
SELECT k.Contract_Ref, k.Sale_Date,
       DATEFROMPARTS(YEAR(k.Sale_Date), MONTH(k.Sale_Date), 1) AS Month_Start,
       YEAR(k.Sale_Date)                                       AS Sale_Year,
       k.Unit_Code,
       LEFT(k.Unit_Code, 3)                                    AS ProjectKey,
       k.Buyer_Type, k.Buyer_Name, k.Sales_Rep_Name, k.Payment_Plan_Years,
       CAST(k.Commission_Rate AS DECIMAL(9,4))                 AS Commission_Rate,
       CAST(k.List_Price AS DECIMAL(19,2))                     AS List_Price,
       CAST(k.Discount_Amount AS DECIMAL(19,2))                AS Discount_Amount,
       CAST(k.Final_Contract_Value AS DECIMAL(19,2))           AS Final_Contract_Value,
       CAST(k.Discount_Amount AS FLOAT) / NULLIF(k.List_Price, 0) AS Discount_Pct,
       CAST(k.Final_Contract_Value * k.Commission_Rate AS DECIMAL(19,2)) AS Commission_Amount,
       u.Unit_Type, u.Unit_Segment, u.Area_Sqm, u.Current_Status, u.Listing_Date,
       u.Base_Price_EGP,
       CAST(k.Final_Contract_Value AS FLOAT) / NULLIF(u.Area_Sqm, 0) AS Actual_Price_Per_Sqm,
       CASE WHEN u.Unit_Code IS NULL THEN 1 ELSE 0 END         AS Is_Orphan_Unit,        -- unit missing in ERP
       CASE WHEN u.Listing_Date IS NOT NULL AND k.Sale_Date < u.Listing_Date THEN 1 ELSE 0 END AS Is_Sold_Before_Listing,
       CASE WHEN k.Discount_Original < 0 OR ABS(k.Discount_Original - k.Discount_Amount) > 1 THEN 1 ELSE 0 END AS Is_Discount_Corrected
FROM dbo.Sales_Contracts_Raw k
LEFT JOIN bi.stg_Units u ON u.Unit_Code = k.Unit_Code;
GO

/* 1.3 Leads ---------------------------------------------------------- */
CREATE OR ALTER VIEW bi.stg_Leads AS
SELECT l.Lead_ID, l.Created_Date,
       DATEFROMPARTS(YEAR(l.Created_Date), MONTH(l.Created_Date), 1) AS Month_Start,
       YEAR(l.Created_Date)                                          AS Lead_Year,
       COALESCE(a.ProjectKey, 'UNK')                                 AS ProjectKey,
       l.Agent_Name, l.Sales_Team, l.Marketing_Channel,
       l.Funnel_Stage, l.Lead_Status, l.Lost_Reason,
       CASE l.Funnel_Stage WHEN 'New Inquiry'          THEN 1
                           WHEN 'Qualified'            THEN 2
                           WHEN 'Site Visit Scheduled' THEN 3
                           WHEN 'Site Visit Completed' THEN 4
                           WHEN 'Proposal Sent'        THEN 5
                           WHEN 'Closed'               THEN 6 END    AS Stage_Order,
       CASE WHEN l.Lead_Status = 'Won'         THEN 1 ELSE 0 END     AS Is_Won,
       CASE WHEN l.Lead_Status = 'Lost'        THEN 1 ELSE 0 END     AS Is_Lost,
       CASE WHEN l.Lead_Status = 'Unqualified' THEN 1 ELSE 0 END     AS Is_Unqualified,
       CASE WHEN l.Lead_Status IN ('Open', 'In Progress') THEN 1 ELSE 0 END AS Is_Open,
       DATEDIFF(DAY, l.Created_Date, c.AsOfDate)                     AS Lead_Age_Days
FROM dbo.CRM_Leads_2021_2026 l
CROSS JOIN bi.Config c
LEFT JOIN bi.ProjectAlias a ON a.Alias_Lower = LOWER(LTRIM(RTRIM(l.Project_Name)));
GO

/* 1.4 Leases --------------------------------------------------------- */
CREATE OR ALTER VIEW bi.stg_Leases AS
SELECT l.Lease_Ref, l.Unit_Code,
       LEFT(l.Unit_Code, 3)                                   AS ProjectKey,
       l.Start_Date, l.End_Date,
       COALESCE(l.Tenant_Name_Clean, l.Tenant_Name)           AS Tenant_Name,
       l.Industry,
       CASE WHEN l.Industry = 'Individual Residential' THEN 'Residential' ELSE 'Commercial' END AS Tenant_Segment,
       CAST(l.Annual_Rent  AS DECIMAL(19,2))                  AS Annual_Rent,
       CAST(l.Monthly_Rent AS DECIMAL(19,2))                  AS Monthly_Rent,
       l.Lease_Status,
       u.Unit_Type, u.Area_Sqm,
       CAST(l.Monthly_Rent AS FLOAT) / NULLIF(u.Area_Sqm, 0)  AS Monthly_Rent_Per_Sqm,
       CASE WHEN l.Lease_Status = 'Active' AND l.End_Date >= c.AsOfDate THEN 1 ELSE 0 END AS Is_Active,
       CASE WHEN l.Lease_Status = 'Active' AND l.End_Date <  c.AsOfDate THEN 1 ELSE 0 END AS Is_Stale_Active,
       CASE WHEN l.Lease_Status = 'Renewed'          THEN 1 ELSE 0 END AS Is_Renewed,
       CASE WHEN l.Lease_Status = 'Expired'          THEN 1 ELSE 0 END AS Is_Expired_Not_Renewed,
       CASE WHEN l.Lease_Status = 'Terminated Early' THEN 1 ELSE 0 END AS Is_Terminated_Early,
       DATEDIFF(DAY, c.AsOfDate, l.End_Date)                  AS Days_To_Expiry,
       DATEDIFF(DAY, l.Start_Date, l.End_Date)                AS Lease_Term_Days
FROM dbo.Leasing_Agreements l
CROSS JOIN bi.Config c
LEFT JOIN bi.stg_Units u ON u.Unit_Code = l.Unit_Code;
GO

/* 1.5 Accounts-receivable ledger ------------------------------------ */
CREATE OR ALTER VIEW bi.stg_AR AS
SELECT a.Trx_ID, a.Contract_Or_Lease_Ref AS Ref, a.Unit_Code,
       LEFT(a.Unit_Code, 3)                                   AS ProjectKey,
       a.Customer_Name,
       CASE WHEN a.Revenue_Stream = 'Property Installment' THEN 'Installment' ELSE 'Rent' END AS Stream,
       CASE WHEN a.Contract_Or_Lease_Ref LIKE 'SAP-MIG%' THEN 1 ELSE 0 END AS Is_Legacy_Migration,
       a.Due_Date, a.Actual_Payment_Date, a.Payment_Method, a.Status, a.Days_Overdue,
       CAST(a.Amount_Due_EGP  AS DECIMAL(19,2))               AS Amount_Due,
       CAST(a.Amount_Paid_EGP AS DECIMAL(19,2))               AS Amount_Paid,
       CAST(a.Amount_Due_EGP - a.Amount_Paid_EGP AS DECIMAL(19,2)) AS Outstanding,
       CASE WHEN a.Due_Date <= c.AsOfDate THEN 1 ELSE 0 END   AS Is_Due,
       CASE WHEN a.Due_Date <= c.AsOfDate THEN CAST(a.Amount_Due_EGP - a.Amount_Paid_EGP AS DECIMAL(19,2)) ELSE 0 END AS Past_Due_Amount,
       CASE WHEN a.Due_Date >  c.AsOfDate THEN CAST(a.Amount_Due_EGP - a.Amount_Paid_EGP AS DECIMAL(19,2)) ELSE 0 END AS Future_Receivable,
       CASE WHEN a.Actual_Payment_Date > c.AsOfDate THEN 1 ELSE 0 END AS Is_Post_Dated,
       CASE WHEN a.Amount_Due_EGP - a.Amount_Paid_EGP <= 0.005 THEN 'Settled'
            WHEN a.Due_Date > c.AsOfDate                         THEN 'A. Not Yet Due'
            WHEN DATEDIFF(DAY, a.Due_Date, c.AsOfDate) <= 30     THEN 'B. 1-30 Days'
            WHEN DATEDIFF(DAY, a.Due_Date, c.AsOfDate) <= 90     THEN 'C. 31-90 Days'
            WHEN DATEDIFF(DAY, a.Due_Date, c.AsOfDate) <= 180    THEN 'D. 91-180 Days'
            WHEN DATEDIFF(DAY, a.Due_Date, c.AsOfDate) <= 365    THEN 'E. 181-365 Days'
            ELSE 'F. Over 365 Days' END                          AS Aging_Bucket,
       DATEDIFF(DAY, a.Due_Date, c.AsOfDate)                    AS Days_Past_Due_Calc
FROM dbo.Finance_AR_Ledger a
CROSS JOIN bi.Config c;
GO

/* 1.6 General-ledger expenses --------------------------------------- */
CREATE OR ALTER VIEW bi.stg_GL AS
SELECT g.Voucher_ID, g.Posting_Date,
       DATEFROMPARTS(YEAR(g.Posting_Date), MONTH(g.Posting_Date), 1) AS Month_Start,
       YEAR(g.Posting_Date)                                          AS Posting_Year,
       COALESCE(a.ProjectKey, 'UNK')                                 AS ProjectKey,
       g.Cost_Center, g.Expense_Category, g.Vendor_Name, g.Campaign_Channel,
       CAST(g.Debit_Amount_EGP AS DECIMAL(19,2))                     AS Amount,
       CASE g.Cost_Center WHEN 'CC-100-CONSTRUCTION' THEN 'Development Cost'
                          WHEN 'CC-110-INFRA'        THEN 'Development Cost'
                          WHEN 'CC-120-DESIGN'       THEN 'Development Cost'
                          WHEN 'CC-200-MARKETING'    THEN 'Marketing'
                          WHEN 'CC-210-SALES'        THEN 'Sales Commissions'
                          WHEN 'CC-300-FM-OPS'       THEN 'Maintenance & FM'
                          ELSE 'Corporate Overhead' END               AS Cost_Group
FROM dbo.Finance_GL_Expenses g
LEFT JOIN bi.ProjectAlias a ON a.Alias_Lower = LOWER(LTRIM(RTRIM(g.Project_Name)));
GO

/* 1.7 Helpdesk tickets ---------------------------------------------- */
CREATE OR ALTER VIEW bi.stg_Tickets AS
SELECT t.Ticket_No, t.Reported_Timestamp,
       DATEFROMPARTS(YEAR(t.Reported_Timestamp), MONTH(t.Reported_Timestamp), 1) AS Month_Start,
       COALESCE(a.ProjectKey, 'UNK')                              AS ProjectKey,
       t.Unit_Code, t.Category, t.Priority, t.Status, t.SLA_Flag,
       t.Resolution_Hours,
       CASE WHEN t.Status IN ('Closed', 'Resolved')   THEN 1 ELSE 0 END AS Is_Closed,
       CASE WHEN t.Status IN ('Open', 'In Progress')  THEN 1 ELSE 0 END AS Is_Open,
       CASE WHEN t.SLA_Flag = 'SLA Breached'          THEN 1 ELSE 0 END AS Is_SLA_Breached,
       CASE WHEN t.SLA_Flag = 'Within SLA'            THEN 1 ELSE 0 END AS Is_Within_SLA,
       CASE WHEN t.Unit_Code LIKE 'FM-%'              THEN 1 ELSE 0 END AS Is_Common_Area,
       DATEDIFF(DAY, t.Reported_Timestamp, c.AsOfDate)            AS Ticket_Age_Days
FROM dbo.Helpdesk_Tickets_Raw t
CROSS JOIN bi.Config c
LEFT JOIN bi.ProjectAlias a ON a.Alias_Lower = LOWER(LTRIM(RTRIM(t.Project_Name)));
GO

/* 1.8 Engineering milestones (earned-value metrics) ----------------- */
CREATE OR ALTER VIEW bi.stg_Milestones AS
SELECT m.Milestone_Code,
       LEFT(m.Milestone_Code, 3)                                AS ProjectKey,
       SUBSTRING(m.Milestone_Code, 7, 1)                        AS Phase_No,
       m.Phase_Name, m.Target_Date,
       CAST(m.Planned_Pct AS FLOAT)                             AS Planned_Pct,
       CAST(m.Actual_Pct  AS FLOAT)                             AS Actual_Pct_Raw,
       CASE WHEN m.Actual_Pct > 100 THEN 100.0 ELSE CAST(m.Actual_Pct AS FLOAT) END AS Actual_Pct,
       CAST(m.Approved_Budget_EGP AS DECIMAL(19,2))             AS Approved_Budget,
       CAST(m.Actual_Cost_EGP     AS DECIMAL(19,2))             AS Actual_Cost,
       CAST(m.Approved_Budget_EGP * m.Planned_Pct / 100.0 AS DECIMAL(19,2)) AS Planned_Value,
       CAST(m.Approved_Budget_EGP * (CASE WHEN m.Actual_Pct > 100 THEN 100.0 ELSE m.Actual_Pct END) / 100.0 AS DECIMAL(19,2)) AS Earned_Value,
       CASE WHEN COUNT(*) OVER (PARTITION BY m.Actual_Cost_EGP) > 1 THEN 1 ELSE 0 END AS Is_Suspect_Cost  -- same cost repeated = likely placeholder
FROM dbo.Engineering_Milestones m;
GO
/* =====================================================================
   LEAN DASHBOARD LAYER – 7 reporting views, one per dashboard tab
   (needs sections 0 and 1 above: Config, ProjectMaster, ProjectAlias, dim_Project, stg_*)

     vw_Dash_1_Executive       Project x Year x Line_Item   (tall)  -> KPI strip, map, trend, waterfall
     vw_Dash_2_Marketing       Channel x Project x Year x Metric (tall) -> funnel, channel scorecard, spend
     vw_Dash_3_Sales_Inventory Project x Unit_Type          (wide)  -> absorption, aging, price, discount
     vw_Dash_4_Property        Project                      (wide)  -> occupancy, expiry, churn, SLA, health
     vw_Dash_5_Construction    Project                      (wide)  -> SPI / CPI, overrun, delivery risk
     vw_Dash_6_Finance         Project                      (wide)  -> aging, collection, cap rate, ROI
     vw_Dash_7_WhatIf          Project x 125 scenarios      (wide)  -> simulation sliders
   Ratios are fractions (0.25 = 25%).
   ===================================================================== */

/* ---------------------------------------------------------------------
   1. EXECUTIVE – tall. Amount is signed (costs negative).
      Line_Type: Memo (sales, not cash) | Flow | Subtotal.
      Sum only Line_Type = 'Flow' for totals; use Subtotal rows as the waterfall totals.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_1_Executive AS
WITH F AS (
    SELECT ProjectKey, Sale_Year AS Report_Year, 'Contracted Sales' AS Line_Item, 0 AS Line_Order, 'Memo' AS Line_Type,
           SUM(Final_Contract_Value) AS Amount, COUNT(*) AS Item_Count
    FROM bi.stg_Contracts GROUP BY ProjectKey, Sale_Year
    UNION ALL
    SELECT a.ProjectKey, YEAR(a.Actual_Payment_Date), 'Installments Collected', 1, 'Flow', SUM(a.Amount_Paid), 0
    FROM bi.stg_AR a CROSS JOIN bi.Config c
    WHERE a.Stream = 'Installment' AND a.Actual_Payment_Date <= c.AsOfDate AND a.Amount_Paid > 0
    GROUP BY a.ProjectKey, YEAR(a.Actual_Payment_Date)
    UNION ALL
    SELECT a.ProjectKey, YEAR(a.Actual_Payment_Date), 'Rent Collected', 2, 'Flow', SUM(a.Amount_Paid), 0
    FROM bi.stg_AR a CROSS JOIN bi.Config c
    WHERE a.Stream = 'Rent' AND a.Actual_Payment_Date <= c.AsOfDate AND a.Amount_Paid > 0
    GROUP BY a.ProjectKey, YEAR(a.Actual_Payment_Date)
    UNION ALL
    SELECT ProjectKey, Posting_Year, 'Sales Commissions', 3, 'Flow', -SUM(Amount), 0 FROM bi.stg_GL WHERE Cost_Group = 'Sales Commissions' GROUP BY ProjectKey, Posting_Year
    UNION ALL
    SELECT ProjectKey, Posting_Year, 'Marketing', 4, 'Flow', -SUM(Amount), 0 FROM bi.stg_GL WHERE Cost_Group = 'Marketing' GROUP BY ProjectKey, Posting_Year
    UNION ALL
    SELECT ProjectKey, Posting_Year, 'Maintenance & FM', 5, 'Flow', -SUM(Amount), 0 FROM bi.stg_GL WHERE Cost_Group = 'Maintenance & FM' GROUP BY ProjectKey, Posting_Year
    UNION ALL
    SELECT ProjectKey, Posting_Year, 'Corporate Overhead', 7, 'Flow', -SUM(Amount), 0 FROM bi.stg_GL WHERE Cost_Group = 'Corporate Overhead' GROUP BY ProjectKey, Posting_Year
    UNION ALL
    SELECT ProjectKey, Posting_Year, 'Development Cost', 8, 'Flow', -SUM(Amount), 0 FROM bi.stg_GL WHERE Cost_Group = 'Development Cost' GROUP BY ProjectKey, Posting_Year),
Sub AS (
    SELECT ProjectKey, Report_Year, 'NOI' AS Line_Item, 6 AS Line_Order, 'Subtotal' AS Line_Type, SUM(Amount) AS Amount, 0 AS Item_Count
    FROM F WHERE Line_Order IN (1, 2, 3, 4, 5) GROUP BY ProjectKey, Report_Year
    UNION ALL
    SELECT ProjectKey, Report_Year, 'Net Cash Result', 9, 'Subtotal', SUM(Amount), 0
    FROM F WHERE Line_Order IN (1, 2, 3, 4, 5, 7, 8) GROUP BY ProjectKey, Report_Year)
SELECT ProjectKey, Report_Year, Line_Item, Line_Order, Line_Type, Amount, Item_Count FROM F
UNION ALL
SELECT ProjectKey, Report_Year, Line_Item, Line_Order, Line_Type, Amount, Item_Count FROM Sub;
GO

/* ---------------------------------------------------------------------
   2. MARKETING – tall. Metric_Group: Funnel (orders 1-6, cumulative "reached stage")
      | Outcome (Won, Lost, Unqualified, Open) | Spend (EGP).
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_2_Marketing AS
WITH L AS (
    SELECT Marketing_Channel, ProjectKey, Lead_Year AS Report_Year,
           COUNT(*) AS S1,
           SUM(CASE WHEN Stage_Order >= 2 THEN 1 ELSE 0 END) AS S2,
           SUM(CASE WHEN Stage_Order >= 3 THEN 1 ELSE 0 END) AS S3,
           SUM(CASE WHEN Stage_Order >= 4 THEN 1 ELSE 0 END) AS S4,
           SUM(CASE WHEN Stage_Order >= 5 THEN 1 ELSE 0 END) AS S5,
           SUM(CASE WHEN Stage_Order >= 6 THEN 1 ELSE 0 END) AS S6,
           SUM(Is_Won) AS Won, SUM(Is_Lost) AS Lost, SUM(Is_Unqualified) AS Unq, SUM(Is_Open) AS Opn
    FROM bi.stg_Leads GROUP BY Marketing_Channel, ProjectKey, Lead_Year)
SELECT Marketing_Channel, ProjectKey, Report_Year, 'Funnel' AS Metric_Group, 1 AS Metric_Order, 'New Inquiry' AS Metric_Name, CAST(S1 AS DECIMAL(19,2)) AS Metric_Value FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Funnel', 2, 'Qualified',            CAST(S2 AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Funnel', 3, 'Site Visit Scheduled', CAST(S3 AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Funnel', 4, 'Site Visit Completed', CAST(S4 AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Funnel', 5, 'Proposal Sent',        CAST(S5 AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Funnel', 6, 'Closed',               CAST(S6 AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Outcome', 7, 'Won',                 CAST(Won AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Outcome', 8, 'Lost',                CAST(Lost AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Outcome', 9, 'Unqualified',         CAST(Unq AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Marketing_Channel, ProjectKey, Report_Year, 'Outcome', 10, 'Open',               CAST(Opn AS DECIMAL(19,2)) FROM L
UNION ALL SELECT Campaign_Channel, ProjectKey, Posting_Year, 'Spend', 11, 'Marketing Spend',      SUM(Amount)
          FROM bi.stg_GL WHERE Cost_Group = 'Marketing' GROUP BY Campaign_Channel, ProjectKey, Posting_Year;
GO

/* ---------------------------------------------------------------------
   3. SALES & INVENTORY – Project x Unit_Type
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_3_Sales_Inventory AS
WITH Stock AS (
    SELECT ProjectKey, Unit_Type, COUNT(*) AS Total_Units,
           SUM(CASE WHEN Inventory_Bucket = 'Sold'      THEN 1 ELSE 0 END) AS Sold_Units,
           SUM(CASE WHEN Inventory_Bucket = 'Reserved'  THEN 1 ELSE 0 END) AS Reserved_Units,
           SUM(CASE WHEN Inventory_Bucket = 'Available' THEN 1 ELSE 0 END) AS Available_Units,
           SUM(CASE WHEN Inventory_Bucket LIKE 'Pipeline%' THEN 1 ELSE 0 END) AS Pipeline_Units,
           SUM(CASE WHEN Inventory_Bucket IN ('Available', 'Reserved') THEN Base_Price_EGP ELSE 0 END) AS Unsold_Value_EGP,
           SUM(CASE WHEN Inventory_Bucket IN ('Available', 'Reserved') AND Days_Since_Listing > 365 THEN 1 ELSE 0 END) AS Unsold_Over_1Y_Units,
           AVG(CASE WHEN Inventory_Bucket IN ('Available', 'Reserved') THEN CAST(Days_Since_Listing AS FLOAT) END) AS Avg_Unsold_Days_On_Market
    FROM bi.stg_Units GROUP BY ProjectKey, Unit_Type),
Rec AS (
    SELECT k.ProjectKey, k.Unit_Type, COUNT(*) AS Sales_Last_6M
    FROM bi.stg_Contracts k CROSS JOIN bi.Config c
    WHERE k.Is_Orphan_Unit = 0 AND k.Sale_Date > DATEADD(MONTH, -6, c.AsOfDate)
    GROUP BY k.ProjectKey, k.Unit_Type),
Px AS (
    SELECT s.ProjectKey, s.Unit_Type, COUNT(*) AS Contracts, SUM(s.Area_Sqm) AS Area_Sqm,
           SUM(s.Base_Price_EGP) AS Target_Value, SUM(s.List_Price) AS List_Value,
           SUM(s.Discount_Amount) AS Discount_Value, SUM(s.Final_Contract_Value) AS Final_Value,
           SUM(CASE WHEN s.Discount_Pct > k.Discount_Alert_Pct THEN 1 ELSE 0 END) AS High_Discount_Deals
    FROM bi.stg_Contracts s CROSS JOIN bi.Config k
    WHERE s.Is_Orphan_Unit = 0 GROUP BY s.ProjectKey, s.Unit_Type)
SELECT st.ProjectKey, st.Unit_Type, st.Total_Units, st.Sold_Units, st.Reserved_Units, st.Available_Units, st.Pipeline_Units,
       st.Unsold_Value_EGP, st.Unsold_Over_1Y_Units, st.Avg_Unsold_Days_On_Market,
       COALESCE(r.Sales_Last_6M, 0) AS Sales_Last_6M,
       COALESCE(p.Contracts, 0) AS Contracts, p.Area_Sqm, p.Target_Value, p.List_Value, p.Discount_Value, p.Final_Value,
       COALESCE(p.High_Discount_Deals, 0) AS High_Discount_Deals,
       CAST(st.Sold_Units AS FLOAT) / NULLIF(st.Total_Units, 0)                                  AS Sell_Through_Rate,
       CAST(st.Available_Units + st.Reserved_Units AS FLOAT) / NULLIF(COALESCE(r.Sales_Last_6M, 0) / 6.0, 0) AS Months_Of_Inventory,
       (COALESCE(r.Sales_Last_6M, 0) / 6.0) / NULLIF(st.Available_Units + st.Reserved_Units, 0)  AS Monthly_Absorption_Rate,
       CASE WHEN st.Available_Units + st.Reserved_Units = 0 THEN 'Sold out'
            WHEN COALESCE(r.Sales_Last_6M, 0) = 0 THEN 'Stagnant'
            WHEN CAST(st.Available_Units + st.Reserved_Units AS FLOAT) / (r.Sales_Last_6M / 6.0) > cf.Slow_Mover_Months_Inventory THEN 'Slow mover'
            ELSE 'Healthy' END                                                                    AS Absorption_Flag,
       CAST(p.Target_Value AS FLOAT) / NULLIF(p.Area_Sqm, 0)                                      AS Target_Price_Per_Sqm,
       CAST(p.Final_Value  AS FLOAT) / NULLIF(p.Area_Sqm, 0)                                      AS Actual_Price_Per_Sqm,
       CAST(p.Final_Value  AS FLOAT) / NULLIF(p.Target_Value, 0)                                  AS Realization_vs_Target,
       CAST(p.Discount_Value AS FLOAT) / NULLIF(p.List_Value, 0)                                  AS Discount_Pct,
       CAST(p.High_Discount_Deals AS FLOAT) / NULLIF(p.Contracts, 0)                              AS High_Discount_Share
FROM Stock st
LEFT JOIN Rec r ON r.ProjectKey = st.ProjectKey AND r.Unit_Type = st.Unit_Type
LEFT JOIN Px  p ON p.ProjectKey = st.ProjectKey AND p.Unit_Type = st.Unit_Type
CROSS JOIN bi.Config cf;
GO

/* ---------------------------------------------------------------------
   4. PROPERTY – one row per project
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_4_Property AS
WITH Ls AS (
    SELECT l.ProjectKey, COUNT(*) AS Portfolio_Units, SUM(l.Is_Active) AS Occupied_Units,
           SUM(l.Is_Renewed) AS Renewed_Units, SUM(l.Is_Expired_Not_Renewed) AS Expired_Not_Renewed, SUM(l.Is_Terminated_Early) AS Terminated_Early,
           SUM(CASE WHEN l.Is_Active = 1 THEN l.Annual_Rent  ELSE 0 END) AS Active_Annual_Rent,
           SUM(CASE WHEN l.Is_Active = 1 THEN l.Monthly_Rent ELSE 0 END) AS Active_Monthly_Rent,
           SUM(CASE WHEN l.Is_Active = 1 THEN l.Area_Sqm ELSE 0 END)     AS Occupied_Area_Sqm,
           SUM(CASE WHEN l.Is_Expired_Not_Renewed + l.Is_Terminated_Early > 0 THEN l.Area_Sqm ELSE 0 END) AS Vacant_Area_Sqm,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry BETWEEN 0 AND c.Expiry_Window_Days THEN 1 ELSE 0 END) AS Expiring_In_Window,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry BETWEEN 0 AND c.Expiry_Window_Days THEN l.Annual_Rent ELSE 0 END) AS Rent_Expiring_In_Window,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry <= 30 THEN 1 ELSE 0 END) AS Exp_0_30,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry BETWEEN 31 AND 90 THEN 1 ELSE 0 END) AS Exp_31_90,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry BETWEEN 91 AND 180 THEN 1 ELSE 0 END) AS Exp_91_180,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry BETWEEN 181 AND 365 THEN 1 ELSE 0 END) AS Exp_181_365,
           SUM(CASE WHEN l.Is_Active = 1 AND l.Days_To_Expiry > 365 THEN 1 ELSE 0 END) AS Exp_Over_365
    FROM bi.stg_Leases l CROSS JOIN bi.Config c GROUP BY l.ProjectKey),
Rc AS (
    SELECT ProjectKey, SUM(Amount_Due) AS Rent_Due, SUM(Amount_Paid) AS Rent_Paid, SUM(Past_Due_Amount) AS Rent_Past_Due
    FROM bi.stg_AR WHERE Stream = 'Rent' AND Is_Due = 1 GROUP BY ProjectKey),
Tk AS (
    SELECT ProjectKey, COUNT(*) AS Tickets, SUM(Is_Open) AS Open_Tickets, SUM(Is_Closed) AS Closed_Tickets,
           SUM(Is_SLA_Breached) AS SLA_Breached, SUM(Is_Within_SLA) AS Within_SLA,
           SUM(CASE WHEN Is_Closed = 1 THEN Resolution_Hours ELSE 0 END) AS Resolution_Hours_Sum
    FROM bi.stg_Tickets GROUP BY ProjectKey),
M AS (
    SELECT Ls.*, Rc.Rent_Due, Rc.Rent_Paid, Rc.Rent_Past_Due, Tk.Tickets, Tk.Open_Tickets, Tk.Closed_Tickets, Tk.SLA_Breached, Tk.Within_SLA,
           CAST(Ls.Occupied_Units AS FLOAT) / NULLIF(Ls.Portfolio_Units, 0) AS Occupancy_Rate,
           CAST(Ls.Renewed_Units AS FLOAT) / NULLIF(Ls.Renewed_Units + Ls.Expired_Not_Renewed, 0) AS Renewal_Rate,
           CAST(Ls.Expired_Not_Renewed + Ls.Terminated_Early AS FLOAT) / NULLIF(Ls.Renewed_Units + Ls.Expired_Not_Renewed + Ls.Terminated_Early, 0) AS Churn_Rate,
           CAST(Rc.Rent_Paid AS FLOAT) / NULLIF(Rc.Rent_Due, 0) AS Rent_Collection_Rate,
           CAST(Tk.SLA_Breached AS FLOAT) / NULLIF(Tk.SLA_Breached + Tk.Within_SLA, 0) AS SLA_Breach_Rate,
           CAST(Tk.Resolution_Hours_Sum AS FLOAT) / NULLIF(Tk.Closed_Tickets, 0) AS Avg_Resolution_Hours,
           CAST(Ls.Rent_Expiring_In_Window AS FLOAT) / NULLIF(Ls.Active_Annual_Rent, 0) AS Rent_Expiring_Share,
           Ls.Vacant_Area_Sqm * (CAST(Ls.Active_Monthly_Rent AS FLOAT) / NULLIF(Ls.Occupied_Area_Sqm, 0)) AS Est_Monthly_Rent_Lost
    FROM Ls LEFT JOIN Rc ON Rc.ProjectKey = Ls.ProjectKey LEFT JOIN Tk ON Tk.ProjectKey = Ls.ProjectKey),
F AS (
    SELECT M.*, AVG(Occupancy_Rate) OVER () AS Avg_Occ, AVG(Churn_Rate) OVER () AS Avg_Churn,
           AVG(Rent_Collection_Rate) OVER () AS Avg_Coll, AVG(SLA_Breach_Rate) OVER () AS Avg_SLA
    FROM M),
W AS (
    SELECT F.*, (CASE WHEN Occupancy_Rate < Avg_Occ THEN 1 ELSE 0 END + CASE WHEN Churn_Rate > Avg_Churn THEN 1 ELSE 0 END
               + CASE WHEN Rent_Collection_Rate < Avg_Coll THEN 1 ELSE 0 END + CASE WHEN SLA_Breach_Rate > Avg_SLA THEN 1 ELSE 0 END) AS Warning_Count
    FROM F)
SELECT W.*, CASE WHEN Warning_Count >= 3 THEN 'Operational problem' WHEN Warning_Count = 2 THEN 'Watch' ELSE 'Healthy' END AS Health_Status
FROM W;
GO

/* ---------------------------------------------------------------------
   5. CONSTRUCTION – one row per project (earned value + delivery risk)
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_5_Construction AS
WITH Ph AS (
    SELECT m.ProjectKey, m.Approved_Budget, m.Actual_Cost, m.Planned_Value, m.Earned_Value, m.Is_Suspect_Cost,
           m.Approved_Budget * (1 - m.Actual_Pct / 100.0) AS Remaining_Work_Cost,
           CASE WHEN m.Planned_Pct = 0 THEN 'Not started'
                WHEN CAST(m.Earned_Value AS FLOAT) / NULLIF(m.Planned_Value, 0) >= c.SPI_On_Track THEN 'On track'
                WHEN CAST(m.Earned_Value AS FLOAT) / NULLIF(m.Planned_Value, 0) >= c.SPI_Delayed  THEN 'At risk'
                ELSE 'Delayed' END AS Phase_Status
    FROM bi.stg_Milestones m CROSS JOIN bi.Config c),
P AS (
    SELECT ProjectKey, COUNT(*) AS Phases, SUM(Approved_Budget) AS Total_Budget, SUM(Actual_Cost) AS Actual_Cost,
           SUM(Planned_Value) AS Planned_Value, SUM(Earned_Value) AS Earned_Value, SUM(Remaining_Work_Cost) AS Remaining_Work_Cost,
           SUM(CASE WHEN Phase_Status = 'Delayed'  THEN 1 ELSE 0 END) AS Delayed_Phases,
           SUM(CASE WHEN Phase_Status = 'At risk'  THEN 1 ELSE 0 END) AS At_Risk_Phases,
           SUM(CASE WHEN Phase_Status = 'On track' THEN 1 ELSE 0 END) AS On_Track_Phases,
           SUM(Is_Suspect_Cost) AS Suspect_Cost_Phases
    FROM Ph GROUP BY ProjectKey),
S AS (
    SELECT ProjectKey, SUM(Final_Contract_Value) AS Contracted_Sales,
           SUM(CASE WHEN Current_Status = 'Sold' THEN 1 ELSE 0 END) AS Undelivered_Sold_Units,
           SUM(CASE WHEN Current_Status = 'Sold' THEN Final_Contract_Value ELSE 0 END) AS Undelivered_Contract_Value
    FROM bi.stg_Contracts GROUP BY ProjectKey),
B AS (
    SELECT P.*, S.Contracted_Sales, COALESCE(S.Undelivered_Sold_Units, 0) AS Undelivered_Sold_Units,
           COALESCE(S.Undelivered_Contract_Value, 0) AS Undelivered_Contract_Value,
           CAST(P.Planned_Value AS FLOAT) / NULLIF(P.Total_Budget, 0) AS Planned_Progress,
           CAST(P.Earned_Value  AS FLOAT) / NULLIF(P.Total_Budget, 0) AS Actual_Progress,
           CAST(P.Earned_Value  AS FLOAT) / NULLIF(P.Planned_Value, 0) AS SPI,
           CAST(P.Earned_Value  AS FLOAT) / NULLIF(P.Actual_Cost, 0)  AS CPI
    FROM P LEFT JOIN S ON S.ProjectKey = P.ProjectKey)
SELECT B.*,
       CAST(B.Total_Budget AS FLOAT) / NULLIF(B.CPI, 0)                                  AS Estimate_At_Completion,
       CAST(B.Total_Budget AS FLOAT) / NULLIF(B.CPI, 0) - B.Total_Budget                 AS Forecast_Overrun,
       (CAST(B.Total_Budget AS FLOAT) / NULLIF(B.CPI, 0) - B.Total_Budget) / NULLIF(B.Total_Budget, 0) AS Forecast_Overrun_Pct,
       CASE WHEN B.SPI >= c.SPI_On_Track THEN 'On track' WHEN B.SPI >= c.SPI_Delayed THEN 'At risk' ELSE 'Delayed' END AS Schedule_Status,
       CASE WHEN B.SPI >= c.SPI_On_Track THEN 0 ELSE B.Undelivered_Contract_Value END    AS Contract_Value_At_Risk,
       CASE WHEN B.SPI >= c.SPI_On_Track THEN 0 ELSE B.Undelivered_Contract_Value * c.Delay_Penalty_Rate_Per_Month END AS Est_Penalty_Per_Month_Of_Delay,
       CASE WHEN B.SPI >= c.SPI_On_Track THEN 0 ELSE CAST(B.Undelivered_Contract_Value AS FLOAT) / NULLIF(B.Contracted_Sales, 0) END AS At_Risk_Share_Of_Sales
FROM B CROSS JOIN bi.Config c;
GO

/* ---------------------------------------------------------------------
   6. FINANCE & INVESTMENT – one row per project
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_6_Finance AS
WITH Ar AS (
    SELECT a.ProjectKey,
           SUM(CASE WHEN a.Actual_Payment_Date <= c.AsOfDate THEN a.Amount_Paid ELSE 0 END) AS Total_Collected,
           SUM(CASE WHEN a.Stream = 'Rent' AND a.Actual_Payment_Date > DATEADD(MONTH, -12, c.AsOfDate) AND a.Actual_Payment_Date <= c.AsOfDate THEN a.Amount_Paid ELSE 0 END) AS Rent_Collected_12M,
           SUM(CASE WHEN a.Is_Due = 1 THEN a.Amount_Due  ELSE 0 END) AS Due_To_Date,
           SUM(CASE WHEN a.Is_Due = 1 THEN a.Amount_Paid ELSE 0 END) AS Paid_Against_Due,
           SUM(a.Past_Due_Amount)   AS Past_Due_Total,
           SUM(a.Future_Receivable) AS Future_Receivables,
           SUM(CASE WHEN a.Aging_Bucket = 'B. 1-30 Days'     THEN a.Outstanding ELSE 0 END) AS Aging_1_30,
           SUM(CASE WHEN a.Aging_Bucket = 'C. 31-90 Days'    THEN a.Outstanding ELSE 0 END) AS Aging_31_90,
           SUM(CASE WHEN a.Aging_Bucket = 'D. 91-180 Days'   THEN a.Outstanding ELSE 0 END) AS Aging_91_180,
           SUM(CASE WHEN a.Aging_Bucket = 'E. 181-365 Days'  THEN a.Outstanding ELSE 0 END) AS Aging_181_365,
           SUM(CASE WHEN a.Aging_Bucket = 'F. Over 365 Days' THEN a.Outstanding ELSE 0 END) AS Aging_Over_365
    FROM bi.stg_AR a CROSS JOIN bi.Config c GROUP BY a.ProjectKey),
Gl AS (
    SELECT g.ProjectKey, SUM(g.Amount) AS Total_Expenses,
           SUM(CASE WHEN g.Cost_Group = 'Development Cost'  THEN g.Amount ELSE 0 END) AS Development_Cost,
           SUM(CASE WHEN g.Cost_Group = 'Marketing'         THEN g.Amount ELSE 0 END) AS Marketing_Total,
           SUM(CASE WHEN g.Cost_Group = 'Sales Commissions' THEN g.Amount ELSE 0 END) AS Commission_Posted,
           SUM(CASE WHEN g.Cost_Group = 'Maintenance & FM' AND g.Posting_Date > DATEADD(MONTH, -12, c.AsOfDate) AND g.Posting_Date <= c.AsOfDate THEN g.Amount ELSE 0 END) AS Maintenance_12M,
           SUM(CASE WHEN g.Cost_Group IN ('Marketing', 'Sales Commissions', 'Maintenance & FM', 'Corporate Overhead') THEN g.Amount ELSE 0 END) AS Operating_Costs
    FROM bi.stg_GL g CROSS JOIN bi.Config c GROUP BY g.ProjectKey),
Sl AS (
    SELECT ProjectKey, SUM(Final_Contract_Value) AS Contracted_Sales, SUM(Commission_Amount) AS Commission_Accrued
    FROM bi.stg_Contracts GROUP BY ProjectKey),
B AS (
    SELECT p.ProjectKey, p.Project_Name, p.Region_EN, p.Region_AR,
           COALESCE(Sl.Contracted_Sales, 0) AS Contracted_Sales, COALESCE(Ar.Total_Collected, 0) AS Total_Collected,
           COALESCE(Ar.Due_To_Date, 0) AS Due_To_Date, COALESCE(Ar.Paid_Against_Due, 0) AS Paid_Against_Due,
           COALESCE(Ar.Past_Due_Total, 0) AS Past_Due_Total, COALESCE(Ar.Future_Receivables, 0) AS Future_Receivables,
           COALESCE(Ar.Aging_1_30, 0) AS Aging_1_30, COALESCE(Ar.Aging_31_90, 0) AS Aging_31_90, COALESCE(Ar.Aging_91_180, 0) AS Aging_91_180,
           COALESCE(Ar.Aging_181_365, 0) AS Aging_181_365, COALESCE(Ar.Aging_Over_365, 0) AS Aging_Over_365,
           COALESCE(Gl.Total_Expenses, 0) AS Total_Expenses, COALESCE(Gl.Development_Cost, 0) AS Development_Cost,
           COALESCE(Gl.Marketing_Total, 0) AS Marketing_Total, COALESCE(Gl.Commission_Posted, 0) AS Commission_Posted,
           COALESCE(Gl.Operating_Costs, 0) AS Operating_Costs, COALESCE(Sl.Commission_Accrued, 0) AS Commission_Accrued,
           COALESCE(Ar.Rent_Collected_12M, 0) AS Rent_Collected_12M, COALESCE(Gl.Maintenance_12M, 0) AS Maintenance_12M
    FROM bi.dim_Project p
    LEFT JOIN Ar ON Ar.ProjectKey = p.ProjectKey LEFT JOIN Gl ON Gl.ProjectKey = p.ProjectKey LEFT JOIN Sl ON Sl.ProjectKey = p.ProjectKey
    WHERE p.ProjectKey <> 'UNK')
SELECT B.*,
       B.Rent_Collected_12M - B.Maintenance_12M                                                        AS NOI_12M,
       B.Commission_Accrued - B.Commission_Posted                                                      AS Commission_Gap,
       CAST(B.Paid_Against_Due AS FLOAT) / NULLIF(B.Due_To_Date, 0)                                    AS Collection_Efficiency,
       CAST(B.Past_Due_Total AS FLOAT)   / NULLIF(B.Due_To_Date, 0)                                    AS Past_Due_Rate,
       CAST(B.Aging_Over_365 AS FLOAT)   / NULLIF(B.Past_Due_Total, 0)                                 AS Over_365_Share_Of_Past_Due,
       CAST(B.Rent_Collected_12M - B.Maintenance_12M AS FLOAT) / NULLIF(B.Development_Cost, 0)         AS Cap_Rate,
       CAST(B.Total_Collected - B.Total_Expenses AS FLOAT) / NULLIF(B.Total_Expenses, 0)               AS Cash_ROI,
       CAST(B.Total_Collected + B.Past_Due_Total + B.Future_Receivables - B.Total_Expenses AS FLOAT) / NULLIF(B.Total_Expenses, 0) AS Projected_ROI_If_All_Collected,
       CAST(B.Total_Collected AS FLOAT)  / NULLIF(B.Contracted_Sales, 0)                               AS Cash_Conversion,
       CAST(B.Marketing_Total AS FLOAT)  / NULLIF(B.Contracted_Sales, 0)                               AS Marketing_Pct_Of_Sales,
       CAST(B.Operating_Costs AS FLOAT)  / NULLIF(B.Total_Collected, 0)                                AS Operating_Cost_Ratio
FROM B;
GO

/* ---------------------------------------------------------------------
   7. WHAT-IF – Project x 125 scenarios (5 default shocks x 5 maintenance x 5 material)
      Default_Shock = percentage POINTS added to the historical past-due rate.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW bi.vw_Dash_7_WhatIf AS
WITH R AS (
    SELECT a.ProjectKey,
           SUM(CASE WHEN a.Stream = 'Installment' AND a.Due_Date > c.AsOfDate AND a.Due_Date <= DATEADD(MONTH, 12, c.AsOfDate) THEN a.Future_Receivable ELSE 0 END) AS Inst_Receipts,
           SUM(CASE WHEN a.Stream = 'Rent'        AND a.Due_Date > c.AsOfDate AND a.Due_Date <= DATEADD(MONTH, 12, c.AsOfDate) THEN a.Future_Receivable ELSE 0 END) AS Rent_Receipts,
           CAST(SUM(CASE WHEN a.Stream = 'Installment' THEN a.Past_Due_Amount ELSE 0 END) AS FLOAT)
               / NULLIF(SUM(CASE WHEN a.Stream = 'Installment' AND a.Is_Due = 1 THEN a.Amount_Due ELSE 0 END), 0) AS Inst_Default,
           CAST(SUM(CASE WHEN a.Stream = 'Rent' THEN a.Past_Due_Amount ELSE 0 END) AS FLOAT)
               / NULLIF(SUM(CASE WHEN a.Stream = 'Rent' AND a.Is_Due = 1 THEN a.Amount_Due ELSE 0 END), 0) AS Rent_Default
    FROM bi.stg_AR a CROSS JOIN bi.Config c GROUP BY a.ProjectKey),
E AS (
    SELECT g.ProjectKey,
           SUM(CASE WHEN g.Cost_Group = 'Maintenance & FM' AND g.Posting_Date > DATEADD(MONTH, -12, c.AsOfDate) AND g.Posting_Date <= c.AsOfDate THEN g.Amount ELSE 0 END) AS Maintenance,
           SUM(CASE WHEN g.Cost_Group IN ('Marketing', 'Sales Commissions', 'Corporate Overhead')
                     AND g.Posting_Date > DATEADD(MONTH, -12, c.AsOfDate) AND g.Posting_Date <= c.AsOfDate THEN g.Amount ELSE 0 END) AS Other_Opex
    FROM bi.stg_GL g CROSS JOIN bi.Config c GROUP BY g.ProjectKey),
C AS (
    SELECT ProjectKey, SUM(Approved_Budget * (1 - Actual_Pct / 100.0)) AS Construction_Remaining FROM bi.stg_Milestones GROUP BY ProjectKey),
Base AS (
    SELECT p.ProjectKey, COALESCE(R.Inst_Receipts, 0) AS Inst_Receipts, COALESCE(R.Rent_Receipts, 0) AS Rent_Receipts,
           COALESCE(R.Inst_Default, 0) AS Inst_Default, COALESCE(R.Rent_Default, 0) AS Rent_Default,
           COALESCE(E.Maintenance, 0) AS Maintenance, COALESCE(E.Other_Opex, 0) AS Other_Opex,
           COALESCE(C.Construction_Remaining, 0) AS Construction_Remaining
    FROM bi.ProjectMaster p LEFT JOIN R ON R.ProjectKey = p.ProjectKey LEFT JOIN E ON E.ProjectKey = p.ProjectKey LEFT JOIN C ON C.ProjectKey = p.ProjectKey
    WHERE p.ProjectKey NOT IN ('UNK', 'LEG')),
D AS (SELECT 1 AS Idx, 0.000 AS Shock UNION ALL SELECT 2, 0.025 UNION ALL SELECT 3, 0.050 UNION ALL SELECT 4, 0.075 UNION ALL SELECT 5, 0.100),
Mt AS (SELECT 1 AS Idx, 0.00 AS Shock UNION ALL SELECT 2, 0.05 UNION ALL SELECT 3, 0.10 UNION ALL SELECT 4, 0.15 UNION ALL SELECT 5, 0.20),
S AS (
    SELECT b.*, d.Shock AS Default_Shock, m.Shock AS Maintenance_Shock, x.Shock AS Material_Shock,
           d.Idx * 100 + m.Idx * 10 + x.Idx AS Scenario_Key, cf.Material_Cost_Share,
           CASE WHEN b.Inst_Default + d.Shock > 1 THEN 1.0 ELSE b.Inst_Default + d.Shock END AS Inst_Default_Scn,
           CASE WHEN b.Rent_Default + d.Shock > 1 THEN 1.0 ELSE b.Rent_Default + d.Shock END AS Rent_Default_Scn
    FROM Base b CROSS JOIN D d CROSS JOIN Mt m CROSS JOIN Mt x CROSS JOIN bi.Config cf),
U AS (
    SELECT S.ProjectKey, S.Scenario_Key, S.Default_Shock, S.Maintenance_Shock, S.Material_Shock,
           CASE WHEN S.Scenario_Key = 111 THEN 1 ELSE 0 END AS Is_Base_Case,
           S.Inst_Receipts * (1 - S.Inst_Default) + S.Rent_Receipts * (1 - S.Rent_Default)         AS Receipts_Base,
           S.Inst_Receipts * (1 - S.Inst_Default_Scn) + S.Rent_Receipts * (1 - S.Rent_Default_Scn) AS Receipts_Scenario,
           S.Maintenance                                       AS Maintenance_Base,
           S.Maintenance * (1 + S.Maintenance_Shock)           AS Maintenance_Scenario,
           S.Construction_Remaining                            AS Construction_Base,
           S.Construction_Remaining * (1 + S.Material_Shock * S.Material_Cost_Share) AS Construction_Scenario,
           S.Other_Opex,
           S.Rent_Receipts * (1 - S.Rent_Default) - S.Maintenance                                  AS NOI_Base,
           S.Rent_Receipts * (1 - S.Rent_Default_Scn) - S.Maintenance * (1 + S.Maintenance_Shock)  AS NOI_Scenario
    FROM S)
SELECT U.*,
       U.Receipts_Base     - U.Maintenance_Base     - U.Other_Opex - U.Construction_Base     AS Net_Cash_Base,
       U.Receipts_Scenario - U.Maintenance_Scenario - U.Other_Opex - U.Construction_Scenario AS Net_Cash_Scenario,
       (U.Receipts_Scenario - U.Maintenance_Scenario - U.Other_Opex - U.Construction_Scenario)
         - (U.Receipts_Base - U.Maintenance_Base - U.Other_Opex - U.Construction_Base)        AS Net_Cash_Impact,
       U.NOI_Scenario - U.NOI_Base                                                            AS NOI_Impact
FROM U;
GO
/* =====================================================================
   KPI CATALOG (lean set) – tall views need a small DAX measure, wide views have the column ready
   Pattern for tall views:  Metric = CALCULATE(SUM(v[Metric_Value]), v[Metric_Name] = "Won")
   ===================================================================== */
DROP TABLE IF EXISTS bi.KPI_Catalog_Lean;
CREATE TABLE bi.KPI_Catalog_Lean (
    Tab           NVARCHAR(30)  NOT NULL,
    KPI_Name      NVARCHAR(80)  NOT NULL,
    KPI_Name_AR   NVARCHAR(80)  NOT NULL,
    Definition    NVARCHAR(300) NOT NULL,
    Source_View   NVARCHAR(40)  NOT NULL,
    Source_Column NVARCHAR(80)  NOT NULL,
    Is_New        BIT           NOT NULL
);
INSERT INTO bi.KPI_Catalog_Lean VALUES
 ('1 Executive', 'Contracted Sales', N'المبيعات التعاقدية', 'SUM(Amount) where Line_Item = Contracted Sales', 'vw_Dash_1_Executive', 'Amount', 0),
 ('1 Executive', 'Cash Collected', N'إجمالي المحصل', 'SUM(Amount) where Line_Item in (Installments Collected, Rent Collected)', 'vw_Dash_1_Executive', 'Amount', 0),
 ('1 Executive', 'NOI', N'صافي الدخل التشغيلي', 'Subtotal row NOI = collections - commissions - marketing - maintenance', 'vw_Dash_1_Executive', 'Amount', 0),
 ('1 Executive', 'Net Cash Result', N'صافي النتيجة النقدية', 'Subtotal row Net Cash Result = NOI - overhead - development cost', 'vw_Dash_1_Executive', 'Amount', 0),
 ('1 Executive', 'Cash Conversion', N'تحويل المبيعات إلى كاش', 'Total collected / contracted sales', 'vw_Dash_6_Finance', 'Cash_Conversion', 1),
 ('2 Marketing', 'Stage Drop-off', N'فقد العملاء بين المراحل', '1 - (stage Metric_Value / previous stage Metric_Value) for Funnel metrics', 'vw_Dash_2_Marketing', 'Metric_Value', 1),
 ('2 Marketing', 'Lead-to-Won Rate', N'معدل التحويل', 'Won / New Inquiry', 'vw_Dash_2_Marketing', 'Metric_Value', 0),
 ('2 Marketing', 'Unqualified Rate', N'نسبة غير الجادين', 'Unqualified / New Inquiry', 'vw_Dash_2_Marketing', 'Metric_Value', 0),
 ('2 Marketing', 'Cost Per Won Lead', N'تكلفة العميل المكتسب', 'Marketing Spend / Won, per channel', 'vw_Dash_2_Marketing', 'Metric_Value', 0),
 ('2 Marketing', 'Spend Share vs Won Share', N'حصة الإنفاق مقابل حصة النتائج', 'Channel share of paid spend divided by its share of wins among paid channels', 'vw_Dash_2_Marketing', 'Metric_Value', 1),
 ('2 Marketing', 'Marketing % of Sales', N'التسويق من المبيعات', 'Marketing cost / contracted sales', 'vw_Dash_6_Finance', 'Marketing_Pct_Of_Sales', 1),
 ('3 Sales', 'Months of Inventory', N'شهور المخزون', '(Available + Reserved) / average monthly sales of last 6 months', 'vw_Dash_3_Sales_Inventory', 'Months_Of_Inventory', 0),
 ('3 Sales', 'Absorption Flag', N'تنبيه بطء البيع', 'Healthy / Slow mover / Stagnant / Sold out', 'vw_Dash_3_Sales_Inventory', 'Absorption_Flag', 0),
 ('3 Sales', 'Unsold Value Locked', N'قيمة المخزون غير المباع', 'Base value of Available + Reserved units', 'vw_Dash_3_Sales_Inventory', 'Unsold_Value_EGP', 1),
 ('3 Sales', 'Unsold Over 1 Year', N'وحدات معروضة أكثر من سنة', 'Unsold units listed more than 365 days', 'vw_Dash_3_Sales_Inventory', 'Unsold_Over_1Y_Units', 1),
 ('3 Sales', 'Price Realization', N'تحقيق السعر المستهدف', 'Final contract value / ERP base price', 'vw_Dash_3_Sales_Inventory', 'Realization_vs_Target', 0),
 ('3 Sales', 'High Discount Share', N'نسبة الصفقات ذات الخصم العالي', 'Deals above Config.Discount_Alert_Pct / all deals', 'vw_Dash_3_Sales_Inventory', 'High_Discount_Share', 1),
 ('4 Property', 'Occupancy Rate', N'نسبة الإشغال', 'Active leases / units with a lease record', 'vw_Dash_4_Property', 'Occupancy_Rate', 0),
 ('4 Property', 'Rent Expiring Share', N'نسبة الإيجار المنتهي قريبا', 'Annual rent of leases ending within the window / active annual rent', 'vw_Dash_4_Property', 'Rent_Expiring_Share', 1),
 ('4 Property', 'Est. Monthly Rent Lost', N'إيجار شهري مفقود', 'Vacant area x average rent per sqm', 'vw_Dash_4_Property', 'Est_Monthly_Rent_Lost', 0),
 ('4 Property', 'Renewal / Churn Rate', N'التجديد والمغادرة', 'Renewed / (Renewed + Expired); (Expired + Terminated) / ended leases', 'vw_Dash_4_Property', 'Renewal_Rate / Churn_Rate', 0),
 ('4 Property', 'Property Health', N'حالة الأصل', 'Metrics worse than portfolio average: occupancy, churn, collection, SLA', 'vw_Dash_4_Property', 'Health_Status', 0),
 ('5 Construction', 'SPI / CPI', N'مؤشر الجدول والتكلفة', 'Earned value / planned value; earned value / actual cost', 'vw_Dash_5_Construction', 'SPI / CPI', 0),
 ('5 Construction', 'Forecast Overrun %', N'نسبة التجاوز المتوقع', '(Budget / CPI - Budget) / Budget', 'vw_Dash_5_Construction', 'Forecast_Overrun_Pct', 1),
 ('5 Construction', 'At-Risk Share of Sales', N'نسبة المبيعات المعرضة', 'Undelivered contract value in lagging projects / contracted sales', 'vw_Dash_5_Construction', 'At_Risk_Share_Of_Sales', 1),
 ('5 Construction', 'Est. Penalty per Month', N'غرامة تأخير شهرية', 'At-risk value x Config.Delay_Penalty_Rate_Per_Month (assumption)', 'vw_Dash_5_Construction', 'Est_Penalty_Per_Month_Of_Delay', 0),
 ('6 Finance', 'Past-Due Rate', N'نسبة المتأخرات', 'Past-due amount / amount due to date', 'vw_Dash_6_Finance', 'Past_Due_Rate', 1),
 ('6 Finance', 'Over-365 Share of Past Due', N'نسبة المتأخرات فوق سنة', 'Aging over 365 days / total past due', 'vw_Dash_6_Finance', 'Over_365_Share_Of_Past_Due', 1),
 ('6 Finance', 'Operating Cost Ratio', N'نسبة التكاليف التشغيلية', '(Marketing + commissions + maintenance + overhead) / cash collected', 'vw_Dash_6_Finance', 'Operating_Cost_Ratio', 1),
 ('6 Finance', 'Cap Rate', N'معدل الرسملة', 'NOI of last 12 months / development cost', 'vw_Dash_6_Finance', 'Cap_Rate', 0),
 ('6 Finance', 'Cash ROI / Projected ROI', N'العائد النقدي والمتوقع', '(Collected - expenses) / expenses; same including all receivables', 'vw_Dash_6_Finance', 'Cash_ROI / Projected_ROI_If_All_Collected', 0),
 ('6 Finance', 'Commission Gap', N'فجوة العمولات', 'Commission implied by contracts - commission posted in GL', 'vw_Dash_6_Finance', 'Commission_Gap', 0),
 ('7 What-If', 'Net Cash Impact', N'أثر السيناريو على الكاش', 'Scenario net cash - base net cash (12 months)', 'vw_Dash_7_WhatIf', 'Net_Cash_Impact', 0),
 ('7 What-If', 'Net Cash Impact %', N'أثر السيناريو بالنسبة', 'Net_Cash_Impact / ABS(Net_Cash_Base)', 'vw_Dash_7_WhatIf', 'Net_Cash_Impact', 1);
GO
