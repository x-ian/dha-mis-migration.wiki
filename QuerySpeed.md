## Tools for speed evaluation

* ODBC logging for ODBC connection on local frontend system
* MSSQL Server Profiler (e.g. accessible via SSMS menu Tools). Can also be used to dig closer to the source of a generic ODBC fail error message from within Access. If the problematic statement is found in the log, it can be copy/pasted into a query windows, executed and then (hopefully) receive better diagnostic information.
* MSSQL Activity Monitor for a database engine (accessible via SSMS context menu on database engine, Recent expensive queries)
* MSSQL Index analyse [[http://blog.sqlauthority.com/2011/01/03/sql-server-2008-missing-index-script-download/]] [[https://technet.microsoft.com/en-us/library/jj128029.aspx]] [[https://www.mssqltips.com/sqlservertutorial/256/discovering-unused-indexes/]]
* Automated execution of Access query execution of as many param-less queries as possible (where possible replace parameters of queries with hardcoded test values)
* Profile Access Frontend runtime with self-written VBA code (via profiler/* modules)

## Process for Speed analysis

run CsvQueryDump for both backends
import & save into XLS
import both into access
query link based on field 3 (name), ideally incl. autonumber
copy&paste result back to XLS
change number decimal from . to , (for bloody german XLS)

## Data Entry

### Generic table view

Jumping to end of obs table takes long


### Query optimizations

#### concept_app

Imports with .* from concept_live. But local table structure doesn't (and shouldn't!) have SSMA Timestamp. Replace the .* in Query definition with every single column except SSMA.

#### concept_set_app

Similar to concept_app

#### obs_set_tmptbl_de_update

* Is used to update (Frontend) local temporary Access tables that collect data points for an already entered cohort report of one facility.
* Only contains around 1500 rows, but is updated from 15 million obs and 400000 obs_dimensions.
* Inner joins 2 local and 2 linked tables (obs, obs_dimensions) together
* Takes much longer with MSSQL (not measured, but maybe 4x slower); now around 10 seconds
* SQL Profiler shows, that for one invocation a few 1000 ODBC calls are executed.
* Assumption (without full confirmation): 
    * Nested inner joins prevent query parser from collecting 1500 joined records from MSSQL first and then invoking the update operation. Instead for every update a new request (maybe more precisely a reposition of the cursor) is invoked on MSSQL.
	* Or Access doesn't understand that the parameter (art_clinic_obs_v8.ID) to filter out the majority of records () can also be applied to the obs and obs_dimensions join and need to pull the complete result of the join (15 million records) before it can filter the records.

Optimization attempts:

1 Passthrough queries not possible due to local tables. Also passthrough queries can not be parameterized (as stupid as this sounds)
1 Server-side view between obs and obs_dimensions
    * Very fast, but when used within the update query with the local tables a message 'Operation must use an updatable query' appears. Even though the records from the view are only used as a source to update a local table (also stupid, but true)
1 'Outsourcing' of the join between obs and obs_dimensions in a dedicated select query in Access. When used standalone (not within the update query), it is also very fast. However when used in the update query, performance goes back to MSSQL slow speed.
1. Separating the select from update query between obs and obs_dimensions with the same parameter as the update query  ((obs_dimensions.art_clinic_obs_id)=[Forms]![art_clinic_obs_v8]![ID]). This appears to give Access the hint to first properly filter the obs and obs_dimensions join and then use the result for the update operation, hence back to Access-only fast execution time.

obs_set_tmptbl_de_update_BASE: 
```sql
SELECT obs.ID, obs.obs_dimensions_ID, obs.data_element, obs.data_value, obs_dimensions.art_clinic_obs_id, obs_dimensions.period_report, obs_dimensions.sub_group, obs_dimensions.User, obs_dimensions.TimeStamp
FROM obs INNER JOIN obs_dimensions ON obs.obs_dimensions_ID = obs_dimensions.ID
WHERE (((obs_dimensions.art_clinic_obs_id)=[Forms]![art_clinic_obs_v8]![ID]));
```

obs_set_tmptbl_de_update: 
```sql
UPDATE obs_dim_set_tmptbl INNER JOIN (obs_set_tmptbl INNER JOIN obs_set_tmptbl_de_update_BASE ON obs_set_tmptbl.data_element = obs_set_tmptbl_de_update_BASE.data_element) ON (obs_dim_set_tmptbl.ID = obs_set_tmptbl.obs_dim_set_tmptbl_ID) AND (obs_dim_set_tmptbl.sub_group = obs_set_tmptbl_de_update_BASE.sub_group) AND (obs_dim_set_tmptbl.period_report = obs_set_tmptbl_de_update_BASE.period_report) SET obs_set_tmptbl.data_value_tmp = obs.data_value
WHERE (((obs_set_tmptbl_de_update_BASE.art_clinic_obs_id)=[Forms]![art_clinic_obs_v8]![ID]));
```

#### art_clinic_obs_drug_stocks

Param-less select query with a simple join, returns ~ 900000 rows. Hard to optimize as all the rows are pulled by the client (Access frontend). A simple change to SQL Passthrough query can (slightly) improve the performance.

#### data_entry_stats_page3

To be revalidated: Doesn't appear to be 'significantly too slow' anymore.

Using complex/aggregate functions and complex-ish join with GROUP BY and HAVING clause while using parameters (year and quarter). Access pulls a bigger resultset and applies the functions and aggregation locally. This leads to a lot of data. 12 million rows by the simple join, without any filter and aggregation, 2600 rows for the aggregated resultset being then finally filtered down to the 200 records for one year and quarter.

Solution:
Temporarily hard-coding parameters into select statement and changing the Access functions to MSSQL replacements shows that the query runs (fast enough) on the server. TODO: Validate call in Access query with FIRST('3') changed to fixed '3'. 

```sql

TODO: CAST shouldnt be needed anymore, test with removing it.

SELECT        dbo.obs_dimensions.[User], CAST(dbo.obs_dimensions.TimeStamp AS date) AS EntryDate, COUNT(dbo.obs.ID) AS DataElements, 
                         MIN(CAST(dbo.obs_dimensions.TimeStamp AS time)) AS EntryStart, MAX(CAST(dbo.obs_dimensions.TimeStamp AS time)) AS EntryStop, '3' AS Page, 
                         dbo.code_year_quarter.year, dbo.code_year_quarter.quarter
FROM            dbo.code_year_quarter INNER JOIN
                         dbo.art_clinic_obs INNER JOIN
                         dbo.obs_dimensions ON dbo.art_clinic_obs.ID = dbo.obs_dimensions.art_clinic_obs_id INNER JOIN
                         dbo.obs ON dbo.obs_dimensions.ID = dbo.obs.obs_dimensions_ID ON dbo.code_year_quarter.ID = dbo.art_clinic_obs.year_quarter_id
GROUP BY dbo.obs_dimensions.[User], CAST(dbo.obs_dimensions.TimeStamp AS date), dbo.code_year_quarter.year, dbo.code_year_quarter.quarter
```

Moving this query into a dedicated view (e.g. view_data_entry_stats_page3) and (re-) linking it in Access makes the whole dataset accessible (note that the columns User, EntryDate, year, quarter needs to be specified as unique index columns during linking). Now an Access select query can use this view (Access sees it as an 'ordinary table') and parameters for year ad quarter can be added.

Note: There seems to be a bug in SSMS which leads to an error when using the query designer with above definition ([[https://connect.microsoft.com/SQLServer/feedback/details/587490/cannot-call-methods-on-date]])

data_entry_stats_page3_OPTIMIZED
```sql
SELECT view_data_entry_stats_page3.User, view_data_entry_stats_page3.EntryDate, view_data_entry_stats_page3.DataElements, view_data_entry_stats_page3.EntryStart, view_data_entry_stats_page3.EntryStop, view_data_entry_stats_page3.Page, view_data_entry_stats_page3.Year, view_data_entry_stats_page3.Quarter
FROM view_data_entry_stats_page3
WHERE (((view_data_entry_stats_page3.Year)=[Enter year]) AND ((view_data_entry_stats_page3.Quarter)=[Enter quarter]))
ORDER BY view_data_entry_stats_page3.User DESC;
```

Note that times are displayed/formatted differently. Might cause troubles in additional UNIONS or reports.

Other attempts (just for documentary purpose):
1 However MSSQL views are static in the sense that they can not be parameterized. Typically a client queries the view with an additional WHERE clause to filter the results. But in this case the data of the query is not static (or can be filtered by a simple WHERE clause), but changes depending on the aggregate/HAVING function. Hence moving the query to the server doesn't work.
1. A SQL Passthrough query also doesn't work, as they can not be defined with parameters. Access simply passes them as they are to MSSQL without any additional processing. 
1. One way out could be to create custom stored procedures or inline table value / user defined ([[UDF][https://msdn.microsoft.com/en-us/library/ms186755.aspx]])) functions within MSSQL; similar to [[http://stackoverflow.com/questions/1687279/can-we-pass-parameter-to-a-view-in-sql]]. This might allow to move the data processing to the server, but also increases the complexity (and potentially reduces usability as now the table/view might not be accessible as 'ordinary' tables/views). Maybe best examples found [[here][http://stackoverflow.com/a/11504933]] or [[here][http://stackoverflow.com/a/31143937]]. But most likely still doesn't seamlessly work as now the function call needs to be passed to MSSQL from Access (as in SELECT FROM my_function_name(my_parameter)) and this doesn't work with SQL Passthrough queries.
1. Dynamically generate the SQL for the SQL Passthrough query based on the current parameters needed from VBA. Unsure how this would be used in reports or the like 'above'.
1. Rewrite of logic possible? Is always the previous quarter used for data entry stats? If yes, then maybe the parameters could simply be calculated based on current day.

#### RecordSource of Form art_drug_stocks_supply_item

* 'Inline' SQL, no dedicated query
* Appears to be 2 or 3 times slower with MSSQL
* Contains multiple INNER JOINS and one LEFT join


## Supervision analysis


### Changes

##### psm_relo_site

e.g. used in comboboxes for ad-hoc relocation

joins between local and linked tables and complex sitename calc 

introduce underlying sql passthrough query _facility_name 
```
SELECT code_hdepartment.ID, code_hdepartment.hfacility_id
, concat([hfacility_name], ' ', [name_healthdept],concept_hservice.concept_name, '), ', concept_district.concept_name) AS SiteName
, code_hdepartment.hservice
, IIf(code_hfacility.voided=1 Or code_hdepartment.voided=1,-1,IIf((code_hdepartment.service_end is null),0,1)) AS active
FROM (concept AS concept_district INNER JOIN code_hfacility ON concept_district.ID = code_hfacility.district) INNER JOIN (code_hdepartment INNER JOIN concept AS concept_hservice ON code_hdepartment.hservice = concept_hservice.ID) ON code_hfacility.ID = code_hdepartment.hfacility_id
ORDER BY[hfacility_name]
```

change psm_relo_site to
SELECT [_facility_name].ID, [_facility_name].SiteName, [_facility_name].hservice, [_facility_name].active
FROM _facility_name INNER JOIN psm_relo_site_service_min ON ([_facility_name].hservice = psm_relo_site_service_min.hservice_min) AND ([_facility_name].hfacility_id = psm_relo_site_service_min.hfacility_id)
ORDER BY [_facility_name].SiteName;

##### report_art_alive_to

Between statement of crosstab a problem, replace with >= and <=

PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS data_value_sum
SELECT art_clinic_obs.year_quarter_id
FROM code_year_quarter, (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=394) AND ((obs_dimensions.sub_group)=398) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id] And (art_clinic_obs.year_quarter_id) >= [code_year_quarter].[id]-4) AND ((obs.data_element)=104 Or (obs.data_element)=96))
GROUP BY art_clinic_obs.year_quarter_id
PIVOT obs.data_element In (96,104);

##### art_clinic_obs_outc_site_quart

Between Statement of art_clinic_obs.year_quarter_id doesn't work with MSSQL; rewrite condition to explicitly give upper and lower limits.

PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.hdepartment_id, obs.data_element, obs.data_value, art_clinic_obs.year_quarter_id, code_year_quarter.ID AS year_quarter_id_now
FROM code_year_quarter, (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID
WHERE (((obs.data_element) In (97,102,103,104)) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id]) AND ((art_clinic_obs.year_quarter_id) >= ([code_year_quarter].[id]-8)) AND ((obs_dimensions.period_report)=394) AND ((obs_dimensions.sub_group)=398) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]));

##### report_tb_ks_oc_cm_quart

between condition, rewrite to

PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS data_value
SELECT 1 AS [section], art_clinic_obs.year_quarter_id
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id WHERE (((obs.data_element) In (94,175,176,178,179,434,435,1034,1037,1036,1039)) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3))
GROUP BY 1, art_clinic_obs.year_quarter_id
ORDER BY art_clinic_obs.year_quarter_id
PIVOT obs.data_element In (94,175,176,178,179,434,435,1034,1036,1037,1039);

##### art_sched_set_rank

Problem: select count(*) in field list of SELECT

Replace both (DateAdd("h"... occurrences with (DateAdd("HH"... and switch to SQL Passthrough query. Make sure to save ODBC connection under Properties.

TODO: Column headers and value lookups for art_sched_set_rank.hdepartment_id, art_sched_set_rank.year_quarter_ID

SELECT art_sched_set_rank.hdepartment_id, art_sched_set_rank.year_quarter_ID, art_sched_set_rank.team, art_sched_set_rank.sched_date, art_sched_set_rank.sched_seq, 1+(SELECT count(*) FROM art_sched_set WHERE art_sched_set.year_quarter_ID = art_sched_set_rank.year_quarter_ID AND art_sched_set.team = art_sched_set_rank.team AND (DateAdd("HH",art_sched_set.sched_seq, art_sched_set.sched_date)) < (DateAdd("HH",art_sched_set_rank.sched_seq, art_sched_set_rank.sched_date))) AS rank
FROM art_sched_set AS art_sched_set_rank
ORDER BY art_sched_set_rank.year_quarter_ID, art_sched_set_rank.team, art_sched_set_rank.sched_date, art_sched_set_rank.sched_seq;

##### art_reg_quart_pub_priv

Seems to work now - although unclear why

Problem: Between condition of art_clinic_obs.year_quarter_id doesn't work with MSSQL, rewrite query to:

PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS SumOfdata_value
SELECT art_clinic_obs.year_quarter_id, obs_dimensions.period_report, Sum(obs.data_value) AS [Total ART registrations]
FROM code_year_quarter, ((concept AS concept_hsector INNER JOIN code_hdepartment ON concept_hsector.ID = code_hdepartment.hsector) INNER JOIN art_clinic_obs ON code_hdepartment.ID = art_clinic_obs.hdepartment_id) INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3) AND ((obs_dimensions.period_report)=394 Or (obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((obs.data_element)=5))
GROUP BY art_clinic_obs.year_quarter_id, obs_dimensions.period_report
PIVOT [concept_name] & " sites ART registrations" In ("Public sites ART registrations","Private sites ART registrations");

##### art_staff_obs_yq4

Seems to work now - unclear why

WHERE condition: ((art_clinic_obs.year_quarter_id) Between [code_year_quarter].[ID] And [code_year_quarter].[ID]-3) AND

PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(IIf([worked]=1,1,0)) AS Expr2
SELECT concept_set_1.concept_ID_member
FROM code_year_quarter, ((art_person INNER JOIN concept_set ON art_person.Qualification = concept_set.concept_ID_member) INNER JOIN concept_set AS concept_set_1 ON concept_set.concept_ID_set = concept_set_1.concept_ID_member) INNER JOIN ((art_clinic_obs INNER JOIN code_year_quarter AS code_yq ON art_clinic_obs.year_quarter_id = code_yq.ID) INNER JOIN art_staff_obs ON art_clinic_obs.ID = art_staff_obs.art_clinic_obs_id) ON art_person.ID = art_staff_obs.art_person_id
WHERE (((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((concept_set_1.concept_ID_set)=1625))
GROUP BY concept_set_1.concept_ID_member
PIVOT code_yq.Year & " Q" & code_yq.Quarter;

##### check_tbdata_prev

Empty, Problematic WHERE condition: ((art_clinic_obs.year_quarter_id) Between [code_year_quarter].[ID]-1 And [code_year_quarter].[ID]-4) AND

PARAMETERS [Enter year] Short, [Enter quarter] Byte;
TRANSFORM First(obs.data_value) AS FirstOfdata_value
SELECT art_clinic_obs.year_quarter_id, art_clinic_obs.hdepartment_id
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]-1) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-4) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((obs.data_element) Between 175 And 179))
GROUP BY art_clinic_obs.year_quarter_id, art_clinic_obs.hdepartment_id
PIVOT obs.data_element In (175,176,178,179);

##### report_expos_cohort_reg

empty, problematic WHERE condition: ((art_clinic_obs.year_quarter_id) Between [code_year_quarter].[id] And [code_year_quarter].[id]-9) AND

PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.year_quarter_ID-code_year_quarter.ID AS year_quarter_id_diff, art_clinic_obs.year_quarter_id, art_clinic_obs.hdepartment_id, obs.data_element, obs.data_value
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[id]-9) AND ((obs.data_element)=57 Or (obs.data_element)=66) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398));

##### art_reg_cum_now_calc

ODBC fail

seems to work now

##### art_sched_report

Seems to work now.

Multiple queries with at least one outer join. the problematic is link is between art_sched_date and code_hdepartment_tb_bmu which itself is a query containing code_hdepartment and code_hfacility. SQL generated by for MSSQL is invalid (Msg 4104 The multi-part identifier ... could not be bound). Discovered by using SQL Profiler to check which SQL statement was send to MSSQL and manually running it in SSMS.

Solution: Convert code_hdepartment_tb_bmu to a MSSQL view and use this in art_sched_report.

MSSQL view view_code_hdepartment_tb_bmu:
```sql
SELECT        dbo.code_hfacility.hfacility_name, dbo.code_hdepartment.ID AS hdepartment_ID, dbo.code_hdepartment.hfacility_id
FROM            dbo.code_hfacility INNER JOIN
                         dbo.code_hdepartment ON dbo.code_hfacility.ID = dbo.code_hdepartment.hfacility_id
WHERE        (dbo.code_hdepartment.hservice = 299) AND (dbo.code_hdepartment.Voided = 0) AND (dbo.code_hfacility.Voided = 0)
```

Rewritten Access query art_sched_report
```sql
SELECT art_sched_date.*, art_sched_day_site.art_accom_ID
FROM (art_sched_date LEFT JOIN art_sched_day_site ON art_sched_date.hdepartment_id = art_sched_day_site.hdepartment_id) LEFT JOIN dbo_view_code_hdepartment_tb_bmu ON art_sched_date.hfacility_id = dbo_view_code_hdepartment_tb_bmu.hfacility_id
ORDER BY art_sched_date.team, art_sched_date.sched_date, art_sched_date.sched_seq;
```

##### code_hdepartment_spokehub

seems to work right now

missing, ODBC fail: Msg 1011, Level 16, State 1, Line 1
The correlation name 'concept_district' is specified multiple times in a FROM clause.

Self-join of the same query including multiple sub queries. Looks like the generated SQL doesn't properly re-alias them so that these subqueries do not receive unique names.

Moving the underlying query code_hdepartment_hub_spoke to a MSSQL view. The previously used Access function StrConv is not available in MSSQL. Therefore a user defined function dbo.IniCap is created and then used to simulate something at least close to similar (InitCap is the name of the Oracle equivalent). Sadly the SSMS Query Designer is replacing the SQL function (?) CONCAT with multiple arguments to the canonical form { fn CONCAT('', '')} which only takes 2 arguments and changes the handling of NULL values. Therefore this view is created with direct SQL.

[[http://stackoverflow.com/questions/16567121/more-than-2-columns-in-a-concat-function]]
[[http://stackoverflow.com/questions/19339538/sql-server-return-string-procedure-initcap]]

```sql
CREATE FUNCTION dbo.InitCap(@string varchar(30))
RETURNS VARCHAR(30)
WITH SCHEMABINDING
AS
BEGIN
    RETURN UPPER(LEFT(@string,1)) + LOWER(SUBSTRING(@string, 2, 8000));
END;
GO

CREATE VIEW [dbo].[view_code_hdepartment_hub_spoke]
AS
SELECT        dbo.code_hdepartment.ID AS hdepartment_ID, dbo.InitCap(LTRIM(RTRIM(CONCAT(dbo.code_hfacility.hfacility_name, ' ', 
                         dbo.code_hdepartment.name_healthdept, ', ', concept_district.concept_name)))) AS site_name, 
                         dbo.code_hdepartment.hdepartment_hub_id
FROM            dbo.concept AS concept_district INNER JOIN
                         dbo.code_hfacility INNER JOIN
                         dbo.code_hdepartment ON dbo.code_hfacility.ID = dbo.code_hdepartment.hfacility_id ON concept_district.ID = dbo.code_hfacility.district
WHERE        (dbo.code_hfacility.Voided = 0) AND (dbo.code_hdepartment.Voided = 0) AND (dbo.code_hdepartment.service_end IS NULL) AND 
                         (dbo.code_hdepartment.hservmode = 309) AND (dbo.code_hdepartment.hservice = 294)

GO
```

Once this view is linked into the Access frontend, the Access query code_hdepartment_spokehub can be changed to the new MSSQL view:
```sql
SELECT code_hdepartment_hub.hdepartment_hub_id, code_hdepartment_spoke.site_name AS site_name_spoke, code_hdepartment_hub.site_name AS site_name_hub
FROM dbo_view_code_hdepartment_hub_spoke AS code_hdepartment_spoke LEFT JOIN dbo_view_code_hdepartment_hub_spoke AS code_hdepartment_hub ON code_hdepartment_spoke.hdepartment_hub_id = code_hdepartment_hub.hdepartment_ID;
```

#### art_staff_rank

Aggregate count for ranking is expensive. Making a SQL passthrough query or moving the query as it is to a MSSQL view solves this.

Simply change Access query to SQL PAssthrough query and make sure, the ODBC connection is stored under Query Properties.

Alternatively: As dedicated MSSQL view view_art_staff_rank:
```sql
SELECT        hdepartment_id, art_person_id,
                             (SELECT        COUNT(*) AS Expr1
                               FROM            dbo.art_staff
                               WHERE        (hdepartment_id = art_staff_rank.hdepartment_id) AND (ID < art_staff_rank.ID)) AS rank
FROM            dbo.art_staff AS art_staff_rank
```

Access query art_site_staff depends on art_staff_rank, therefore this also needs to point to linked MSSQL view.
```sql
TRANSFORM First(IIf(Not IsNull([art_person_ID]),[NameFirst] & " " & [NameLast] & ", " & [Position] & " (" & [Phone] & ")","")) AS staff_name
SELECT code_hfacility.district, code_hdepartment_name.Site, code_hfacility.hfactype, code_hdepartment.hauthority, code_hdepartment.hsector, code_hfacility.gps_x, code_hfacility.gps_y, code_hdepartment.service_start
FROM code_hfacility INNER JOIN (((code_hdepartment INNER JOIN code_hdepartment_name ON code_hdepartment.ID = code_hdepartment_name.ID) LEFT JOIN view_art_staff_rank ON code_hdepartment.ID = view_art_staff_rank.hdepartment_id) LEFT JOIN art_person ON view_art_staff_rank.art_person_id = art_person.ID) ON code_hfacility.ID = code_hdepartment.hfacility_id
WHERE (((code_hfacility.Voided)=False) AND ((code_hdepartment.Voided)=False) AND ((code_hdepartment.service_end) Is Null) AND ((code_hdepartment.hservice)=294) AND ((code_hdepartment.hservmode)=309))
GROUP BY code_hfacility.district, code_hdepartment_name.Site, code_hfacility.hfactype, code_hdepartment.hauthority, code_hdepartment.hsector, code_hfacility.gps_x, code_hfacility.gps_y, code_hdepartment.service_start
PIVOT [rank]+1 In (1,2,3,4,5);
```

#### To be addressed

##### art_quart_reg_prev_now

ODBC fail

many The multi-part identifier "MS1.period_report" could not be bound. discovered with ODBC Tracing

##### art_reg_cum_now_valid

ODBC fail

no ODBC fail anymore, but very slow

##### art_reg_cum_prev_valid

ODBC fail

no ODBC fail anymore, but very slow

##### report_site_data

now seems to run, but very slow

ODBC error. Big query; joins 10 tables and queries together.

Msg 1011, Level 16, State 1, Line 1
The correlation name 'concept_district' is specified multiple times in a FROM clause.

The generated SQL uses the same aliases multiple times (unsure why). Renaming the alias for concept_district and concept_zone and prepend each time e.g. _2 solves the problem.

Full query definition:
```sql
TRANSFORM Sum(obs.data_value) AS SumOfdata_value
SELECT concept_region.concept_ID_parent AS Nation
FROM ((concept AS concept_district2 INNER JOIN concept AS concept_zone2 ON concept_district2.concept_ID_parent = concept_zone2.ID) INNER JOIN concept AS concept_region ON concept_zone2.concept_ID_parent = concept_region.ID) INNER JOIN (code_hfacility INNER JOIN (code_hdepartment INNER JOIN (concept AS concept_data_element INNER JOIN (((report_select_obs_dimensions_ID INNER JOIN art_clinic_obs ON report_select_obs_dimensions_ID.art_clinic_obs_id = art_clinic_obs.ID) INNER JOIN obs ON report_select_obs_dimensions_ID.obs_dimensions_ID = obs.obs_dimensions_ID) INNER JOIN report_levels ON obs.data_element = report_levels.data_element) ON concept_data_element.ID = obs.data_element) ON code_hdepartment.ID = art_clinic_obs.hdepartment_id) ON code_hfacility.ID = code_hdepartment.hfacility_id) ON concept_district2.ID = code_hfacility.district
GROUP BY concept_region.concept_ID_parent
PIVOT concept_data_element.concept_name In ("Males tested","Females non-pregnant","Females pregnant","Children below 12 mths (Age group A)","Children 12 mths - 14 yrs (Age group B)","Young adults 15-24 years (Age group C)","Older adults 25+ yrs (Age group D)","PITC","Family Referral Slip (FRS)","Other (VCT, etc.) HTC access","Never tested before","Last negative","Last positive","Last exposed infant","Last inconclusive","Counseled with partner / partner present","Counseled alone / Partner not present","Single test negative","Single test positive","Test 1&2 negative","Test 1&2 positive","Test 1&2 discordant","New negative","New positive","New exposed infants","New inconclusive","Confirmatory positive","Confirmatory inconclusive");
```

### Obsolete queries

Queries that either didn't work at all or run much slower, but aren't needed anyways.

* calc_test
* calc_test_result
* pmtct_data

### Unclear queries

chk_outc
chk_outc_new
chk_outc_new_outlier


#### Slow or too slow queries 

chk_art_cohort_outcome_prev_now
chk_surv_de_reg
chk_surv_reg
chk_surv_reggroup
chk_surv_reg_diff
htc_set_site_district_greater_allq
report_oi_quart_cum_expos_result_zone
art_drug_stock_consum_year_quarter
report_pmtct_trend_union
report_pmtct_trend
report_pmtct_trend_chart
chk_surv_de_reg_agg
report_pmtct_trend_xtab
supply_item_ART_levels_agg
art_clinic_obs_certif_sched
complete_join_report_drug_stocks
art_cum_to_death


### Reports

#### report_tb_ks_oc_cm

fails with ODBC error