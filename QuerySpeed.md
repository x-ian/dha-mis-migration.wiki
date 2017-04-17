## Tools for speed evaluation

* ODBC logging for ODBC connection on local frontend system
* MSSQL Server Profiler (e.g. accessible via SSMS menu Tools). Can also be used to dig closer to the source of a generic ODBC fail error message from within Access. If the problematic statement is found in the log, it can be copy/pasted into a query windows, executed and then (hopefully) receive better diagnostic information. (https://docs.microsoft.com/en-us/sql/tools/sql-server-profiler/start-sql-server-profiler, https://msdn.microsoft.com/en-us/library/ff650699.aspx)
* MSSQL Activity Monitor for a database engine (accessible via SSMS context menu on database engine, Recent expensive queries)
* MSSQL Index analyse [[http://blog.sqlauthority.com/2011/01/03/sql-server-2008-missing-index-script-download/]] [[https://technet.microsoft.com/en-us/library/jj128029.aspx]] [[https://www.mssqltips.com/sqlservertutorial/256/discovering-unused-indexes/]]
* Automated execution of Access query execution of as many param-less queries as possible (where possible replace parameters of queries with hardcoded test values)
* Profile Access Frontend runtime with self-written VBA code (via profiler/* modules)
* External MSSQL profiler SqlExpress (https://expressprofiler.codeplex.com/)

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

##### psm_site_stock_consumpt_allARV

* used in psm_site_stock_consumpt_adjust_allARV
* very slow, but this subquery often (always?) doesn't even run with old Access frontend
* Aggregate functions with art_drug_stocks are problematic

Solution: extract sub-query without art_drug_stocks and join this new query to art_drug_Stocks. Afterwards ensure/verify that psm_site_stock_consumpt_adjust_allARV uses this new query.

SQL for psm_site_stock_consumpt_allARV_base
```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.year_quarter_id, code_hfacility.district, art_clinic_obs.ID AS art_clinic_obs_ID, art_clinic_obs.hdepartment_id, map_regimen_supply.supply_item_ID, obs.data_value, map_regimen_supply_rule.unit_month, art_clinic_obs.visit_date AS stock_date
FROM (concept AS concept_1 INNER JOIN supply_item ON concept_1.ID = supply_item.item) INNER JOIN (code_hfacility INNER JOIN (code_hdepartment INNER JOIN ((code_year_quarter INNER JOIN art_clinic_obs ON code_year_quarter.ID = art_clinic_obs.year_quarter_id) INNER JOIN (map_regimen_supply INNER JOIN (obs_dimensions INNER JOIN (obs INNER JOIN map_regimen_supply_rule ON obs.data_element = map_regimen_supply_rule.patient_regimen) ON (obs_dimensions.period_report = map_regimen_supply_rule.period_report) AND (obs_dimensions.ID = obs.obs_dimensions_ID)) ON map_regimen_supply.ID = map_regimen_supply_rule.map_regimen_supply_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) ON code_hdepartment.ID = art_clinic_obs.hdepartment_id) ON code_hfacility.ID = code_hdepartment.hfacility_id) ON supply_item.ID = map_regimen_supply.supply_item_ID
WHERE (((map_regimen_supply_rule.default_rule)=True) AND ((obs_dimensions.sub_group)=398 Or (obs_dimensions.sub_group)=948 Or (obs_dimensions.sub_group)=949) AND ((concept_1.concept_ID_parent)=34) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]));
```

psm_site_stock_consumpt_allARV
```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT psm_site_stock_consumpt_allARV_base.year_quarter_id, psm_site_stock_consumpt_allARV_base.district, psm_site_stock_consumpt_allARV_base.art_clinic_obs_ID, psm_site_stock_consumpt_allARV_base.hdepartment_id, art_drug_stocks.supply_item_ID, Sum(-Int(-[unit_month]*[data_value])) AS units_consum_month, psm_site_stock_consumpt_allARV_base.stock_date, First(art_drug_stocks.units_instock) AS units_SOH, art_drug_stocks.expiry_date_min, First(art_drug_stocks.units_exp6m) AS units_SOH_exp6m
FROM psm_site_stock_consumpt_allARV_base INNER JOIN art_drug_stocks ON (psm_site_stock_consumpt_allARV_base.art_clinic_obs_ID = art_drug_stocks.art_clinic_obs_id) AND (psm_site_stock_consumpt_allARV_base.supply_item_ID = art_drug_stocks.supply_item_ID)
GROUP BY psm_site_stock_consumpt_allARV_base.year_quarter_id, psm_site_stock_consumpt_allARV_base.district, psm_site_stock_consumpt_allARV_base.art_clinic_obs_ID, psm_site_stock_consumpt_allARV_base.hdepartment_id, art_drug_stocks.supply_item_ID, psm_site_stock_consumpt_allARV_base.stock_date, art_drug_stocks.expiry_date_min;
```

Above query with these Field properties:
* Caption art_clinic_obs_id: Form ID
* Caption supply_item_id: Product
* units_consum_monthly: Format #,##0 , Caption Monthly consumption
* units_SOH: units_instock: Format #,##0, Decimal Places 0, Caption SOH
* units_SOH_exp6m: units_exp6m: Format #,##0, Decimal Places 0, Caption SOH_exp6m

psm_site_stock_consumpt_adjust_allARV
```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT psm_site_stock_consumpt_allARV.*, psm_relocate_adjust_rep_allARV.adjust_units_net, psm_relocate_adjust_rep_allARV.[Ad-hoc allocation from warehouse], psm_relocate_adjust_rep_allARV.Disposal, psm_relocate_adjust_rep_allARV.[Relocation between sites], psm_relocate_adjust_rep_allARV.[Scheduled distribution from warehouse], Nz([units_SOH],0)+Nz([adjust_units_net],0) AS net_balance, IIf(Nz([units_consum_month],0)>0,([net_balance]/[units_consum_month]),0) AS MoS
FROM psm_site_stock_consumpt_allARV LEFT JOIN psm_relocate_adjust_rep_allARV ON (psm_site_stock_consumpt_allARV.art_clinic_obs_ID = psm_relocate_adjust_rep_allARV.art_clinic_obs_id) AND (psm_site_stock_consumpt_allARV.supply_item_ID = psm_relocate_adjust_rep_allARV.supply_item_id);
```

##### psm_relo_site

e.g. used in comboboxes for ad-hoc relocation

joins between local and linked tables and complex sitename calc 

introduce underlying sql passthrough query psm_relo_site_base 
```
SELECT code_hdepartment.ID, code_hdepartment.hfacility_id
, concat([hfacility_name], ' (', [name_healthdept],concept_hservice.concept_name, '), ', concept_district.concept_name) AS SiteName
, code_hdepartment.hservice
, IIf(code_hfacility.voided=1 Or code_hdepartment.voided=1,-1,IIf((code_hdepartment.service_end is null),0,1)) AS active
FROM (concept AS concept_district INNER JOIN code_hfacility ON concept_district.ID = code_hfacility.district) INNER JOIN (code_hdepartment INNER JOIN concept AS concept_hservice ON code_hdepartment.hservice = concept_hservice.ID) ON code_hfacility.ID = code_hdepartment.hfacility_id
ORDER BY[hfacility_name]
```

change psm_relo_site to
```sql
SELECT psm_relo_site_base.ID, psm_relo_site_base.SiteName, psm_relo_site_base.hservice, psm_relo_site_base.active
FROM psm_relo_site_base INNER JOIN psm_relo_site_service_min ON (psm_relo_site_base.hservice = psm_relo_site_service_min.hservice_min) AND (psm_relo_site_base.hfacility_id = psm_relo_site_service_min.hfacility_id)
ORDER BY psm_relo_site_base.SiteName;
```

##### report_art_alive_to

Between statement of crosstab a problem, replace with >= and <=

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS data_value_sum
SELECT art_clinic_obs.year_quarter_id
FROM code_year_quarter, (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=394) AND ((obs_dimensions.sub_group)=398) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id] And (art_clinic_obs.year_quarter_id) >= [code_year_quarter].[id]-4) AND ((obs.data_element)=104 Or (obs.data_element)=96))
GROUP BY art_clinic_obs.year_quarter_id
PIVOT obs.data_element In (96,104);
```

##### report_art_alive_0_14

* Replace Between function with <= and >=
* MS Access - Scaling of decimal value resulted in data truncation. Error 3759; add a Cdbl (ConvertDouble)

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.year_quarter_id, [year_quarter_id]-1 AS year_quarter_prev, Sum(obs.data_value) AS alive_regimen_paed, 1/(-0.0049*(CDbl(art_clinic_obs.year_quarter_id)-37)+0.7053) AS age_0_14_factor, Sum(obs.data_value/(-0.0049*(art_clinic_obs.year_quarter_id-37)+0.7053)) AS age_0_14_raw
FROM code_year_quarter, (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) INNER JOIN (concept INNER JOIN obs ON concept.ID = obs.data_element) ON obs_dimensions.ID = obs.obs_dimensions_ID
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=394) AND ((obs_dimensions.sub_group)=398) AND ((concept.concept_ID_parent)=743 Or (concept.concept_ID_parent)=745) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id] And art_clinic_obs.year_quarter_id >= [code_year_quarter].[id]-3))
GROUP BY art_clinic_obs.year_quarter_id, 1/(-0.0049*(art_clinic_obs.year_quarter_id-37)+0.7053);
```

##### art_clinic_obs_outc_site_quart

Between Statement of art_clinic_obs.year_quarter_id doesn't work with MSSQL; rewrite condition to explicitly give upper and lower limits.

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.hdepartment_id, obs.data_element, obs.data_value, art_clinic_obs.year_quarter_id, code_year_quarter.ID AS year_quarter_id_now
FROM code_year_quarter, (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID
WHERE (((obs.data_element) In (97,102,103,104)) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id]) AND ((art_clinic_obs.year_quarter_id) >= ([code_year_quarter].[id]-8)) AND ((obs_dimensions.period_report)=394) AND ((obs_dimensions.sub_group)=398) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]));
```

##### report_tb_ks_oc_cm_quart

between condition, rewrite to

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS data_value
SELECT 1 AS [section], art_clinic_obs.year_quarter_id
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id WHERE (((obs.data_element) In (94,175,176,178,179,434,435,1034,1037,1036,1039)) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3))
GROUP BY 1, art_clinic_obs.year_quarter_id
ORDER BY art_clinic_obs.year_quarter_id
PIVOT obs.data_element In (94,175,176,178,179,434,435,1034,1036,1037,1039);
```

##### art_sched_set_rank

Problem: select count(*) in field list of SELECT

Replace both (DateAdd("h"... occurrences with (DateAdd("HH"... and switch to SQL Passthrough query. Make sure to save ODBC connection under Properties.

TODO: Column headers and value lookups for art_sched_set_rank.hdepartment_id, art_sched_set_rank.year_quarter_ID

```sql
SELECT art_sched_set_rank.hdepartment_id, art_sched_set_rank.year_quarter_ID, art_sched_set_rank.team, art_sched_set_rank.sched_date, art_sched_set_rank.sched_seq, 1+(SELECT count(*) FROM art_sched_set WHERE art_sched_set.year_quarter_ID = art_sched_set_rank.year_quarter_ID AND art_sched_set.team = art_sched_set_rank.team AND (DateAdd("HH",art_sched_set.sched_seq, art_sched_set.sched_date)) < (DateAdd("HH",art_sched_set_rank.sched_seq, art_sched_set_rank.sched_date))) AS rank
FROM art_sched_set AS art_sched_set_rank
ORDER BY art_sched_set_rank.year_quarter_ID, art_sched_set_rank.team, art_sched_set_rank.sched_date, art_sched_set_rank.sched_seq;
```

##### art_reg_quart_pub_priv

Problem: Between condition of art_clinic_obs.year_quarter_id doesn't work with MSSQL, rewrite query to:

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS SumOfdata_value
SELECT art_clinic_obs.year_quarter_id, obs_dimensions.period_report, Sum(obs.data_value) AS [Total ART registrations]
FROM code_year_quarter, ((concept AS concept_hsector INNER JOIN code_hdepartment ON concept_hsector.ID = code_hdepartment.hsector) INNER JOIN (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) ON code_hdepartment.ID = art_clinic_obs.hdepartment_id) INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND (((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID] AND art_clinic_obs.year_quarter_id >= [code_year_quarter].[ID]-3)) AND ((obs_dimensions.period_report)=394 Or (obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((obs.data_element)=5))
GROUP BY art_clinic_obs.year_quarter_id, obs_dimensions.period_report
PIVOT [concept_name] & " sites ART registrations" In ("Public sites ART registrations","Private sites ART registrations");
```

##### art_staff_obs_yq4

WHERE condition: ((art_clinic_obs.year_quarter_id) Between [code_year_quarter].[ID] And [code_year_quarter].[ID]-3) AND

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(IIf([worked]=1,1,0)) AS Expr2
SELECT concept_set_1.concept_ID_member
FROM code_year_quarter, ((art_person INNER JOIN concept_set ON art_person.Qualification = concept_set.concept_ID_member) INNER JOIN concept_set AS concept_set_1 ON concept_set.concept_ID_set = concept_set_1.concept_ID_member) INNER JOIN ((art_clinic_obs INNER JOIN code_year_quarter AS code_yq ON art_clinic_obs.year_quarter_id = code_yq.ID) INNER JOIN art_staff_obs ON art_clinic_obs.ID = art_staff_obs.art_clinic_obs_id) ON art_person.ID = art_staff_obs.art_person_id
WHERE (((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((concept_set_1.concept_ID_set)=1625))
GROUP BY concept_set_1.concept_ID_member
PIVOT code_yq.Year & " Q" & code_yq.Quarter;
```

##### check_tbdata_prev

Empty, Problematic WHERE condition: ((art_clinic_obs.year_quarter_id) Between [code_year_quarter].[ID]-1 And [code_year_quarter].[ID]-4) AND

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Byte;
TRANSFORM First(obs.data_value) AS FirstOfdata_value
SELECT art_clinic_obs.year_quarter_id, art_clinic_obs.hdepartment_id
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]-1) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-4) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((obs.data_element) Between 175 And 179))
GROUP BY art_clinic_obs.year_quarter_id, art_clinic_obs.hdepartment_id
PIVOT obs.data_element In (175,176,178,179);
```

##### report_expos_cohort_reg

empty, problematic WHERE condition: ((art_clinic_obs.year_quarter_id) Between [code_year_quarter].[id] And [code_year_quarter].[id]-9) AND

```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.year_quarter_ID-code_year_quarter.ID AS year_quarter_id_diff, art_clinic_obs.year_quarter_id, art_clinic_obs.hdepartment_id, obs.data_element, obs.data_value
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[id]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[id]-9) AND ((obs.data_element)=57 Or (obs.data_element)=66) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398));
```

##### art_sched_report

Multiple queries with at least one outer join. the problematic is link is between art_sched_date and code_hdepartment_tb_bmu which itself is a query containing code_hdepartment and code_hfacility. SQL generated by for MSSQL is invalid (Msg 4104 The multi-part identifier ... could not be bound). Discovered by using SQL Profiler to check which SQL statement was send to MSSQL and manually running it in SSMS.

Solution: Make code_hdepartment_tb_bmu a SQL passthrough query.

```sql
SELECT code_hfacility.hfacility_name, code_hdepartment.ID AS hdepartment_ID, code_hdepartment.hfacility_id
FROM code_hfacility INNER JOIN code_hdepartment ON code_hfacility.ID = code_hdepartment.hfacility_id
WHERE (((code_hdepartment.hservice)=299) AND ((code_hdepartment.Voided)=0) AND ((code_hfacility.Voided)=0));
```

##### code_hdepartment_spokehub

Query no longer used; did not optimize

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

##### art_staff_rank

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

##### report_site_data

dynamic query, built with code from Form_report_qrybuild.rep_select_qry_Click

Show data works, export fails with ODBC error:
Msg 1011, Level 16, State 1, Line 1
The correlation name 'concept_district' is specified multiple times in a FROM clause.

The generated SQL uses the same aliases multiple times (unsure why). Renaming the alias for concept_district and concept_zone to e.g. cd and cz solves the problem.

Sometimes Report invocation failed with 'Missing property'. In that case the query report_site_data couldn't be opened in design view anymore. Deleting the whole query and create an empty one solved this (this SQL query is generated on the fly anyways).

Rewritten method rep_select_qry_Click:
```
Private Sub rep_select_qry_Click()
   
   Dim Dbs As Database
   Dim QryNew As QueryDef, QryPivot As QueryDef
   Dim CriteriaGeo As String, CriteriaQtr As String, CriteriaPer As String, CriteriaSubgp As String
   Dim CriteriaGeoTxt As String, CriteriaQtrTxt As String, CriteriaPerTxt As String, CriteriaSubgpTxt As String
   Dim StrSQL As String, StrSQLPivot As String, StrRightSQL As String
   Dim WhereStr As String
   Dim PivotTransformStr, PivotSelectStr, PivotGroupStr, PivotGroupQtr As String
   Dim PivotGroupSubgp, PivotGroupPer, PivotGroupGeo, PivotGroupCriteria, PivotFromStr, PivotPivotStr, PivotInStr As String
   Dim CtlGeo As Control, CtlQtr As Control, CtlPer As Control, CtlSubgp As Control
   Dim Itm As Variant

' Build a list of the area selections.
Set CtlGeo = Me![select_geolist]

For Each Itm In CtlGeo.ItemsSelected
    If Len(CriteriaGeo) = 0 Then
        CriteriaGeo = CtlGeo.ItemData(Itm)
        CriteriaGeoTxt = CtlGeo.Column(1, Itm)
    Else
        CriteriaGeo = CriteriaGeo & "," & CtlGeo.ItemData(Itm)
        CriteriaGeoTxt = CriteriaGeoTxt & ", " & CtlGeo.Column(1, Itm)
    End If
Next Itm

If Len(CriteriaGeo) = 0 Then
    Itm = MsgBox("Select one or more areas from the list", 0, "Select Areas")
    Exit Sub
Else
    Me!geo_txt = CriteriaGeoTxt
End If
   
' Build a list of the year_quarter selections.
Set CtlQtr = Me![select_year_quarter]

For Each Itm In CtlQtr.ItemsSelected
    If Len(CriteriaQtr) = 0 Then
        CriteriaQtr = CtlQtr.ItemData(Itm)
        CriteriaQtrTxt = CtlQtr.Column(1, Itm)
    Else
        CriteriaQtr = CriteriaQtr & "," & CtlQtr.ItemData(Itm)
        CriteriaQtrTxt = CriteriaQtrTxt & ", " & CtlQtr.Column(1, Itm)
    End If
Next Itm

If Len(CriteriaQtr) = 0 Then
    Itm = MsgBox("Select one or more quarters from the list", 0, "Select Year and Quarter")
    Exit Sub
Else
    Me!qtr_txt = CriteriaQtrTxt
End If

' Build a list of the period selections.
Set CtlPer = Me![select_period]

For Each Itm In CtlPer.ItemsSelected
    If Len(CriteriaPer) = 0 Then
        CriteriaPer = CtlPer.ItemData(Itm)
        CriteriaPerTxt = CtlPer.Column(1, Itm)
    Else
        CriteriaPer = CriteriaPer & "," & CtlPer.ItemData(Itm)
        CriteriaPerTxt = CriteriaPerTxt & ", " & CtlPer.Column(1, Itm)
    End If
Next Itm

If Len(CriteriaPer) = 0 Then
    Itm = MsgBox("Select one or more periods from the list", 0, "Select Registration Period")
    Exit Sub
Else
    Me!per_txt = CriteriaPerTxt
End If

' Build a list of the subgroup selections.
Set CtlSubgp = Me![select_subgroup]

For Each Itm In CtlSubgp.ItemsSelected
    If Len(CriteriaSubgp) = 0 Then
        CriteriaSubgp = CtlSubgp.ItemData(Itm)
        CriteriaSubgpTxt = CtlSubgp.Column(1, Itm)
    Else
        CriteriaSubgp = CriteriaSubgp & "," & CtlSubgp.ItemData(Itm)
        CriteriaSubgpTxt = CriteriaSubgpTxt & ", " & CtlSubgp.Column(1, Itm)
    End If
Next Itm

If Len(CriteriaSubgp) = 0 Then
    Itm = MsgBox("Select one or more sub groups from the list", 0, "Select Sub Groups")
    Exit Sub
Else
    Me!subgp_txt = CriteriaSubgpTxt
End If

'Concatenate the WHERE statement used in the QUERYDEF

   WhereStr = " WHERE (((report_select_obs_dimensions.[" & Me!select_geolevel & "]) In (" & CriteriaGeo & _
   ")) AND ((report_select_obs_dimensions.year_quarter_id) In (" & CriteriaQtr & _
   ")) AND ((report_select_obs_dimensions.period_report) In (" & CriteriaPer & _
   ")) AND ((report_select_obs_dimensions.sub_group) In (" & CriteriaSubgp & ")));"
   

    Set Dbs = CurrentDb()
    Set QryNew = Dbs.QueryDefs("report_select_obs_dimensions_ID")
    QryNew.sql = "SELECT art_clinic_obs_id, obs_dimensions_ID, period_report, sub_group " & _
                 "FROM report_select_obs_dimensions" & WhereStr
   
'Set prog_value control to the 2nd column of the select_program control
'(needed as parameter in following append query)

    Me.prog_value = Me.select_program.Column(2)

'Clear and append to temp tabl the list of data elements that belong to the selected program report
    
    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("report_levels_del")
    DoCmd.OpenQuery ("report_levels_app")
    DoCmd.OpenQuery ("obs_calc_del")
    DoCmd.OpenQuery ("report_select_obs_dimensions_ID_obs")
    DoCmd.SetWarnings True
    
If Me.FrameRepTyp = 1 Then
    ' Call the public function that calculates and appends to the obs_calc temp table
    ' the calculated data elements
    ' according to the calculation rules defined by concept sets
    
    CalculateDE
    
    ' Open report
    
    DoCmd.OpenReport "report_levels_generic", acViewPreview

Else
    
    'Populate the group criteria from the option group control selected on the report_qrybuild form
    
    If Me.FrameQtr = 1 Then
        PivotGroupQtr = ", year_quarter_id"
    Else
        PivotGroupQtr = ""
    End If
    
    If Me.FrameSubgp = 1 Then
        PivotGroupSubgp = ", sub_group"
    Else
        PivotGroupSubgp = ""
    End If
    
    If Me.FramePer = 1 Then
        PivotGroupPer = ", period_report"
    Else
        PivotGroupPer = ""
    End If
    
    Select Case Me.FrameGeo
            
        Case 1 'User selected Site level aggregation
            PivotSelectStr = "SELECT cz.concept_ID_parent AS Region, cd.concept_ID_parent AS Zone, " & _
                            "code_hfacility.district AS District, art_clinic_obs.hdepartment_id, code_hdepartment.hsector"
            PivotGroupGeo = "GROUP BY cz.concept_ID_parent, cd.concept_ID_parent, " & _
                            "code_hfacility.district, art_clinic_obs.hdepartment_id, code_hdepartment.hsector"
        
        Case 2 'User selected District aggregation
            PivotSelectStr = "SELECT cz.concept_ID_parent AS Region, cd.concept_ID_parent AS Zone, " & _
                            "code_hfacility.district AS District"
            PivotGroupGeo = "GROUP BY cz.concept_ID_parent, cd.concept_ID_parent, " & _
                            "code_hfacility.district"
        
        Case 3 'User selected Zonal aggregation
            PivotSelectStr = "SELECT cz.concept_ID_parent AS Region, cd.concept_ID_parent AS Zone"
            PivotGroupGeo = "GROUP BY cz.concept_ID_parent, cd.concept_ID_parent"
        
        
        Case 4 'User selected Regional aggregation
            PivotSelectStr = "SELECT concept_region.concept_ID_parent AS Nation, cz.concept_ID_parent AS Region"
            PivotGroupGeo = "GROUP BY concept_region.concept_ID_parent, cz.concept_ID_parent"
        
        Case 5 'User selected National aggregation
            PivotSelectStr = "SELECT concept_region.concept_ID_parent AS Nation"
            PivotGroupGeo = "GROUP BY concept_region.concept_ID_parent"
            
    End Select
    
    PivotGroupStr = PivotGroupGeo & PivotGroupQtr & PivotGroupPer & PivotGroupSubgp
    
    'Define the elements of the Pivot SQL string
    
    PivotTransformStr = "TRANSFORM Sum(obs.data_value) AS SumOfdata_value"
    PivotSelectStr = PivotSelectStr & PivotGroupQtr & PivotGroupPer & PivotGroupSubgp
    PivotFromStr = "FROM (concept AS concept_data_element INNER JOIN (((code_hfacility INNER JOIN concept AS cd ON " & _
                    "code_hfacility.district = cd.ID) INNER JOIN concept AS cz ON " & _
                    "cd.concept_ID_parent = cz.ID) INNER JOIN (code_hdepartment INNER JOIN " & _
                    "(((report_select_obs_dimensions_ID INNER JOIN art_clinic_obs ON report_select_obs_dimensions_ID.art_clinic_obs_id = " & _
                    "art_clinic_obs.ID) INNER JOIN obs ON report_select_obs_dimensions_ID.obs_dimensions_ID = " & _
                    "obs.obs_dimensions_ID) INNER JOIN report_levels ON obs.data_element = report_levels.data_element) ON " & _
                    "code_hdepartment.ID = art_clinic_obs.hdepartment_id) ON code_hfacility.ID = code_hdepartment.hfacility_id) ON " & _
                    "concept_data_element.ID = obs.data_element) INNER JOIN concept AS concept_region ON " & _
                    "cz.concept_ID_parent = concept_region.ID"
   ' PivotFromStr = "FROM (concept AS concept_data_element INNER JOIN (((code_hfacility INNER JOIN concept AS concept_district ON " & _
  '                  "code_hfacility.district = concept_district.ID) INNER JOIN concept AS concept_zone ON " & _
 '                   "concept_district.concept_ID_parent = concept_zone.ID) INNER JOIN (code_hdepartment INNER JOIN " & _
'                    "(((report_select_obs_dimensions_ID INNER JOIN art_clinic_obs ON report_select_obs_dimensions_ID.art_clinic_obs_id = " & _
    '                "art_clinic_obs.ID) INNER JOIN obs ON report_select_obs_dimensions_ID.obs_dimensions_ID = " & _
   '                 "obs.obs_dimensions_ID) INNER JOIN report_levels ON obs.data_element = report_levels.data_element) ON " & _
  '                  "code_hdepartment.ID = art_clinic_obs.hdepartment_id) ON code_hfacility.ID = code_hdepartment.hfacility_id) ON " & _
 '                   "concept_data_element.ID = obs.data_element) INNER JOIN concept AS concept_region ON " & _
'                    "concept_zone.concept_ID_parent = concept_region.ID"
    PivotPivotStr = "PIVOT concept_data_element.concept_name"
    PivotInStr = "IN (" & XTabColHead & ");"
    
'    Debug.Print PivotInStr
'    Stop
    
    Set Dbs = CurrentDb
    StrSQLPivot = PivotTransformStr & Chr(10) & PivotSelectStr & Chr(10) & PivotFromStr & Chr(10) & _
                  PivotGroupStr & Chr(10) & PivotPivotStr & Chr(10) & PivotInStr
 '   Debug.Print StrSQLPivot
'    Stop
    Set QryPivot = Dbs.QueryDefs("report_site_data")
    QryPivot.sql = StrSQLPivot
    
    DoCmd.OpenQuery ("report_site_data")

End If
End Sub
```

##### psm_rule_supply_batch

TODO: Somehow this doesn't seem to be the full story. Failing to work now again. Unclear what and when it works and when not. In this particular case a workaround is to change the query supply_item_label_base from below to a SQL passthrough query. Code also given below.

Button Review quantification rules of Stock management invokes map_regimen_supply_openfrm_Click. This calls the  query psm_rule_dim_de_list_tbl (which is created by psm_rule_dim_de_list_mktbl) and then loads the various elements of the form psm_rule_supply_batch. E.g. query psm_rule_supply_batch and supply_item_label (for combobox supply item id).

Access implicitly combines these various configured datasources/queries to send one SQL query to MSSQL. It appears as if Access combines implicit and explicit joins (or maybe doesn't restructure the queries, but simply 'throws' them into the query execution). But unlike Access MSSQL adheres to the SQL standard and doesn't fully support this syntax of Access. In addition here the same table is joined multiple times. Hence the query fails with some errors (like 'The multi-part identifier "dbo.concept.ID" could not be bound'). (Mixing implicit and explicit joins (http://stackoverflow.com/a/7314936))

There doesn't seem to be a way in Access to change this query construction method. But in this case 'outsourcing' the query supply_item_label with its 4 joins to concept into its own subquery supply_item_label_base and expose/reuse its columns in the query supply_item_label avoids the big SQL query generated by the form psm_rule_supply_batch.

supply_item_label_base (Access version):
```sql
SELECT supply_item.ID, concept.concept_name & " " & [strength] & " " & concept_3.concept_name & " (" & [pack_size] & " " & concept_2.concept_name & ")" AS supply_item_label, concept_3.concept_name AS pack_type_label, concept_4.concept_name AS inventory_unit_label, supply_item.paed_form
FROM concept INNER JOIN ((((supply_item INNER JOIN concept AS concept_1 ON supply_item.presentation = concept_1.ID) INNER JOIN concept AS concept_2 ON supply_item.pack_unit = concept_2.ID) INNER JOIN concept AS concept_3 ON supply_item.pack_type = concept_3.ID) INNER JOIN concept AS concept_4 ON supply_item.inventory_unit = concept_4.ID) ON concept.ID = supply_item.item
ORDER BY concept.concept_name & " " & [strength] & " " & concept_3.concept_name & " (" & [pack_size] & " " & concept_2.concept_name & ")";
```

supply_item_label_base (MSSQL version):
```sql
SELECT supply_item.ID, concat(concept.concept_name, ' ', [strength], ' ', concept_3.concept_name, ' (', [pack_size], ' ', concept_2.concept_name, ')') AS supply_item_label, concept_3.concept_name AS pack_type_label, concept_4.concept_name AS inventory_unit_label, supply_item.paed_form
FROM concept INNER JOIN ((((supply_item INNER JOIN concept AS concept_1 ON supply_item.presentation = concept_1.ID) INNER JOIN concept AS concept_2 ON supply_item.pack_unit = concept_2.ID) INNER JOIN concept AS concept_3 ON supply_item.pack_type = concept_3.ID) INNER JOIN concept AS concept_4 ON supply_item.inventory_unit = concept_4.ID) ON concept.ID = supply_item.item
ORDER BY concat(concept.concept_name, ' ', [strength], ' ', concept_3.concept_name, ' (', [pack_size], ' ', concept_2.concept_name, ')'); 
```

supply_item_label:
```sql
SELECT supply_item_label_base.ID, supply_item_label_base.supply_item_label, supply_item_label_base.pack_type_label, supply_item_label_base.inventory_unit_label, supply_item_label_base.paed_form
FROM supply_item_label_base
ORDER BY supply_item_label_base.supply_item_label;
```

For reference purpose this is the query send the the server:
```sql
SELECT "dbo"."psm_dist_round"."ID","dbo"."psm_dist_batch"."ID","dbo"."map_regimen_supply"."ID","concept_3"."concept_name" ,
"dbo"."concept"."concept_name" ,"dbo"."supply_item"."strength" ,"dbo"."supply_item"."pack_size" ,
"concept_2"."concept_name" ,"dbo"."concept"."ID","dbo"."supply_item"."ID","concept_1"."ID","concept_2"."ID",
"concept_3"."ID","concept_4"."ID" 
FROM "dbo"."psm_dist_round","dbo"."psm_dist_batch","dbo"."concept",
"dbo"."concept" "concept_1","dbo"."concept" "concept_2","dbo"."concept" "concept_3","dbo"."concept" "concept_4",
{oj "dbo"."map_regimen_supply" 
LEFT OUTER JOIN "dbo"."supply_item" ON (("dbo"."map_regimen_supply"."supply_item_ID" = "dbo"."supply_item"."ID" ) 
AND ((((("dbo"."concept"."ID" = "dbo"."supply_item"."item" ) AND ("dbo"."supply_item"."presentation" = "concept_1"."ID" ) ) 
AND ("dbo"."supply_item"."pack_unit" = "concept_2"."ID" ) ) AND ("dbo"."supply_item"."pack_type" = "concept_3"."ID" ) ) 
AND ("dbo"."supply_item"."inventory_unit" = "concept_4"."ID" ) ) ) }
WHERE ((("dbo"."psm_dist_round"."dist_round" =  ? ) 
AND ("dbo"."psm_dist_round"."ID" = "dbo"."psm_dist_batch"."psm_dist_round_id" ) ) 
AND ("dbo"."psm_dist_batch"."supply_item_ID" = "dbo"."map_regimen_supply"."supply_item_ID" ) )
```

And these are the errors messages from MSSQL:
```
DIAG [37000] [Microsoft][ODBC Driver 11 for SQL Server][SQL Server]The multi-part identifier "dbo.concept.ID" could not be bound. (4104) 
DIAG [37000] [Microsoft][ODBC Driver 11 for SQL Server][SQL Server]The multi-part identifier "concept_1.ID" could not be bound. (4104) 
DIAG [37000] [Microsoft][ODBC Driver 11 for SQL Server][SQL Server]The multi-part identifier "concept_2.ID" could not be bound. (4104) 
DIAG [37000] [Microsoft][ODBC Driver 11 for SQL Server][SQL Server]The multi-part identifier "concept_3.ID" could not be bound. (4104) 
DIAG [37000] [Microsoft][ODBC Driver 11 for SQL Server][SQL Server]The multi-part identifier "concept_4.ID" could not be bound. (4104) 
```

#### To be addressed

##### art_reg_cum_now art_reg_cum_now_calc art_reg_cum_now_valid art_reg_cum_outc_valid art_reg_cum_prev art_reg_quart_now

TO BE VERIFIED: art_reg_cum_now_valid might have differences. In old test data set 773 records are retrieved for Q4/2016 while in new datase only 731 and for art_reg_cum_outc_valid 732 vs 731 records. Unclear if queries produce different results or the dataset are slightly different (potentially the case due to test data entry by clerks).

Part of 6. Data Cleaning - 3. Data consistency. Some of the subqueries (e.g. art_reg_cum_now_calc, art_quart_reg_prev_now, art_reg_cum_now_valid, art_reg_cum_prev_valid) fail (see graph for dependency hierarchy). And deeper nested failing queries'propagate' upwards.

For example art_quart_reg_prev_now with this ODBC error: many The multi-part identifier "MS1.period_report" could not be bound. discovered with ODBC Tracing

RIGHT/LEFT JOIN vs. INNER JOIN: Looks like INNER JOINs are ok to nest, but LEFT/RIGHT ones cause problems.

Seems as if Access is using both implicit and explicit join notation. This works with Access-only backend, but is against SQL standard (at least for MSSQL) when using ODBC. Implicit join because of ((art_clinic_obs.year_quarter_id)=[code_year_quarter].[id]-1) ???

I didn't find a solution just within Access by restructuring the queries. Instead all subqueries are moved to a MSSQL view and only the top-level queries art_reg_cum_outc_valid_base and art_reg_cum_now_valid_base have a matching Access query pendant where the parameters year and quarter are specified.

view_art_reg_cum_now
```sql
SELECT        dbo.art_clinic_obs.ID AS Form_ID_now, dbo.art_clinic_obs.year_quarter_id, dbo.code_year_quarter.year, dbo.code_year_quarter.quarter, 
                         dbo.art_clinic_obs.hdepartment_id, dbo.obs.data_element, dbo.obs.data_value, dbo.concept_set.concept_ID_set, dbo.concept_set.sort_weight
FROM            dbo.code_year_quarter INNER JOIN
                         dbo.art_clinic_obs ON dbo.code_year_quarter.ID = dbo.art_clinic_obs.year_quarter_id INNER JOIN
                         dbo.obs_dimensions ON dbo.art_clinic_obs.ID = dbo.obs_dimensions.art_clinic_obs_id INNER JOIN
                         dbo.obs INNER JOIN
                         dbo.concept_set ON dbo.obs.data_element = dbo.concept_set.concept_ID_member ON dbo.obs_dimensions.ID = dbo.obs.obs_dimensions_ID
WHERE        (dbo.concept_set.concept_ID_set = 496 OR
                         dbo.concept_set.concept_ID_set = 494 OR
                         dbo.concept_set.concept_ID_set = 899) AND (dbo.obs_dimensions.period_report = 394) AND (dbo.obs_dimensions.sub_group = 398)
```

view art_reg_cum_prev
```sql
SELECT        dbo.art_clinic_obs.ID AS Form_ID_prev, dbo.code_year_quarter.ID, dbo.code_year_quarter.year, dbo.code_year_quarter.quarter, dbo.art_clinic_obs.hdepartment_id, 
                         dbo.obs.data_element, dbo.obs.data_value
FROM            dbo.code_year_quarter INNER JOIN
                         dbo.art_clinic_obs INNER JOIN
                         dbo.obs_dimensions ON dbo.art_clinic_obs.ID = dbo.obs_dimensions.art_clinic_obs_id INNER JOIN
                         dbo.obs INNER JOIN
                         dbo.concept_set ON dbo.obs.data_element = dbo.concept_set.concept_ID_member ON dbo.obs_dimensions.ID = dbo.obs.obs_dimensions_ID ON 
                         dbo.code_year_quarter.ID - 1 = dbo.art_clinic_obs.year_quarter_id
WHERE        (dbo.concept_set.concept_ID_set = 496 OR
                         dbo.concept_set.concept_ID_set = 494 OR
                         dbo.concept_set.concept_ID_set = 899) AND (dbo.obs_dimensions.period_report = 394) AND (dbo.obs_dimensions.sub_group = 398)
```

view art_reg_quart_now
```sql
SELECT        dbo.art_clinic_obs.year_quarter_id, dbo.code_year_quarter.year, dbo.code_year_quarter.quarter, dbo.art_clinic_obs.hdepartment_id, dbo.obs.data_element, 
                         dbo.obs.data_value
FROM            dbo.code_year_quarter INNER JOIN
                         dbo.art_clinic_obs ON dbo.code_year_quarter.ID = dbo.art_clinic_obs.year_quarter_id INNER JOIN
                         dbo.obs_dimensions ON dbo.art_clinic_obs.ID = dbo.obs_dimensions.art_clinic_obs_id INNER JOIN
                         dbo.obs INNER JOIN
                         dbo.concept_set ON dbo.obs.data_element = dbo.concept_set.concept_ID_member ON dbo.obs_dimensions.ID = dbo.obs.obs_dimensions_ID
WHERE        (dbo.concept_set.concept_ID_set = 496 OR
                         dbo.concept_set.concept_ID_set = 494) AND (dbo.obs_dimensions.period_report = 393) AND (dbo.obs_dimensions.sub_group = 398)
```

view art_reg_cum_outc_valid_base
```sql
SELECT        dbo.view_art_reg_cum_now.Form_ID_now, dbo.view_art_reg_cum_prev.Form_ID_prev, dbo.view_art_reg_cum_now.year_quarter_id, 
                         dbo.view_art_reg_cum_now.year, dbo.view_art_reg_cum_now.quarter, dbo.view_art_reg_cum_now.hdepartment_id, 
                         dbo.view_art_reg_cum_now.concept_ID_set AS Section, dbo.view_art_reg_cum_now.sort_weight, dbo.view_art_reg_cum_now.data_element, 
                         dbo.view_art_reg_cum_now.data_value AS val_cum_now, dbo.view_art_reg_cum_prev.data_value AS val_cum_prev
FROM            dbo.view_art_reg_cum_prev INNER JOIN
                         dbo.view_art_reg_cum_now ON dbo.view_art_reg_cum_prev.data_element = dbo.view_art_reg_cum_now.data_element AND 
                         dbo.view_art_reg_cum_prev.hdepartment_id = dbo.view_art_reg_cum_now.hdepartment_id AND 
                         dbo.view_art_reg_cum_prev.data_value - 10 > dbo.view_art_reg_cum_now.data_value AND dbo.view_art_reg_cum_prev.year = dbo.view_art_reg_cum_now.year AND
                          dbo.view_art_reg_cum_prev.quarter = dbo.view_art_reg_cum_now.quarter
WHERE        (dbo.view_art_reg_cum_now.concept_ID_set = 899)
```

view art_reg_cum_now_calc
```sql
SELECT        dbo.view_art_reg_cum_prev.Form_ID_prev, a1.hdepartment_id, a1.data_element, COALESCE (dbo.view_art_reg_cum_prev.data_value, 0) 
                         + a1.data_value AS val_cum_calc, a1.data_value AS val_quart_now, dbo.view_art_reg_cum_prev.data_value AS val_cum_prev, a1.year, a1.quarter, 
                         a1.year_quarter_id
FROM            dbo.view_art_reg_cum_prev RIGHT OUTER JOIN
                         dbo.view_art_reg_quart_now AS a1 ON dbo.view_art_reg_cum_prev.data_element = a1.data_element AND 
                         dbo.view_art_reg_cum_prev.hdepartment_id = a1.hdepartment_id
WHERE        (dbo.view_art_reg_cum_prev.year = a1.year) AND (dbo.view_art_reg_cum_prev.quarter = a1.quarter)
```

view art_reg_cum_now_valid_base
```sql
SELECT        dbo.view_art_reg_cum_now.Form_ID_now, dbo.view_art_reg_cum_now_calc.Form_ID_prev, dbo.view_art_reg_cum_now.year_quarter_id, 
                         dbo.view_art_reg_cum_now.year, dbo.view_art_reg_cum_now.quarter, dbo.view_art_reg_cum_now.hdepartment_id, 
                         dbo.view_art_reg_cum_now.concept_ID_set AS Section, dbo.view_art_reg_cum_now.sort_weight, dbo.view_art_reg_cum_now.data_element, 
                         dbo.view_art_reg_cum_now.data_value AS val_cum_now, dbo.view_art_reg_cum_now_calc.val_cum_calc, dbo.view_art_reg_cum_now_calc.val_quart_now, 
                         dbo.view_art_reg_cum_now_calc.val_cum_prev
FROM            dbo.view_art_reg_cum_now_calc INNER JOIN
                         dbo.view_art_reg_cum_now ON dbo.view_art_reg_cum_now_calc.hdepartment_id = dbo.view_art_reg_cum_now.hdepartment_id AND 
                         dbo.view_art_reg_cum_now_calc.data_element = dbo.view_art_reg_cum_now.data_element AND 
                         dbo.view_art_reg_cum_now_calc.year_quarter_id = dbo.view_art_reg_cum_now.year_quarter_id AND 
                         dbo.view_art_reg_cum_now_calc.year = dbo.view_art_reg_cum_now.year AND 
                         dbo.view_art_reg_cum_now_calc.quarter = dbo.view_art_reg_cum_now.quarter
WHERE        (ABS(dbo.view_art_reg_cum_now.data_value - dbo.view_art_reg_cum_now_calc.val_cum_calc) > 2)
```

##### chk_surv_de_reg

* Heterogeneous join between local table map_survival_cohost and remote tables art_clinic_obs, obs_dimensions, code_year_quarter
* Local map table has approx 7500 records. Appears as if for every record a query to art_clinic_obs (or obs_dimensions) is invoked. So no 'bulk query' happens, whereas with the Access the filter on art_clinic_obs is immediately available. (https://support.microsoft.com/en-us/help/286222/how-to-optimize-microsoft-access-when-using-odbc-data-sources)
* Looks as if the join between art_clinic_obs and obs_dimensions together with map_survival_cohort slows it down. Removing the join between art_clinic_obs speeds up the query. There introduce a base join without obs_dimensions and later then link it in.

chk_surv_de_reg_base
```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT art_clinic_obs.ID AS Form_ID_prev, map_survival_cohort.year_quarter_id_reg, art_clinic_obs.hdepartment_id, map_survival_cohort.sub_group, map_survival_cohort.data_element_reg, map_survival_cohort.data_element_surv
FROM code_year_quarter INNER JOIN (art_clinic_obs INNER JOIN map_survival_cohort ON art_clinic_obs.year_quarter_id = map_survival_cohort.year_quarter_id_reg) ON code_year_quarter.ID = map_survival_cohort.year_quarter_id
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter])) ORDER BY art_clinic_obs.ID;
```

chk_surv_de_reg
```sql
PARAMETERS [Enter year] Short, [Enter quarter] Short;
SELECT chk_surv_de_reg_base.Form_ID_prev, map_survival_cohort.year_quarter_id_reg, chk_surv_de_reg_base.hdepartment_id, obs_dimensions.ID AS obs_dimensions_id, chk_surv_de_reg_base.sub_group,chk_surv_de_reg_base.data_element_reg, chk_surv_de_reg_base.data_element_surv
FROM obs_dimensions INNER JOIN chk_surv_de_reg_base ON obs_dimensions.art_clinic_obs_id = chk_surv_de_reg_base.Form_ID_prev
WHERE (((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398));
```


### Obsolete queries

Queries that either didn't work at all or run much slower, but aren't needed anyways.

* calc_test
* calc_test_result
* pmtct_data

### Unclear queries / Slow or too slow queries 

chk_outc
chk_outc_new
chk_outc_new_outlier
chk_art_cohort_outcome_prev_now
chk_surv_reg
chk_surv_reggroup
chk_surv_reg_diff
chk_surv_de_reg_agg
htc_set_site_district_greater_allq
report_oi_quart_cum_expos_result_zone
art_drug_stock_consum_year_quarter
report_pmtct_trend_union
report_pmtct_trend
report_pmtct_trend_chart
report_pmtct_trend_xtab
supply_item_ART_levels_agg
art_clinic_obs_certif_sched
complete_join_report_drug_stocks
art_cum_to_death

### Reports

#### report_tb_ks_oc_cm

fails with ODBC error

#### art_reg_cum_now_valid_new

The multi-part identifier "dbo.obs.data_value" could not be bound."

#### recreate distribution list

happened once, unclear if a problem

you tried to assign the null value to a variable that is not a variant datat type

#### Review draft allocation list

Lock finalized list