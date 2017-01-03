## Data Entry

### Query optimizations

#### obs_set_tmptbl_de_update

* Is used to update (Frontend) local temporary Access tables that collect data points for an already entered cohort report of one facility.
* Only contains around 1500 rows, but is updated from 15 million obs rows and 400000 obs_dimensions rows.
* Inner joins 2 local and 2 linked tables (obs, obs_dimensions) together
* Takes much longer with MSSQL (not measured, but maybe 4x slower); now around 10 seconds
* SQL Profiler shows, that for one invocation a few 1000 ODBC calls are executed.
* Assumption (without full confirmation): 
    * Nested inner joins prevent query parser from collecting 1500 joined records from MSSQL first and then invoking the update operation. Instead for every update a new request (maybe more precisely a reposition of the cursor) is invoked on MSSQL.
	* Or Access doesnt understand that the parameter (art_clinic_obs_v8.ID) to filter out the majority of records () can also be applied to the obs and obs_dimensions join and need to pull the complete result of the join (15 million records) before it can filter the records.

Optimization attempts:

1 Passthrough queries not possible due to local tables. Also passthrough queries can not be parameterized (as stupid as this sounds)
1 Server-side view between obs and obs_dimensions
    * Very fast, but when used within the update query with the local tables a message 'Operation must use an updatable query' appears. Even though the records from the view are only used as a source to update a local table (also stupid, but true)
1 'Outsouring' of the join between obs and obs_dimensions in a dedicated select query in Access. When used standalone (not within the update query), it is also very fast. However when used in the update query, performance goes back to MSSQL slow speed.
1. Using above Access query join between obs and obs_dimensions plus the same parameter as the update query  ((obs_dimensions.art_clinic_obs_id)=[Forms]![art_clinic_obs_v8]![ID]). This appears to give Access the hint to first properly filter the obs and obs_dimensions join and then use the result for the update operation, hence back to Access-only fast execution time.

obs_set_tmptbl_de_update_BASE: 
```sql
SELECT obs.ID, obs.obs_dimensions_ID, obs.data_element, obs.data_value, obs_dimensions.art_clinic_obs_id, obs_dimensions.period_report, obs_dimensions.sub_group, obs_dimensions.User, obs_dimensions.TimeStamp
FROM obs INNER JOIN obs_dimensions ON obs.obs_dimensions_ID = obs_dimensions.ID
WHERE (((obs_dimensions.art_clinic_obs_id)=[Forms]![art_clinic_obs_v8]![ID]));
```

obs_set_tmptbl_de_update_OPTIMIZED: 
```sql
UPDATE (obs_dimensions INNER JOIN obs_dim_set_tmptbl ON (obs_dimensions.period_report = obs_dim_set_tmptbl.period_report) AND (obs_dimensions.sub_group = obs_dim_set_tmptbl.sub_group)) INNER JOIN (obs INNER JOIN obs_set_tmptbl ON obs.data_element = obs_set_tmptbl.data_element) ON (obs_dim_set_tmptbl.ID = obs_set_tmptbl.obs_dim_set_tmptbl_ID) AND (obs_dimensions.ID = obs.obs_dimensions_ID) SET obs_set_tmptbl.data_value_tmp = obs.data_value
WHERE (((obs_dimensions.art_clinic_obs_id)=[Forms]![art_clinic_obs_v8]![ID]));
```

#### art_clinic_obs_drug_stocks

Param-less select query with a simple join, returns ~ 900000 rows. Hard to optimize as all the rows are pulled by the client (Access frontend). A simple change to SQL Passthrough query could (?) slightly improve the performance.

#### data_entry_stats_page3

Using complex/aggregate functions and complex-ish join with GROUP BY and HAVING clause while using parameters (year and quarter). Access pulls a bigger resultset and applies the functions and aggregation locally. This leads to a lot of data. 12 million rows by the simple join, without any filter and aggregation, 2600 rows for the aggregated resultset being then finally filtered down to the 200 records for one year and quarter.

Solution:
Temporarily hard-coding parameters into select statement and changing the Access functions to MSSQL replacements shows that the query runs (fast enough) on the server. TODO: Validate call in Access query with FIRST('3') changed to fixed '3'. 

```sql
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

data_entry_stats_page3_OPTIMIZED
```sql
SELECT view_data_entry_stats_page3.User, view_data_entry_stats_page3.EntryDate, view_data_entry_stats_page3.DataElements, view_data_entry_stats_page3.EntryStart, view_data_entry_stats_page3.EntryStop, view_data_entry_stats_page3.Page, view_data_entry_stats_page3.Year, view_data_entry_stats_page3.Quarter
FROM view_data_entry_stats_page3
WHERE (((view_data_entry_stats_page3.Year)=[Enter year]) AND ((view_data_entry_stats_page3.Quarter)=[Enter quarter]))
ORDER BY view_data_entry_stats_page3.User DESC;
```

Note that times are displayed/formatted differently.

Other attempts (just for documentary purpose):
1 However MSSQL views are static in the sense that they can not be parameterized. Typically a client queries the view with an additional WHERE clause to filter the results. But in this case the data of the query is not static (or can be filtered by a simple WHERE clause), but changes depending on the aggregate/HAVING function. Hence moving the query to the server doesn't work.
1. A SQL Passthrough query also doesn't work, as they can not be defined with parameters. Access simply passes them as they are to MSSQL without any additional processing. 
1. One way out could be to create custom stored procedures or inline table value / user defined ([[UDF][https://msdn.microsoft.com/en-us/library/ms186755.aspx]])) functions within MSSQL; similar to [[http://stackoverflow.com/questions/1687279/can-we-pass-parameter-to-a-view-in-sql]]. This might allow to move the data processing to the server, but also increases the complexity (and potentially reduces usability as now the table/view might not be accessible as 'ordinary' tables/views). Maybe best examples found [[here][http://stackoverflow.com/a/11504933]] or [[here][http://stackoverflow.com/a/31143937]]. But most likely still doesn't seamlessly work as now the function call needs to be passed to MSSQL from Access (as in SELECT FROM my_function_name(my_parameter)) and this doesn't work with SQL Passthrough queries.
1. Dynamically generate the SQL for the SQL Passthrough query based on the current parameters needed from VBA. Unsure how this would be used in reports or the like 'above'.
1. Rewrite of logic possible? Is always the previous quarter used for data entry stats? If yes, then maybe the parameters could simply be calculated based on current day.

## Supervision analysis

### Graphical Query Analysis

Query1:
SELECT MSysObjects.Name AS QueryName, Nz([expression],[name1]) AS Source, MSysQueries.Name2 AS Alias, MSysObjects.Flags, t.Target
FROM (MSysObjects INNER JOIN MSysQueries ON MSysObjects.Id = MSysQueries.ObjectId) LEFT JOIN (SELECT ObjectId, Name1 AS Target FROM MSysQueries WHERE (Name1 Not Like "ODBC*") AND (Attribute=1))  AS t ON MSysObjects.Id = t.ObjectId
WHERE ((MSysQueries.Attribute=5)) OR ((MSysQueries.Name1 Like "ODBC*"));

Query2:
SELECT Query1.QueryName, Query1.Source
FROM MSysObjects INNER JOIN Query1 ON MSysObjects.Name = Query1.Source
WHERE ((MSysObjects.type IN (5)));

(pieced together from [[http://stackoverflow.com/questions/25199627/access-list-query-dependencies]] [[http://stackoverflow.com/questions/3994956/meaning-of-msysobjects-values-32758-32757-and-3-microsoft-access]])

CSV Export from Excel
Replace , mit ->
Replace ~ mit ''
Replace + mit _plus
Append trailing ; at each line

Add 
digraph G {
rankdir=LR;
 at beginning and
 }
 at end
 
call graphviz with dot -Tpng untitled.txt >o.png

### Prepare databases

### First results

26 deltas result differences in 394 automatically executable select, crosstab, union queries

These queries have been execluded as they either failed after migration or took waaaay too long:
art_sched_set_rank
calc_test
calc_test_result
chk_outc
chk_outc_new
chk_outc_new_outlier
chk_surv_reggroup
pmtct_data
htc_set_site_district_greater_allq
chk_surv_reg
chk_surv_reg_diff
chk_surv_de_reg
art_clinic_obs_odo_rank
chk_surv_de_reg
report_oi_quart_cum_expos_result_zone
chk_art_cohort_outcome_prev_now

### Process for Speed analysis

run CsvQueryDump for both backends
import & save into XLS
import both into access
query link based on field 3 (name), ideally incl. autonumber
copy&paste result back to XLS
change number decimal from . to , (for bloody german XLS)

### Preliminary analysis of query differences

sorting of query results different

failing queries after migration (ODBC error, query failed if not further specified)

art_clinic_obs_odo
ORDER BY ... [visit_date]+[start_time];

art_clinic_obs_outc_site_quart
empty

art_quart_reg_prev_now
missing, error?

art_reg_cum_now_calc
missing, error?

art_reg_cum_now_valid
missing, error?

art_reg_cum_prev_valid
missing, error?

art_reg_quart_pub_priv
empty

art_sched_report
missing, error?

art_staff_notnull
ssma timestamp added

art_staff_obs_yq4
empty

art_staff_person
888 as default position (due migration instructions) and column sort (value 1 seems to be changed to 106)

check_tbdata_prev
empty

check_tbdata_prev_avg
empty

code_hdepartment_spokehub
missing, error?

code_hfacility_GPS_valid
empty

psm_DL_item_frmdata
differs, due to ssma timestamp?

psm_relocate_DN_data
differs only in ssma timestamp

psm_relocate_adjust_rep
missing, error?

psm_relocate_quarter_stopdate
only differs in ssma timestamp

psm_relocate_transaction
only differs in ssma timestamp

psm_rule_supply_batch
only differs in ssma timestamp

psm_site_stock_consumpt_adjust
missing, error?

psm_site_stock_consumpt_adjust_original
missing, error?

report_expos_cohort_reg
empty

report_site_data
missing, error?

report_tb_ks_oc_cm_quart
empty