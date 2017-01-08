## Data Entry

### Query optimizations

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

Note: There seems to be a bug in SSMS which leads to an error when using the query desginer with above definition ([[https://connect.microsoft.com/SQLServer/feedback/details/587490/cannot-call-methods-on-date]])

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
* 


## Supervision analysis

### Prepare databases

### First results

26 deltas result differences in 394 automatically executable select, crosstab, union queries

These queries have been execluded as they either failed after migration or took waaaay too long (OUTDATED LIST, details below):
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

#### Kind of OK

##### psm_DL_item_frmdata

differs, due to ssma timestamp?

##### psm_relocate_DN_data

differs only in ssma timestamp

##### psm_relocate_quarter_stopdate

only differs in ssma timestamp

##### psm_relocate_transaction

only differs in ssma timestamp

##### psm_rule_supply_batch

only differs in ssma timestamp

##### code_hfacility_GPS_valid

empty, underlying table code_hfacility_GPS deleted, query obsolete

##### art_staff_person

Minor differences, appears to be ok: 888 as default position (due migration instructions) and column sort (value 1 seems to be changed to 106)

#### Solved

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
FROM code_year_quarter, art_clinic_obs INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((obs.data_element) In (94,175,176,178,179,434,435,1034,1037,1036,1039)) AND ((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3))
GROUP BY 1, art_clinic_obs.year_quarter_id
ORDER BY art_clinic_obs.year_quarter_id
PIVOT obs.data_element In (94,175,176,178,179,434,435,1034,1036,1037,1039);

##### art_sched_set_rank

Problem: select count(*) in field list of SELECT

Replace both (DateAdd("h"... occurrences with (DateAdd("HH"... and switch to SQL Passthrough query

SELECT art_sched_set_rank.hdepartment_id, art_sched_set_rank.year_quarter_ID, art_sched_set_rank.team, art_sched_set_rank.sched_date, art_sched_set_rank.sched_seq, 1+(SELECT count(*) FROM art_sched_set WHERE art_sched_set.year_quarter_ID = art_sched_set_rank.year_quarter_ID AND art_sched_set.team = art_sched_set_rank.team AND (DateAdd("HH",art_sched_set.sched_seq, art_sched_set.sched_date)) < (DateAdd("HH",art_sched_set_rank.sched_seq, art_sched_set_rank.sched_date))) AS rank
FROM art_sched_set AS art_sched_set_rank
ORDER BY art_sched_set_rank.year_quarter_ID, art_sched_set_rank.team, art_sched_set_rank.sched_date, art_sched_set_rank.sched_seq;

##### art_reg_quart_pub_priv

Problem: Between condition of art_clinic_obs.year_quarter_id doesn't work with MSSQL, rewrite query to:

PARAMETERS [Enter year] Short, [Enter quarter] Short;
TRANSFORM Sum(obs.data_value) AS SumOfdata_value
SELECT art_clinic_obs.year_quarter_id, obs_dimensions.period_report, Sum(obs.data_value) AS [Total ART registrations]
FROM code_year_quarter, ((concept AS concept_hsector INNER JOIN code_hdepartment ON concept_hsector.ID = code_hdepartment.hsector) INNER JOIN art_clinic_obs ON code_hdepartment.ID = art_clinic_obs.hdepartment_id) INNER JOIN (obs_dimensions INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id
WHERE (((code_year_quarter.year)=[Enter year]) AND ((code_year_quarter.quarter)=[Enter quarter]) AND ((art_clinic_obs.year_quarter_id) <= [code_year_quarter].[ID]) AND ((art_clinic_obs.year_quarter_id) >= [code_year_quarter].[ID]-3) AND ((obs_dimensions.period_report)=394 Or (obs_dimensions.period_report)=393) AND ((obs_dimensions.sub_group)=398) AND ((obs.data_element)=5))
GROUP BY art_clinic_obs.year_quarter_id, obs_dimensions.period_report
PIVOT [concept_name] & " sites ART registrations" In ("Public sites ART registrations","Private sites ART registrations");

##### art_staff_obs_yq4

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

#### To be addressed

##### art_quart_reg_prev_now

ODBC fail

##### art_reg_cum_now_calc

ODBC fail

##### art_reg_cum_now_valid

ODBC fail

##### art_reg_cum_prev_valid

ODBC fail

##### art_sched_report

ODBC fail

##### check_tbdata_prev_avg

empty

##### code_hdepartment_spokehub

missing, ODBC fail

##### report_site_data

ODBC error, missing

### Strikingly slower queries

#### Queries excluded from perf test because of slowness

##### calc_test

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
report_oi_quart_cum_expos_result_zone
chk_art_cohort_outcome_prev_now

#### 20+ seconds queries while Access-only appears much faster

art_drug_stock_consum_year_quarter
report_pmtct_trend_union
report_pmtct_trend
report_pmtct_trend_chart
chk_surv_de_reg_agg
report_pmtct_trend_xtab
art_site_staff
supply_item_ART_levels_agg
art_clinic_obs_certif_sched
art_staff_rank
complete_join_report_drug_stocks
art_cum_to_death
