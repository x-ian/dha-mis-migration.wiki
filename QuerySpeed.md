## Supervision analysis

### Query Analysis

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

### Preliminary analisys of query differences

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