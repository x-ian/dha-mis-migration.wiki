## Common

### Validation messages are not user frontend

* Error messages

### Queries

While it might be possible to move some/many of the query to a view definition on MSSQL, others might depend on local Access tables in the frontends. Unclear how these one can be detected.

### Query sorting

The order of records within the queries seem to differ at time. In the SQL standard an ORDER BY can not be provided during view creation. MSSQL offers a workaround, but even with Access queries using linked tables appear to have (minor) differences in the sorting. Current assumption is that this doesn't matter too much.

### Creation of AutoNumber IDs

Within Access AutoNumber IDs are already generated when a new record is about to be created. In Forms and also datasheet tablegrid views these numbers already show up as soon as the data entry is ready to enter data for the new record. With MSSQL IDs are only assigned once the data is saved (via ODBC). 

### ODBC call failed (error 3146): 

Maybe old version of jet engine? https://support.microsoft.com/en-us/kb/303257. But seems that even with Access 2007 this error persists.

### Newer Access versions

More recent Access versions might have a more optimised communication layer between Access Frontends and MSSQL backend tables. It might be that more queries can be parsed and offloaded to the server. Worthwhile to explore.

## Admin Frontend

22 Forms
1800 lines of VBA code

### concept_set and concept creation

Unsure at the same time a new concept_set with new concepts can be created. If yes, it might fail because of different ID generation.

## DE Frontent

6 Local tables (excluding linked tables of backend)
~71 queries (35 without params, 36 with)
21 Forms
4 Reports
2 Macros
~2000 lines of VBA code (use VBA script ExportAllCode to dump every VBA script into external files)

### Comparing results of queries dumps

For Select, union, crosstab without parameters. Appears to be ok, differences in art_drug_stock_tmptbl_formdata, chksum_obs_set_left, chksum_obs_set_left_right, chksum_obs_set_right, obs_set_tmptbl_frmdata occur, but they seem to be related due to change (AutoNumber) values. A (maybe incomplete) manual check didn't reveal differences with significance.

In total 60 MB CSV data of query results were compared.

### Adding unregistered HTC counsellor with ID 4444 (which form?)

DBEngine(0).OpenDatabase(DbPath) - OpenDatabase with LinkedTables leads to runtime error 3024; once in Form_htc_provider_obs and twice in Form_obs_set. Instead of directly open the MDB files to use their index (which doesn't work with Linked Tables), it should be possible to rewrite this to directly use the proper queries.

### Invalid query art_clinic_obs_drug_set

Underlying table art_clinic_drug_set does not exist. To be removed?

### dbSeeChanges

You must use the dbSeeChanges option with OpenRecordset when accessing a SQL Server table that has an IDENTITY column. (e.g. in Sub Form_Load of Form_art_clinic_obs_v8).

Used 20 times in 5 'files' (Form_art_clinic_obs_v8.cls, Form_htc_provider_obs.cls, Form_obs_set.cls, Form_psm_ro_item_set.cls, PubFunctions.bas).

Change OpenRecordset method to include additional 'dbSeeChanges' option (use + if multiple options need to be specified)

### Database Documenter

Access Database Documenter generates 820 pages. During the process the following error messages pop up.

The MS Office Access database engine cannot find the input table or query 'art_clinic_drug_set_'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_clinic_obs_drug_set'. Continue?

## Analyse frontend

49 Local tables (excluding linked tables of backend)
    * ~ 500 queries
        * 369 select
		    * 16 invalid, 233 with params, 120 without params
        * 6 Make Table
        * 7 Update
        * 13 Delete
        * 23 Append
        * 63 Crosstab
		    * 38 with params, 25 without params
        * 16 Union
		    * 11 with params, 5 without params
    * 40 Forms
    * 57 Reports
    * 32 Macros
    * ~4000 lines of VBA code

### dbSeeChanges

OpenRecordset used 18 times across 9 files (Form_psm_dist_round.cls, Form_psm_relo_item.cls, Form_psm_relo_transact.cls, Form_psm_relo_transact_item_review.cls, Form_psm_relocate.cls, Form_psm_relocate_relo.cls (???), Form_psm_ro_item_set.cls, Module1.bas, PubFunctions.bas).

### Comparing results of queries dumps

Among 145 automatically tested queries there are 13 which produced different dumps. The severity is unclear and it could be that some queries (e.g. union) update data. If then these queries are run multiple during testing purpose it might change data in a different way.

Roughly 500 MB of CSV dumps are compared by this approach.

### Method called test for Twillio SMS tests

The SMS module contains a method called 'test'. Unsure about the scope and visibility within Access, but this seems to be invoked from other modules when these module use a local variable test (without explicitly defining it). This can cause test messages be sent through the SMS gateway. Better to rename (remove?) this test method.

### Invalid queries

to be removed?:

    * art_clinic_obs_outc_site_quart_new
    * art_clinic_old
    * art_regimens
    * check_cd4
    * concept_lev_rep_obs
    * htc_site_agg
    * map_regimen_supply_rule_frmdata
    * psm_distribution_list_accpac
    * psm_DL6_diff
    * psm_DL6_diff_error
    * psm_DL6_diff_error_sites
    * psm_DL6_receive
    * psm_relo_item_frmdata
    * psm_relo_transact_frmdata
    * psm_relo_transact_item_review
    * psm_rule_supply_item_frmdata
    * survival_set_data
    * tb_data_year_quarter

### Performance Analyser

Run for long time (exact time unknown)
    * ~15 recommendations to add indexes to various fields to improve performance for different queries; impact unclear because usage of both reported tables and queries unknown.
        * Table NMCP_DL27_export: Add index to '1109' to optimze query art_supervision_mainreport_tmptbl_team
        * Table art_clinic_obs: Add index to fields year_qurater_id, car_regno, visit_date, start_... for query mileage
        * art_supervision_mainreport_tmptbl: Add index to team for query art_supervision_mainreport_tmptbl
        * concept: Add index to concept_id_parent, concept_name for query concept_period_label_all
        * concept_ Add index to concept_ID_parent, sort_weight for query concept_sub_group_all
        * concept: Add index to field Retired for query chksum_qry_right
        * map_regimen_supply_rule: Add index to field default_rule for query art_drug_stock_consum_year_quarter
        * map_regimen_supply_rule: Add index to active for query psm_regimen_consum_growth
        * psm_DL_item: Add index to units_received for query psm_DL_chk_missing
        * psm_DL_sheet: add index to receive_date for query psm_DL_chk_missing
        * psm_relocate: Add index to field hdepartment_id_send, hdepartment_id_receive... for query psm_relocate_relo
        * psm_rule_dim_de_list_tbl: Add index to field data_element for query concept_period_label_filter
        * supply_item: Add index to field display_label for query psm_DL_export
	* Many suggestions about additional relations between tables; impact unclear

### Database Documenter

Access Database Documenter generates roughly 3700 pages. During the process the following error messages pop up.

The microsoft office access database engine cannot find the input table or query 'chk_outc_site_quart'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_clinic_obs_outc_site_quart_new'. Continue?

the microsoft office access database engine cannot find the input table or query 'code_zone'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_clinic_old'. Continue?

the microsoft office access database engine cannot find the input table or query 'map_regimen_stock'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_regimens'. Continue?

The action query 'report_levels_app' cannot be used as a row source.
Unable to document Query 'concept_lev_rep_obs'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_rule_dim_de_list'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'map_regimen_supply_rule_firmdata'. Continue?

the microsoft office access database engine cannot find the input table or query 'supply_item_accpac'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_distribution_list_accpac'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_distribution_list_LD6_recs'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_diff'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_distribution_list_LD6_recs'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_diff_error'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_distribution_list_LD6_recs'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_diff_error_sites'. Continue?

the microsoft office access database engine cannot find the input table or query 'temp_DL6_qty'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_receive'. Continue?

The SQL statement could not be executed because it contains ambiguous outer joins. To enforce one of the joins to be performed first, create a separate query that performs the first join and then include that query in your SQL statement.
Unable to document Query 'psm_regim_consum_growth' Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_item_app'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_item_frmdata'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_transact_frmdata'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_transact_item_review'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_rule_supply_item_'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_rule_supply_item_frmdata'. Continue?

The MS Office Access database engine cannot find the input table or query 'survival_set_agegroup'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'survival_set_data'. Continue?

The MS Office Access database engine cannot find the input table or query 'temp_tb_'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'tb_data_year_quarter'. Continue?

