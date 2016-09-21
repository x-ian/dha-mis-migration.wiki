## Overview

### Features to be lost

* UI-related definitions with tables and columns like captions, formats and input masks
* Lookup column need to be moved into forms
* ability to directly edit data in GridView for individual tables with lookup column logic

### Migratable

* Raw data for tables
* Indexes

### Not migratable

* Lookup Tables (queries and display controls)
* Captions for Field and Table
* Input Mask
* Format (like & &&& &&& &&& for phones)
* VBA code
* Validation Text

### To be validated

* Indexes
* Default values, e.g. art_person.date works, but others like dates?
* Validation Rule for both field and table
* YesNo Datatype
    * to nullable bit
    * The bit column 'Voided' has no default value. To avoid problems with null values in Access applications, the default value '0' was added to target column.
    * In VBA code 0: true, -1: false; In Access export 1: true, 0: false

## Findings

### Security

* Migration doesn't work with MDW file; needs to be removed

### Lookup columns & Queries

Lookup columns:
* 109 Lookup columns
* 17 Lookups make use of 5 predefined select queries
* 18 have static mappings like 0 for N, 1 for Y, 9 for blank
    * 5 'categories' of mappings, could be worthwhile to also refer to an externalized definition to avoid future copy&paste and increase consistency (e.g. always representing 0 with N instead of No in one case)
* 74 have direct SQL SELECT statements
    * ~30 queries across 6 categories are exact clones, for maintenance & consistency already candidates to be externalized in dedicated queries/views
    * ~13 overall 'categories' of mappings (assuming minor differences can be unified), worthwhile to try and unify the ones with minor differences
	
art_person_deduplicate (select query) used in
* art_sched_person
* art_staff
* art_staff_obs

Issues:
* Errors: identifier not converted (4)
* Query definition contains 2 Format and 2 Iif statements

hdepartment_name (select query) in
* psm_relocate (fields hdepartment_id_send and hdepartment_id_recv)

Issues: 
* Errors: identifier not converted (2)
* Query definition contains a Trim and an Iif statement

map_regimen_stock_data (select query) in
* map_regimen_supply_rule

No migration issues

supply_item_label (select query) in
* art_drug_stocks
* map_regimen_supply
* map_supply_item_cms_code
* supply_item_ID
* psm_dist_batch
* psm_DL_item
* psm_relocate
* psm_relocate_old
* psm_ro_item
* psm_stock_report
* supply_item_set

Issues:
* Warning: View columns with same name (concept_3.concept_name and concept_4.concept_name)
* Unable to open view in SQL Server: Msg 245, Level 16, State 1, Line 2; Conversion failed when converting the varchar value ')' to data type smallint.

to be removed / historical:
* Malaria_append_DL29
* malaria_append_query
* Malaria_append_query_DL30
* DL30_sites_not_appended
* malaria_dl30_appended
* malaria_file

not referred in lookup columns / unknown queries / to be removed?
* art_staff_obs_app (append query)
* obs_dimension_append_query (append query)
* ANC_New_Reg_validation (crosstab query)
* summation_check_anc (select query)
* Merging_temp_table (select query) 

code_yn doesn't exist, but referred in code_hdepartment.htc_mohcertified. To be removed?

Notes: partially analyzed by custom CSV dump of Access table definions and some scripting: tr '|' '\n' < TableCreateDefinition.csv | grep Lookup | sort

### Datatype Currency

* used 3x in pop_map and pop_sex_district
* replace with decimal?

### Field name 'User'

* Column 'User' has a name that might cause problems for the Access application to function correctly against SQL Server. At least if not properly enclosed within [].

### Space in field names

* Facility name, requires enclosing [] or rename to be more compliant with SQL
* Organizational unit name, requires enclosing [] or rename to be more compliant with SQL

### Datatypes Float vs. Real vs. Decimal/numeric

* Prefer Decimal whenever less precision than 38 digits is needed
* http://stackoverflow.com/questions/1056323/difference-between-numeric-float-and-decimal-in-sql-server

### Constraint violations (due to newly introduced checks)

* art_person
    * 5116 rows where qualification is null
    * DoCmd.RunSQL "UPDATE art_person SET [Qualification]=888 WHERE [Qualification] IS NULL;"
* psm_dist_item
    * 10671 rows where units_adjusted (relocated) or consum_min is null
    * DoCmd.RunSQL "UPDATE psm_dist_item SET [units_adjust]=0 WHERE [units_adjust] IS NULL;"
    * DoCmd.RunSQL "UPDATE psm_dist_item SET [consum_min]=0 WHERE [consum_min] IS NULL;"

### Sync errors due to syntax errors

* incorrect syntax near '>': art_clinic_obs
* incorrect syntax near the keyword like: htc_person
* incorrect syntax near: htc_site_obs

### Unusual data

* psm_dist_item: Some very low numbers with min of -53992676 for ZCH Some very high numbers with max of 54001108 for Pirimiti Health Centre

### Float representation of 0

* rounding differences in table obs
* -0.00 instead of 0.00
* -many 'close-to-0' floats like 1.0e-03

### Nullable ID field (still migratable)

* htc_prov is nullable and not required, although every row has a valid entry

### Tables without PK (still migratable)

* map_supply_item_cms_code: Field cms_code unique & not nullable, but not PK
* map_user: Field user unique & not nullable, but no PK
* population: Uniq with year, district, rururb, sex age5
* pop_sex_district_hiv
* NMCP_DL20_export, NMCP_DL21_export: No index at all
* NMCP_DL_26_export, NMCP_DL30_export: Non-unique index 

### supply_item

* supply_item: not migrated at all, 189 rows missing
* supply_tem.CMS_code 
    * 68 of 189 rows with null value
    * index defined with
        * not required
        * allow zero length
        * but also index without duplicates

Leads to unique key violations during import for all remaing 67 rows with null value for CMS_code.
Workaround: Change Index definition in access from Unique to with duplicates?

### Non-migrated tables due to lookup columns

* code_facility_GPS: No PK, hfacility_id is lookup column
* psm_relocate: not migrated at all, 31696 rows missing; supply_item_id is lookup column


### psm_relocate unique index violation

Unique index violation for combined index uniq on columns:
* hdepartment_id_send
* hdepartment_id_recv
* supply_item_ID
* move_date
* expiry_date (optional, nullable)

Access allows this data constellation (maybe because the unique index was introduced/changed later?), whereas the SQL server denies to insert these records according to the matching index. There are 78 violations with each 2 or 3 rows resulting in 169 problematic records.

The business meaning is unclear: Should it be possible to have multiple drug relocations for one facility of same drug on same day? If yes, then index definition might be wrong; if not, then data needs cleanup prior to migrate.

For now the problematic records were deleted to satisfy the unique constraint. But the duplicate records have been randomly identified (e.g. without looking in other fields like dispatched units). Therefore it is not guaranteed that the correct duplicates were eliminated. 

The following statement from the VBA Immideate windows was used to clean up the records: DoCmd.RunSQL "delete from psm_relocate where id in (2211, 14606, 33485, 28843, 12624, 2658, 5389, 24425, 12206, 922, 750, 754, 1576, 2097, 12623, 2796, 12266, 1596, 12716, 22310, 409, 2096, 743, 892, 17526, 2661, 22283, 12267, 12286, 15423, 2704, 6854, 1597, 17353, 17103, 5388, 12489, 22272, 22288, 22290, 24424, 24435, 24460, 12197, 12195, 12200, 12205, 22835, 14398, 2971, 7657, 27166, 7658, 21832, 6281, 14317, 26874, 29780, 5418, 28820, 28821, 26873, 33476, 24442, 3987, 27010, 27015, 19154, 15806, 26981, 26868, 19165, 19386, 32771, 12210, 28344, 12213, 6789, 16413, 16411, 16412, 12620, 31352, 29909, 33030, 21419, 32155);"

Rerun the duplicate records identification:

1. Create a query 'psm_relocate_duplicates1' with this SQL definition:
```sql
SELECT min(psm_relocate.id), psm_relocate.supply_item_id, psm_relocate.expiry_date, psm_relocate.move_date, psm_relocate.hdepartment_id_send, psm_relocate.hdepartment_id_recv, Count(*) AS Expr1
FROM psm_relocate
GROUP BY psm_relocate.supply_item_id, psm_relocate.expiry_date, psm_relocate.move_date, psm_relocate.hdepartment_id_send, psm_relocate.hdepartment_id_recv
HAVING (((Count(*))>1))
```

1. Create query 'psm_relocate_duplicates2':
```sql
SELECT psm_relocate.ID, psm_relocate.supply_item_ID, psm_relocate.move_date, psm_relocate.hdepartment_id_send, psm_relocate.hdepartment_id_recv, psm_relocate.expiry_date, psm_relocate.phone_authrecv, psm_relocate.move_units, psm_relocate.move_date, psm_relocate.move_rsn, psm_relocate.receive_packs, psm_relocate.receive_units, psm_relocate.receive_date, psm_relocate.User, psm_relocate.TimeStamp, psm_relocate.UpdateUser, psm_relocate.UpdateTimeStamp
FROM psm_relocate INNER JOIN psm_relocate_duplicates1 ON (psm_relocate.move_date = psm_relocate_duplicates1.move_date) AND (psm_relocate.hdepartment_id_recv = psm_relocate_duplicates1.hdepartment_id_recv) AND (psm_relocate.hdepartment_id_send = psm_relocate_duplicates1.hdepartment_id_send) AND (psm_relocate.supply_item_ID = psm_relocate_duplicates1.supply_item_id)
ORDER BY psm_relocate.supply_item_ID, psm_relocate.move_date, psm_relocate.hdepartment_id_send, psm_relocate.hdepartment_id_recv, psm_relocate.expiry_date;
```

1. Export or copy/paste results into Excel

1. Update above DELETE statement with updated list of IDs

### psm_relocate table view in Access doesn't fully work

"Syntax error in query. Incomplete query clause." when sorting table psm_relocate via columns already in Access. 

Unclear if this has a major impact on the application (but most likely not serious). Might be that there is an Access bug (at least in 2007) where a simple reference of a query from the RowSource Lookup Column leads to this?

### SSMA_TimeStamp

* relevant for Access Frontends for added concurrency as for some columns it can't detect whether its local dataset is still the most recent one on the server; apparently Access autoamtically detects such a column in linked tables and includes it in its UPDATE and DELETE statements
* useful to add a TimeStamp filed as a default to every SQL Server table
* MS recommends to switch to datatype rowversion, but the SSMS doesn't support it. Appears as if rowversion and tiemstamp are fully synonymis
* should not be updated manually, e.g. via INSERT statements or (partial) data imports
* http://stackoverflow.com/a/12943961
* https://support.office.com/en-us/article/Move-Access-data-to-a-SQL-Server-database-by-using-the-Upsizing-Wizard-5d74c0df-c8cd-4867-8d07-e6e759d72924?CorrelationId=6463e63a-3477-4526-8b62-5ae4f6c4b788&ui=en-US&rs=en-US&ad=US&ocmsassetID=HA010275537
