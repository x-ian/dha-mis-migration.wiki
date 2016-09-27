## Overview

### Features to be lost / Not migrate-able

* UI-related definitions for tables and columns like captions, formats and input masks
* Lookup columns need to be moved from table definitions into forms
* Ability to directly edit data in GridView for single tables with lookup column logic or input masks
* Automatic 'Push' for data updates between different Access-only users. In MSSQL a pull or refresh is required if data on the server changed. Doesn't appear to be relevant here and unclear if this even works with the current split in frontend and backend DBs.
* Without any further scripting, the a completely-offline-scenario doesn't work. This could be useful for presentation, testing or dev purposes.

* Automatic Lookup Tables (queries and display controls)
* Captions for Fields and Tables
* Input Masks
* Formats (like & &&& &&& &&& for phones)
* VBA code
* Validation Texts

### Migrate-able

* Tables
* Indexes
* Views (Query in Access-lingo)

### To be validated

* All Indexes migrated?
* All Default values migrated? E.g. art_person.date works, but others like dates?
* All Validation Rules for fields migrated?
* All Validation Rules for tables migrated?

* YesNo Datatype
    * Converted to nullable bit
    * The bit column 'Voided' has no default value. To avoid problems with null values in Access applications, the default value '0' was added to target column.
    * In VBA code 0: true, -1: false; In Access export 1: true, 0: false; Impact on VBA code or other expressions?
* Unlike Access states when opening the Design view of a linked table, it still allows to change at least some of its settings. E.g. Format patterns for a field like phone number can be entered and are used in the default data sheet view. However these changes will get overwritten after re-linking the table. It is unclear if such UI-related features will work the same way as in the Access-only environment (e.g. automatically being used in derived forms, ...). If yes, then it could be worthwhile to explore this further. As these settings get overwritten during each (re)link (as their is no place on the MSSQL table definitions), it might be helpful have some VBA code adding them automatically. 
    * [[http://sourcedaddy.com/ms-access/modifying-linked-tables.html]]
	* [[https://bytes.com/topic/access/answers/207818-change-input-mask-code]]
* Date vs Time fields: Access seems to somehow automatically decide when to use date only and when to use time only input fields (maybe based on Input mask?). In MSSQL both types are created as datetime fields. Unsure if the date or time validation rules work properly in every scenario. E.g. for art_clinic_obs.starttime the generated SQL constraint also includes checks of the (min?) date, not only the time (of visit day?): (([start_time]>='12/30/1899 6:30:0' AND [start_time]<='12/30/1899 18:0:0' OR [start_time] IS NULL)). For this case this check look good, as Access internal stores every time-only field with the date 12/30/1899.
* Transactional behaviour?

#### Keys used in Access-to-MSSQL

When you create an ODBC-linked table, Office Access looks first for a clustered unique index. Each SQL Server table can only have one clustered index, which determines the order in which the data is physically stored. The clustered index does not have to be the primary key and does not even have to be a unique index (if not, SQL Server adds a value for each row that makes it unique). If all your unique indexes are nonclustered, Office Access uses the one that happens to be listed first alphabetically, which may not be the most efficient choice.

If you have an index that you want Office Access to use for the keyset, it should either be a clustered index or it should have a name that sorts to the top of an alphabetical list. To control the choice of index programmatically or when you don't have control over the index names on SQL Server, there is no Office Access property that you can set in code. However, you can do something that seems like it shouldn't be possible: you can execute a Data Definition Language (DDL) query in Office Access that creates an index on the Office Access link itself, without affecting the linked SQL Server table. If you want to change a link from using one unique index to using another, you first must drop the index being used, because Office Access prevents you from creating a second unique index for a link that already has one assigned.

from [[https://technet.microsoft.com/en-us/library/bb188204(v=sql.90).aspx]]

### new errors(?)

Synchronization Error	Introducing FOREIGN KEY constraint 'art_person${CA55C24B-9004-47AF-80C6-3B6BBDB84807}' on table 'art_person' may cause cycles or multiple cascade paths. Specify ON DELETE NO ACTION or ON UPDATE NO ACTION, or modify other FOREIGN KEY constraints.
Could not create constraint or index. See previous errors.

Synchronization Error	Introducing FOREIGN KEY constraint 'concept${4A80ABC1-7C3F-4BBB-A42C-BAF71EED6BCD}' on table 'concept' may cause cycles or multiple cascade paths. Specify ON DELETE NO ACTION or ON UPDATE NO ACTION, or modify other FOREIGN KEY constraints.
Could not create constraint or index. See previous errors.

Synchronization Error	Introducing FOREIGN KEY constraint 'htc_person${83AFCB26-7BC2-4DC4-B3BC-34BCE09B2294}' on table 'htc_person' may cause cycles or multiple cascade paths. Specify ON DELETE NO ACTION or ON UPDATE NO ACTION, or modify other FOREIGN KEY constraints.
Could not create constraint or index. See previous errors.

## Findings

### Security

* Migration doesn't work with MDW file; needs to be removed

### Empty tables

No problem for migration, but maybe these empty table are no longer or not yet needed?

* htc_obs.csv
* htc_obs_dimensions.csv
* htc_site_obs.csv
* htc_site_person_obs.csv
* htc_supervisor.csv
* psm_ro_site.csv

### Lookup columns & Queries/views

TODO: Unsure about current approach of using queries. Is appears as if they are not only part of the bacckend, but if necessary also copied to the frontends (instead of being linked in). E.g. query art_person_duplicate exists both in backend and DE frontend. Does it even make sense to migrate them to MSSQL or should they simply remain in their respective frontends as 'native' Access queries accessing the linked tables from MSSQL?

Lookup columns:

* 109 Lookup columns
* 17 Lookups make use of 5 predefined select queries
* 18 have static mappings like 0 for N, 1 for Y, 9 for blank
    * 5 'categories' of mappings, could be worthwhile to also refer to an externalised definition to avoid future copy&paste and increase consistency (e.g. always representing 0 with N instead of No in one case)
* 74 have direct SQL SELECT statements
    * ~30 queries across 6 categories are exact clones, for maintenance & consistency already candidates to be externalised/unified in dedicated queries/views
    * ~13 overall 'categories' of mappings (assuming minor differences can be unified), worthwhile to try and unify the ones with minor differences
	
When linking queries into Access through ODBC, they simply appear as tables.

String concatenation in Access is done through &, e.g. person.lastname & " " & person.firstname. If a field contains NULL, then an empty string '' ist used. In MSSQL however a concatenation is done with + (like person.lastname + ' ' + person.firstname) and will result in a NULL value itself, if one or more columns contain NULL. Instead of using + as also done through the migration assistant, the function CONCAT can be used to avoid testing for IsNull on every nullable field. This leads to CONCAT(person.lastname, ' ', person.firstname).

In SQL 'ordinary' views can not have an order criteria. As a workaround, a view definition with TOP <max number> can be used.

Notes to myself: The Lookup definition can be summaries and partially analysed by custom CSV dump of Access table definitions and some scripting: tr '|' '\n' < TableCreateDefinition.csv | grep Lookup | sort
	
#### art_person_deduplicate (select query) 

used in:

* art_sched_person
* art_staff
* art_staff_obs

Issues:

* Syntax Errors: "identifier not converted (4); View definition contains 2 Format and 2 Iif statements"

Solution: Create a view with this definition:
```sql
USE [HIVData]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE VIEW [dbo].[art_person_deduplicate]
AS 

SELECT TOP 9223372036854775807 WITH TIES   
  art_person.ID, 
  CONCAT(art_person_1.NameLast, ' ', art_person_1.NameFirst, ', ', art_person_1.Position, ' (' + art_person_1.phone + ')', IIf(art_person.ID<>art_person.DeDuplicate_ID, ' (VOIDED)', '')) AS person, 
  art_person.DeDuplicate_ID
FROM art_person 
  INNER JOIN art_person AS art_person_1 ON art_person.DeDuplicate_ID = art_person_1.ID
ORDER BY Person;

GO
```

TODO: There is no immediate replacement for the FORMAT function used in Access; formatting is not done for now. One solution is to manually split the phone string into its subcomponents and add/concat spaces in between.

#### hdepartment_name (select query) 

used in:

* psm_relocate (fields hdepartment_id_send and hdepartment_id_recv)

Issues:
 
* Errors: "identifier not converted (2); Query definition contains a Trim and an Iif statement"

Solution: Create a view with this definition
```sql
USE [HIVData]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE VIEW [dbo].[hdepartment_name]
AS 

SELECT TOP 9223372036854775807 WITH TIES   
  code_hdepartment.ID,
  CONCAT(
    LTRIM(RTRIM(
      CONCAT(
	    [hfacility_name], 
	    ' ', 
	    IIf([hservice]=294,[name_healthdept],'')
	  )
    )),
    ' (', 
    concept_hservice.concept_name, 
    '), ',
    concept_district.concept_name
  ) AS SiteName

FROM (concept AS concept_district 
  INNER JOIN code_hfacility ON concept_district.ID = code_hfacility.district) 
  INNER JOIN (code_hdepartment 
  INNER JOIN concept AS concept_hservice ON code_hdepartment.hservice = concept_hservice.ID) 
  ON code_hfacility.ID = code_hdepartment.hfacility_id

ORDER BY SiteName;
```

#### map_regimen_stock_data (select query) 

used in:

* map_regimen_supply_rule

No migration issues

#### supply_item_label (select query) 

used in:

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

* Warning: "View columns with same name (concept_3.concept_name and concept_4.concept_name)." Every column in MSSQL views needs to have an unique name.
* With automatic migration the resulting view on MSSQL can not be used leading to a "Unable to open view in MSSQL: Msg 245, Level 16, State 1, Line 2; Conversion failed when converting the varchar value ')' to data type smallint."

Solution: Create view with following definition
```sql
USE [HIVData]
GO

SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE VIEW [dbo].[supply_item_label]
AS 

SELECT TOP 9223372036854775807 WITH TIES
  supply_item.ID, 
  CONCAT(concept.concept_name, ' ', [strength], ' ', concept_3.concept_name, ' (', [pack_size], ' ', concept_2.concept_name, ')') AS supply_item_label, 
  concept_3.concept_name as concept_3_name, 
  concept_4.concept_name as concept_4_name
FROM concept 
INNER JOIN ((((supply_item INNER JOIN concept AS concept_1 ON supply_item.presentation = concept_1.ID) 
INNER JOIN concept AS concept_2 ON supply_item.pack_unit = concept_2.ID) 
INNER JOIN concept AS concept_3 ON supply_item.pack_type = concept_3.ID) INNER JOIN concept AS concept_4 ON supply_item.inventory_unit = concept_4.ID) ON concept.ID = supply_item.item

ORDER BY supply_item_label;
```

#### to be removed / historical:

* Malaria_append_DL29
* malaria_append_query
* Malaria_append_query_DL30
* DL30_sites_not_appended
* malaria_dl30_appended
* malaria_file

#### Unknown purpose, unused?

not referred in lookup columns / unknown queries / to be removed?

* art_staff_obs_app (append query)
* obs_dimension_append_query (append query)
* ANC_New_Reg_validation (crosstab query)
* summation_check_anc (select query)
* Merging_temp_table (select query) 

#### code_yn 

Query doesn't exist, but referred in code_hdepartment.htc_mohcertified. To be removed?

### Database Documenter

The MS Office Access database engine cannot find the input table or query 'NMCP_DL29_export'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'Malaria_append_DL_29'. Continue?

Unable to find item. 
Unable to document Query 'summation_check_anc'. Continue?

### Datatype Currency

* used 3x in pop_map and pop_sex_district
* replace with decimal?

### Field name 'User'

* Column 'User' has a name that might cause problems for the Access application to function correctly against MSSQL. At least if not properly enclosed within [].

### Space in field names

* Facility name, requires enclosing [] or rename to be more compliant with SQL
* Organisational unit name, requires enclosing [] or rename to be more compliant with SQL

### Datatypes Float vs. Real vs. Decimal/numeric

* Prefer Decimal whenever less precision than 38 digits is needed
* [[http://stackoverflow.com/questions/1056323/difference-between-numeric-float-and-decimal-in-sql-server]]

### Constraint violations (due to newly introduced checks?)

* art_person
    * 5116 rows where qualification is null
    * DoCmd.RunSQL "UPDATE art_person SET [Qualification]=888 WHERE [Qualification] IS NULL;"
* psm_dist_item
    * 10671 rows where units_adjusted (relocated) or consum_min is null
    * DoCmd.RunSQL "UPDATE psm_dist_item SET [units_adjust]=0 WHERE [units_adjust] IS NULL;"
    * DoCmd.RunSQL "UPDATE psm_dist_item SET [consum_min]=0 WHERE [consum_min] IS NULL;"

### Sync errors due to syntax errors

* incorrect syntax near '>': art_clinic_obs
    * Change validation rule for start time to: Between #6:30:00 AM# And #6:00:00 PM# Or Is Null
    * Change validation rule for end time to: Between #8:30:00 AM# And #11:30:00 PM# Or Is Null
    * TODO: In recent version of DB parenthesis were introduced around the times. Necessary?

* incorrect syntax near '>': htc_site_obs
    * doesn't contain any record; similar problem like above art_clinic_obs
    * Change validation rule for start time to: Between #6:30:00 AM# And #6:00:00 PM# Or Is Null
    * Change validation rule for end time to: Between #8:30:00 AM# And #11:30:00 PM# Or Is Null
    * TODO: In recent version of DB parenthesis were introduced around the times. Necessary?
	
* incorrect syntax near the keyword like: htc_person
    * Validation for field email contains the word/function Like. SSMA can't parse this expression.
    * Replace validation prior of migration from 
```
Is Null Or ((Like "*?@?*.?*") And (Not Like "*[ ,;]*"))
```
to
```
Is Null Or Is Not Null
```
and after migration modify constraint on MSSQL to
```
[email] IS NULL OR ([email] LIKE '%_@_%_.__%' AND [email] NOT LIKE '%[ ,.]%')
```

### Time-only date fields

Access can use time-only date fields. Unsure when Access decides to use date or time; maybe through the defined input mask? Even when using time-only fields, the data is stored in an underlying datetime field. The date fraction of it is automatically set to '12/30/1899' (default minimum date value in Access?). Validation Rules for these fields do not need to specify this 'default' date fraction and the automatic migration also works, but constraints within MSSQL need to explicitly include this date. Like: (([start_time]>='12/30/1899 6:30:0' AND [start_time]<='12/30/1899 18:0:0' OR [start_time] IS NULL))

Time-only fields are only actively used in table art_clinic_obs for the fields start_time and end_time and defined for table htc_site_obs which doesn't have any records.

### Unusual data

* psm_dist_item: Some very low numbers with min of -53992676 for ZCH
* psm_dist_item: Some very high numbers with max of 54001108 for Pirimiti Health Centre

### Float representation of 0

* rounding differences in table obs
* -0.00 instead of 0.00
* -many 'close-to-0' floats like 1.0e-03

### Nullable ID field

Still migratable, but maybe readonly through Access frontend.

* htc_prov is nullable and not required, although every row has a valid entry

### Tables without PK 

Tables in Access with an AutoNumber field and the column name ID (maybe even as only part of its name) will be automatically treated as an PK/index field in Access (according to some source on the web; maybe additional validation useful). During the migration to MSSQL these fields are automatically treated as Primary Keys and do not require additional attention.

However some tables do not fit into the above category. They are still migrate-able, but according to some web sources maybe readonly through Access frontends. In my tests with the Access 2007 and MSSQL 2014 this wasn't the case, but it still seems advisable to add 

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

Leads to unique key violations during import for all remaining 67 rows with null value for CMS_code.
Workaround: Change Index definition in access from Unique to with duplicates?

### Non-migrated tables due to lookup columns

* code_facility_GPS: No PK, hfacility_id is lookup column

### psm_relocate unique index violation

Unique index violation for combined index uniq on columns:

* hdepartment_id_send
* hdepartment_id_recv
* supply_item_ID
* move_date
* expiry_date (optional, nullable)

Access allows this data constellation (maybe because the unique index was introduced/changed later?), whereas the MSSQL denies to insert these records according to the matching index. There are 78 violations with each 2 or 3 rows resulting in 169 problematic records.

The business meaning is unclear: Should it be possible to have multiple drug relocations for one facility of same drug on same day? If yes, then index definition might be wrong; if not, then data needs cleanup prior to migrate.

For now the problematic records were deleted to satisfy the unique constraint. But the duplicate records have been randomly identified (e.g. without looking in other fields like dispatched units). Therefore it is not guaranteed that the correct duplicates were eliminated. 

The following statement from the VBA Immediate windows was used to clean up the records: 
```
DoCmd.RunSQL "delete from psm_relocate where id in (2211, 14606, 33485, 28843, 12624, 2658, 5389, 24425, 12206, 922, 750, 754, 1576, 2097, 12623, 2796, 12266, 1596, 12716, 22310, 409, 2096, 743, 892, 17526, 2661, 22283, 12267, 12286, 15423, 2704, 6854, 1597, 17353, 17103, 5388, 12489, 22272, 22288, 22290, 24424, 24435, 24460, 12197, 12195, 12200, 12205, 22835, 14398, 2971, 7657, 27166, 7658, 21832, 6281, 14317, 26874, 29780, 5418, 28820, 28821, 26873, 33476, 24442, 3987, 27010, 27015, 19154, 15806, 26981, 26868, 19165, 19386, 32771, 12210, 28344, 12213, 6789, 16413, 16411, 16412, 12620, 31352, 29909, 33030, 21419, 32155, 34503, 34497, 34501, 34498, 35228, 35226, 34814, 34806);"
```

In case the above calculation of duplicates needs to be rerun, follow these steps:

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

1. Export or copy/paste results of query psm_relocate_duplicates2 into Excel/Texteditor and search&replace to get all IDs in one line separated by a comma.

1. Update above DELETE statement with updated list of IDs from previous step.

### psm_relocate in Access datasheet view has errors when using filters or sort

"Syntax error in query. Incomplete query clause." when sorting table psm_relocate via columns already in Access. 

Unclear if this has a major impact on the application (maybe not). Might be that there is an Access bug (at least in 2007) where a simple reference of a query from the RowSource Lookup Column leads to this?

### SSMA_TimeStamp

Due to different locking and concurrency behaviour, some tables (depending on the used columns) need an additional readonly column as a 'rowversion'. This is used by Access to detect and potentially cancel concurrent edits.

* Relevant for Access Frontends for added concurrency as for some columns it can't detect whether its local dataset is still the most recent one on the server; apparently Access automatically detects such a column in linked tables and includes it in its UPDATE and DELETE statements.
* Useful to add a TimeStamp column as a default to every MSSQL table.
* MS recommends to switch to datatype rowversion, but the SSMS doesn't support it. Appears as if rowversion and timestamp are fully synonymic.
* Should not/never be updated manually, e.g. via INSERT statements or (partial) data imports.
* [[http://stackoverflow.com/a/12943961]]
* [[https://support.office.com/en-us/article/Move-Access-data-to-a-SQL-Server-database-by-using-the-Upsizing-Wizard-5d74c0df-c8cd-4867-8d07-e6e759d72924?CorrelationId=6463e63a-3477-4526-8b62-5ae4f6c4b788&ui=en-US&rs=en-US&ad=US&ocmsassetID=HA010275537]]
