## Overview

### Migratable

* Raw data for tables
* Indexes

### Not migratable

* Lookup Tables (queries and display controls)
* Input Mask
* Captions for Field and Table
* Format (like & &&& &&& &&& for phones)
* VBA code

### Unclear

* Validation
* Queries required to be migrated?
* YesNo Datatype
    * to nullable bit
    * The bit column 'Voided' has no default value. To avoid problems with null values in Access applications, the default value '0' was added to target column.
    * In VBA code 0: true, -1: false; In Access export 1: true, 0: false

### To be validated

* All Indexes
* Default values, e.g. art_person.date works

## Findings

### Security

* Migration doesn't work with MDW file; needs to be removed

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

### Non-migrated tables due to lookup columns

* code_facility_GPS: No PK, hfacility_id is lookup column
* supply_item: not migrated at all, 189 rows missing
* psm_relocate: not migrated at all, 31696 rows missing; supply_item_id is lookup column

### SSMA_TimeStamp

* relevant for Access Frontends for added concurrency as for some columns it can't detect whether its local dataset is still the most recent one on the server; apparently Access autoamtically detects such a column in linked tables and includes it in its UPDATE and DELETE statements
* useful to add a TimeStamp filed as a default to every SQL Server table
* MS recommends to switch to datatype rowversion, but the SSMS doesn't support it. Appears as if rowversion and tiemstamp are fully synonymis
* should not be updated manually, e.g. via INSERT statements or (partial) data imports
* http://stackoverflow.com/a/12943961
* https://support.office.com/en-us/article/Move-Access-data-to-a-SQL-Server-database-by-using-the-Upsizing-Wizard-5d74c0df-c8cd-4867-8d07-e6e759d72924?CorrelationId=6463e63a-3477-4526-8b62-5ae4f6c4b788&ui=en-US&rs=en-US&ad=US&ocmsassetID=HA010275537
