### Prerequisites

* Access, SQL Server, SSMA
* Compacted and permission-less Access 2003 DB

### Access

1. 'Cleanup' Access by executing these statements in the Immediate window of VBA
```
DoCmd.RunSQL "UPDATE art_person SET [Qualification]=888 WHERE [Qualification] IS NULL;"
DoCmd.RunSQL "UPDATE psm_dist_item SET [units_adjust]=0 WHERE [units_adjust] IS NULL;"
DoCmd.RunSQL "UPDATE psm_dist_item SET [consum_min]=0 WHERE [consum_min] IS NULL;"
```
1. Change index definition for supply_item.CMS_code according to [[Access-Findings]]
1. Change index definition for psm_relocate according to [[Access-Findings]]
1. Change validation rules for start and end time in art_clinic_obs according to [[Access-Findings]]
1. Change validation rule for email in htc_person temporarily to 'Is Null Or Is Not Null' just for migration purpose
1. Add new PK ID to pop_sex_district_hiv

### SSMA

1. Start migration wizard
1. Select all tables from Access DB except MSys... and deselect queries
1. Let SSMA create a new SQL Server DB
    * Overwriting an existing instance might be possible, but due to constraint violations it fails. Manually following and deleting the relevant tables in the correct order could work though.
1. Don't link tables

### SQL Server

1. Add timestamp column to every table (via SQL Server Management Studio)
1. Paste code into new query of SSMS windows and execute
```sql
SELECT
'ALTER TABLE [' + OBJECT_NAME(t.object_id) + ']
ADD my_timestamp TIMESTAMP;'
FROM sys.tables t
WHERE NOT EXISTS
(
SELECT 1
FROM sys.columns
WHERE system_type_id =
(
SELECT system_type_id
FROM sys.types
WHERE name = 'timestamp'
)
AND object_id = t.object_id
)
AND t.type = 'U'
ORDER BY 1
-- from: http://wvmitchell.blogspot.de/2011/06/sql-timestamp-and-access.html
```
1. Select whole result and copy/paste and execute into another new query windows of SSMS
1. Adjust constraint for htc_person.email according to [[Access-Findings]].

### Access

(Re-)link to tables and queries (really necessary?) in frontends

    * Either by manually using the Linked Table Manager / Import features (and potentially removing the dbo_ prefix of every linked table; see VBA script CDDB_ChopTableName for automatic renaming). Prior to this set up a ODBC File datasource to point to the MSSQL DB instance (by using a file-based DSN as opposed to a User or System based DSN), no additional ODBC config is required when copying the MDB frontend. Because Access automatically converts file-based DSNs into DSN-less connections.
	* Or by Invoking the VBA script RelinkAllTables (uses DSN-less ODBC conncetion, which is encoded in VBA)