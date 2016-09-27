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
1. Change index definition for supply_item.CMS_code to allow duplicates. Better solution needed?
1. ```
DoCmd.RunSQL "delete from psm_relocate where id in (2211, 14606, 33485, 28843, 12624, 2658, 5389, 24425, 12206, 922, 750, 754, 1576, 2097, 12623, 2796, 12266, 1596, 12716, 22310, 409, 2096, 743, 892, 17526, 2661, 22283, 12267, 12286, 15423, 2704, 6854, 1597, 17353, 17103, 5388, 12489, 22272, 22288, 22290, 24424, 24435, 24460, 12197, 12195, 12200, 12205, 22835, 14398, 2971, 7657, 27166, 7658, 21832, 6281, 14317, 26874, 29780, 5418, 28820, 28821, 26873, 33476, 24442, 3987, 27010, 27015, 19154, 15806, 26981, 26868, 19165, 19386, 32771, 12210, 28344, 12213, 6789, 16413, 16411, 16412, 12620, 31352, 29909, 33030, 21419, 32155);"
```
1. Change validation rules for start and end time in art_clinic_obs and htc_site_obs according to [[Access-Findings]]
1. Change validation rule for email in htc_person temporarily to 'Is Null Or Is Not Null' just for migration purpose

### SSMA

1. Start migration wizard
1. Select all tables from Access DB except MSys... and deselect queries
1. Select queries: map_regimen_stock_data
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
1. Manually create view art_person_deduplicate according to [[Access-Findings]]
1. Manually create view hdepartment_name according to [[Access-Findings]]
1. Manually create view supply_item_label according to [[Access-Findings]]

### Access

(Re-)link to tables and queries (really necessary?) in frontends

    * Either by manually using the Linked Table Manager / Import features (and potentially removing the dbo_ prefix of every linked table; see VBA script CDDB_ChopTableName for automatic renaming). Prior to this set up a ODBC File datasource to point to the MSSQL DB instance (by using a file-based DSN as opposed to a User or System based DSN), no additional ODBC config is required when copying the MDB frontend. Because Access automatically converts file-based DSNs into DSN-less connections.
	* Or by Invoking the VBA script RelinkAllTables (uses DSN-less ODBC conncetion, which is encoded in VBA)