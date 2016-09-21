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

### SSMA

1. Start migration wizard
1. Select all tables from Access DB except MSys... and deselect queries
1. Let SSMA create a new SQL Server DB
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
