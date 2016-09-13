Welcome to the dha-mis-migration wiki!

# SQL Server installation

* Install SqlExpress & SQL Server Management Studio
* Install Service Pack 2 for SQL Server
* Install SSMA
* Run Windows Update
* Activate TCP/IP protocol via Config Manager
* Add new user, e.g. root/root and add it to the database security
* Verify that under Server properties SQL Server and Win Auth mode are both activated
  * sqlcmd
  * use HIVData
  * go
  * exec sp_addrolemember 'db_owner', 'root'
  * go

# MySQL Workbench Migration

1. Access 2007
1. Import external data
1. Grant access to MSysRelationship
1. Show hidden and system objects in navigation pane
1. Save as 2007 (accdb)
1. ODBC User DSN, no system database
1. MySQL Workbench migration

Outcome:
* No views
* Table migration without warnings, errors (!!!!)

# SQL Server

## Generate SSMATimestamp rowversion columns

```sql
SELECT
'ALTER TABLE [' + OBJECT_NAME(t.object_id) + ']
ADD my_timestamp TIMESTAMP'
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
```

from: http://wvmitchell.blogspot.de/2011/06/sql-timestamp-and-access.html

# Access

* shift-double click to open DB in design mode

## Remove Access Security

1. Create empty DB
1. Import external data (tables & queries) from another DB


# Resources

* https://msdn.microsoft.com/en-us/library/bb188204(SQL.90).aspx
* https://dev.mysql.com/doc/workbench/en/wb-migration-database-access.html
* http://www.fmsinc.com/microsoftaccess/sqlserverupsizing/how/index.htm
* https://developer.microsoft.com/en-us/microsoft-edge/tools/vms/
* https://sites.google.com/site/easylinuxtipsproject/oldgrub

