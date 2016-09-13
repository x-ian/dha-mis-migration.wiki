[[Access-to-SQL-Server-via-SSMA]]

[[CSV-Dump-Comparison]]


### Remove Access Security

1. Create empty DB
1. Import external data (tables & queries) from another DB

### SQL Server installation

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

### MySQL Workbench Migration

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

### Remove Access Security

1. Create empty DB
1. Import external data (tables & queries) from another DB

### Stuff

* shift-double click to open DB in design mode

### Resources

* https://msdn.microsoft.com/en-us/library/bb188204(SQL.90).aspx
* https://dev.mysql.com/doc/workbench/en/wb-migration-database-access.html
* http://www.fmsinc.com/microsoftaccess/sqlserverupsizing/how/index.htm
* https://developer.microsoft.com/en-us/microsoft-edge/tools/vms/
* https://sites.google.com/site/easylinuxtipsproject/oldgrub

