[[Access-to-SQL-Server-via-SSMA]]

[[CSV-Dump-Comparison]]

[[Access-Findings]]

[[Access-Frontend-Findings]]

[[Bigger-Topics]]

### SQL Server installation

* Install SqlExpress & SQL Server Management Studio
* Install Service Pack 2 for SQL Server
* Install SSMA (might require Access 2010 Database Runtime Engine http://www.explosiveinsight.com/Home/tabid/118/entryid/54/SQL-Server-Migration-Assistant-for-Access-nightmare.aspx, http://stackoverflow.com/questions/31207427/converting-access-database-to-mssql-database-using-microsoft-sql-server-migratio)
* Run Windows Update
* Activate TCP/IP protocol via Config Manager
* Verify that under Server properties SQL Server and Win Auth mode are both activated

For CSV TableDef & Data Dumps:

1. Install NodeJS
1. Install additional modules from command prompt
```
npm install --save tedious
npm install --save moment
npm install --save fs
npm install --save async
```

Enable sa account with remote access:

    * [[http://superuser.com/questions/730994/default-sa-password-of-sql-server-automatically-installed-by-sharepoint-server-2]]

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

### Stuff

* Upsizing wizard within Access only seems to know about older-ish SQL Server version. At least Access 2007 doesn't want to connect to SQL Server 2014 and according to some resource it only works with SQL Server 2005.
* shift-double click to open DB in design mode
* Access QueryDefinition Types (128 unions, 0 selects, 16 crosstabs, 64 appends, 32 Deletes, 80 Make Tables, 48 Updates)


optimization links
https://msdn.microsoft.com/en-us/library/bb188204(v=sql.90).aspx

- access uses the first alphabetical nonclutered index if no clustered index is available on mssql
- Using Pass-Through Queries to Optimize Bulk Updates
When you perform bulk updates to linked data by executing Office Access queries, the rows are modified one at a time. The Office Access database engine executes a separate statement for each row being affected, instead of using more efficient set-based operations that affect many rows at once.

http://download.microsoft.com/download/3/3/A/33A52E96-4EF2-4E10-B0BE-A90E149A5536/Migration_to_Microsoft_SQL_Server_2014_Using_SSMA.pdf

https://msdn.microsoft.com/en-us/library/dd942824(v=office.12).aspx#odc_ac2007_ta_PerformanceTipsToSpeedUpYourAccessDB_LinkedDatabasesAndLinkedTables

local caching

pseudo index in access for linked tables
    * apparently just to indicate access which 'identify' column to use on linked tables. otherwise they are only readonly. 
    * apparently no speed impact
    * should be always a clustered index (the PK in SQL Server), but could be another one if not available (no PK) or not exposed through the ODBC driver (as with oracle): unexpected auto choose of pseudo index
http://support.microsoft.com/default.aspx?scid=KB;EN-US;207745

no bulk update queries from access


### Resources

* [[https://msdn.microsoft.com/en-us/library/hh313060(v=sql.110).aspx]]
* [[https://blogs.msdn.microsoft.com/ssma/2011/03/06/access-to-sql-server-migration-handling-schema-migration-issues/]]
* [[https://msdn.microsoft.com/en-us/library/bb188204(SQL.90).aspx]]
* [[https://dev.mysql.com/doc/workbench/en/wb-migration-database-access.html]]
* [[http://www.fmsinc.com/microsoftaccess/sqlserverupsizing/how/index.htm]]
* [[https://developer.microsoft.com/en-us/microsoft-edge/tools/vms/]]
* [[https://sites.google.com/site/easylinuxtipsproject/oldgrub]]
