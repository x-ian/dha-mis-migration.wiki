[[Access-to-SQL-Server-via-SSMA]]

[[CSV-Dump-Comparison]]

[[Access-Findings]]

[[Access-Frontend-Findings]]

[[Bigger-Topics]]

### SQL Server installation

* Install SqlExpress & SQL Server Management Studio
* Install Service Pack 2 for SQL Server
* Install SSMA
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

### Resources

* [[https://msdn.microsoft.com/en-us/library/hh313060(v=sql.110).aspx]]
* [[https://blogs.msdn.microsoft.com/ssma/2011/03/06/access-to-sql-server-migration-handling-schema-migration-issues/]]
* [[https://msdn.microsoft.com/en-us/library/bb188204(SQL.90).aspx]]
* [[https://dev.mysql.com/doc/workbench/en/wb-migration-database-access.html]]
* [[http://www.fmsinc.com/microsoftaccess/sqlserverupsizing/how/index.htm]]
* [[https://developer.microsoft.com/en-us/microsoft-edge/tools/vms/]]
* [[https://sites.google.com/site/easylinuxtipsproject/oldgrub]]
