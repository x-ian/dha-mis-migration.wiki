Welcome to the dha-mis-migration wiki!

# Remove Access Security

1. Create empty DB
1. Import external data (tables & queries) from another DB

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

# Stuff

* shift-double click to open DB in design mode

# Resources

* https://dev.mysql.com/doc/workbench/en/wb-migration-database-access.html
* http://www.fmsinc.com/microsoftaccess/sqlserverupsizing/how/index.htm
* https://developer.microsoft.com/en-us/microsoft-edge/tools/vms/
* https://sites.google.com/site/easylinuxtipsproject/oldgrub

