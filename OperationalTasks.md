## Runtime environment

### MS SQL Server 2014

* Install SqlExpress & SQL Server Management Studio
* Install Service Pack 2 for SQL Server
* Run Windows Update
* Activate TCP/IP protocol via Config Manager
* Verify that under Server properties SQL Server and Win Auth mode are both activated

MSSQL (Enterprise) without a license installs as a trial version. Full features for 180 days; afterwards most likely falls back to 'emergency mode'. Current MSSQL Enterprise version expires around end of June. Check how  many days remaining:
```sql
sp_configure 'show advanced options', 1;
RECONFIGURE
GO

sp_configure 'Agent XPs', 1;
RECONFIGURE
GO

DECLARE @RemainingTime INT
DECLARE @InstanceName SYSNAME
SELECT @InstanceName = CONVERT(SYSNAME, SERVERPROPERTY('InstanceName'))
EXEC @RemainingTime = xp_qv '2715127595', @InstanceName
SELECT @RemainingTime 'Remaining evaluation days:'

GO
```

MSSQL Editions and restrictions ([[https://docs.microsoft.com/en-us/sql/sql-server/editions-and-supported-features-for-sql-server-2016#Anchor_0]]). Express is mostly limited to 1 CPU socket or 4 cores, 1 GB RAM, and 10 GB database size (unclear if file size or aggregated data limit).


Enable sa account with remote access: [[http://superuser.com/questions/730994/default-sa-password-of-sql-server-automatically-installed-by-sharepoint-server-2]]

### Windows 

Office 2016 doesn't support Windows XP.

Windows 7 License: According to most sources besides the notifications there is no other negative impact of using a non-genuine Windows version. Nevertheless the Access Runtime doesn't install one these machines (tested with 2). Maybe the Access runtime is also seen as a Windows Optional component / update, which also isn't properly working with a non-licensed version.

### MS Access & MS Access Runtime environment

The runtime environment is a license-free executable-only Access setup. It allows to run the frontend (including re-linking to other databases), but has no Design and manual database navigation features. At least for data entry activities this is sufficient.

However the biggest difference between the Runtime version and the Full version is the error handling. The full Access installation simply stops the execution in case of unhandled errors (e.g. when no On Error Goto ... is set up) and displays a generic dialog with the options to debug or end the execution. But it will keep the database file open so that the user can either retry or continue with another area of the application. The runtime version however stops everything and even exits the whole application. Therefore it is necessary to catch at least the most important errors. A minimal implementation of such error handling is added to the data entry frontend (e.g. form_art_clinic_obs_v8). Here a 'conditional error handler' is configured which on is active when the application run on a Access runtime environment. In case of a Full Access version is behaves as before.

The Runtime environment can be simulated by creating a dedicated shortcut (e.g. MS Access 2016 Runtime Simulation) with this target: "C:\Program Files\Microsoft Office\root\Office16\MSACCESS.EXE" /runtime (applicable for 32 Bit version). Afterwards .accdb files can be drag-and-dropped to this to open them from a machine with full Access installation.

### ODBC Driver

"MS ODBC Driver 11 for SQL Server" for integration between Access and MSSQSL needed. 32 and 64 Bit version exists. More recently the version 13 was published but no extensive testing happened. The required ODBC driver is hardcoded in the RelinkTables VBA module and needs to change whenever the ODBC Driver is changed too.

ODBC Drivers can be configured in multiple ways through the Windows Control Panel applet 'ODBC Sources'. All of these ways use a datasource name (DSN) to set it up. A DSN can either be machine-wide, specific to a user, be taken from a file (.dsn), or hard-coded in VBA code while establishing the linked table (used for DHA-MIS). Machine- and Use-rspecific setups depend on outside/additional configurations, so they were not used. But a File-based DSN can be handy for development/testing purpose, e.g. to quickly establish a new linked table through the Linked Table Manager. The easiest way to set up this file-based DSN is via the ODBC Control panel.

### Active Directory

## Operational Tasks

### Debugging/profiling/tracing

#### Tools for speed evaluation

* ODBC logging for ODBC connection on local frontend system
* MSSQL Server Profiler (e.g. accessible via SSMS menu Tools). Can also be used to dig closer to the source of a generic ODBC fail error message from within Access. If the problematic statement is found in the log, it can be copy/pasted into a query windows, executed and then (hopefully) receive better diagnostic information. (https://docs.microsoft.com/en-us/sql/tools/sql-server-profiler/start-sql-server-profiler, https://msdn.microsoft.com/en-us/library/ff650699.aspx)
* MSSQL Activity Monitor for a database engine (accessible via SSMS context menu on database engine, Recent expensive queries)
* MSSQL Index analyse [[http://blog.sqlauthority.com/2011/01/03/sql-server-2008-missing-index-script-download/]] [[https://technet.microsoft.com/en-us/library/jj128029.aspx]] [[https://www.mssqltips.com/sqlservertutorial/256/discovering-unused-indexes/]]
* Automated execution of Access query execution of as many param-less queries as possible (where possible replace parameters of queries with hardcoded test values)
* Profile Access Frontend runtime with self-written VBA code (via profiler/* modules)
* External MSSQL profiler SqlExpress (https://expressprofiler.codeplex.com/)

#### SQL Server Profiler 

Traces every interaction with MSSQL, e.g. also all ODBC calls from Access. Access uses a variety of different access approaches, so it might not always be obvious how a request from Access is mapped to SQL. Either through parameterized queries, direct SQL statements or stored procedures (e.g. for paging). The duration of each interaction is included in the trace, so 

#### SMSS Activity Monitor


#### ODBC Tracing

* Via ODBC Control Panel Applet
* Requires restart of Access?

#### Windows Performance Monitor

Useful Stats:

* CPU usage
* Network Interface bandwidth
* Network Interface bytes/sec send
* Network Interface bytes/sec receive

### Backup & Restore

Manual backup

Automated backup
BACKUP DATABASE [HIVData-test] TO  DISK = N'd:\MSSQLBackup\HIVData-test.bak' 
WITH NOFORMAT, INIT,  NAME = N'HIVData-test Backup', SKIP, NOREWIND, NOUNLOAD,  STATS = 10

DECLARE @BackupFileName varchar(100)
SET @BackupFileName = 'e:\art_db_bkp\MSSQL-HIVData-Backups\HIVData-live_' + REPLACE(REPLACE(REPLACE(CONVERT(varchar,GETDATE(), 20),'-',''),':',''),' ','') + '.BAK'
BACKUP DATABASE [HIVData-live] TO DISK=@BackupFileName
WITH NOFORMAT, INIT, COMPRESSION,  NAME = N'HIVData-live Backup', SKIP, NOREWIND, NOUNLOAD,  STATS = 10

(requires proper permissions for MSSQL Service, so far simply added full access for Everyone)

Starting SQL Server Agent 
Create Job with above Step
Schedule e.g. every 4 hours

SQL Server Agent needs to run automatically at startup. If not, then check http://stackoverflow.com/questions/25619950/sql-server-agent-not-starting-automatically-on-server-reboot, https://social.msdn.microsoft.com/Forums/sqlserver/en-US/ae60b5c0-a5fe-4b03-920e-e43518ccd6d5/sqlserver-not-starting-automatically-on-system-reboot?forum=sqldatabaseengine

### User admin

### Deployment/releasing

### Version control

Potential solution: [[http://stackoverflow.com/questions/187506/how-do-you-use-version-control-with-access-development]]

### Offline deployment
