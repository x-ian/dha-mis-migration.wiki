## Software

### MSSQL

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

### MS Access 2016 & MS Access 2016 Runtime

MS Access 2016 used for development. 2016 runtime environment should work. On Full Access 2016 installation create shortcut to "C:\Program Files\Microsoft Office\root\Office16\MSACCESS.EXE" /runtime and then drag and drop an ACCDB file to this shortcut to simulate the runtime environment. Note that the runtime environment behaves differently in case of unhandeld runtime errors. Instead of showing the End, Debug, Cancel dialog it exits the whole application.
"Execution of this application has stopped due an runtime error . The application can't contniue and will be shut down."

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

### ODBC Driver

MS ODBC Driver 11 for SQL Server for integration between Access and MSSQSL needed.

### Win 7

Windows 7 License: According to most sources besides the notifications there is no other negative impact of using a non-genuine Windows version. Nevertheless the Access Runtime doesn't install one these machines (tested with 2). Maybe the Access runtime is also seen as a Windows Optional component / update, which also isn't properly working with a non-licensed version.

### Technical Migration 

### Version control

[[http://stackoverflow.com/questions/187506/how-do-you-use-version-control-with-access-development]]

### Performance

Potentially moving 'heavy queries' from Frontends to MSSQL views. But custom VBA code isn't supported in MSSQL. So if the logic can not be rewritten in T-SQL, then the query can't be migrated to MSSQL. ([[https://technet.microsoft.com/en-us/library/bb188204(v=sql.90).aspx]])

Bound vs. Unbound Access apps

Differentiate between backend calls and frontend/report processing time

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

#### Single-user test with long running queries/reports

#### Multi-user test with many concurrent edits

### Security / Auditing

#### Use Windows Authentication

#### Use MSSQL users

#### Custom coding for user login

### Going Live approach

### Change in DHA development process

Create new table
- Columns
- Constraints
- Index

Define view

### Final backend migration steps

import mdb in accdb
DoCmd.RunSQL "UPDATE art_person SET [Qualification]=888 WHERE [Qualification] IS NULL;"
DoCmd.RunSQL "UPDATE psm_dist_item SET [units_adjust]=0 WHERE [units_adjust] IS NULL;"
DoCmd.RunSQL "UPDATE psm_dist_item SET [consum_min]=0 WHERE [consum_min] IS NULL;"
DoCmd.RunSQL "UPDATE htc_person_obs SET [correct_pt_result]=6 WHERE [correct_pt_result] IS NULL;"
change supply_item.CMS_code to indexed = Yes (Duplicates OK)
change validation rule for htc_person to "Is Null Or Is Not Null"
art_clinic_obs.end_time
Between #8:30:00 AM# And #11:30:00 PM# Or Is Null
htc_site_obs.start_time
Between #6:30:00 AM# And #6:00:00 PM# Or Is Null
htc_site_obs.end_time
Between #8:30:00 AM# And #11:30:00 PM# Or Is Null
remove cascading updates and deletes for references concept.concept_ID_parent to concept_1, htc_person.deduplicate_ID to htc_person_1, art_person.DeDuplicate_ID to art_person_1
htc_prov.ID disable allow zero length
htc_person_obs.correct_pt_result add Or 9 to validation rule (as 1000+ such records exist)
psm_relocate set index uniq to non-unique, otherwise ~100 constraint violations, see XLS spreadsheet for details

SSMA
Ensure changed default project properties
Run migration wizard
Convert selected objects bring many messages, ensure that load converted objects has 0 messages

backup taken -after-SSMA

MSSMS
rename all timestamp field
SELECT
'EXEC sp_RENAME "' + OBJECT_NAME(t.object_id) + '.SSMA_TimeStamp", "access_timestamp", "COLUMN";'
FROM sys.tables t
WHERE EXISTS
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

Overwrite htc_person.email constraint to
[email] IS NULL OR ([email] LIKE '%_@_%_._%' AND [email] NOT LIKE '%[ ,;]%')

backup taken -after-manual-changes.bak

create field_properties table from SQL
import field_properties values from field_properties.txt

add map_user.ActiveDirectoryUser column with nvarchar(25)
import map_user.txt data
import map_user

backup taken -before-first-data-entry.bak

backup taken -170417
Migrated updated concept and concept_set via SSMA to both -live and -test on SQL Server
changed column name SSMA_TimeStamp to access_timestamp

added robmog (passwd robmog) as sys_admin user to MSSQL (!)