### Licenses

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

MS Access 2016 used for development. 2016 runtime environment should work.

MS ODBC Driver 11 for SQL Server for integration between Access and MSSQSL needed.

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