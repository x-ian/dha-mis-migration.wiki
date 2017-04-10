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