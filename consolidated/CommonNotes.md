
### Queries

Access SQL is a superset of MSSQL in terms of available expressions and function calls. Furthermore also comparable functionality is sometimes/often(?) expressed in different ways (e.g. use of wildcards, Iif statement, Access string concatenation is done with &, in MSSQL with + or the CONCAT function). So Access needs to parse and potentially convert its query statements before handing over to MSSQL. For cases where Access doesn't know how to convert, the whole processing is done in the frontend. If subset of a dataset is required by the frontend and it can't properly 'ask' MSSQL to pre-filter it, then the whole dataset is pulled by the frontend and the filtering is done client-side. For big datasets this introduces a potentially big penalty on execution time. This is one of the major reasons why (maybe against common sense/wisdom), an Access-only environment with an Access backend DB is faster than with a dedicated MSSQL backend: The Access backend/optimizer has more chances to reduce the amount of data transferred from backend to frontend because it stays in its own environment.

Unfortunately it is difficult (impossible?) to automatically detect if the query processing is done in the Access frontend or the MSSQL backend. Among the known limitations where Access is not outsourcing the work are the following situations ()[[https://technet.microsoft.com/en-us/library/bb188204(v=sql.90).aspx]]):

* Outer joins
* Group by
* Date functions
* String concatenation
* Aggregate expressions like count()
* Nested named queries where one Access query refers to the result of another Access query
* Passing row values to VBA functions
* Queries that use Office Access–specific SQL syntax, such as PIVOT...TRANSFORM

In other words: Don't use query constructs that cause processing to be done by Access on the local computer. The following query operations force the Jet database engine to perform local data processing:

* Join operations between table that are linked to different data source (I.e. a join between a SQL table and a linked Access table)
* Join operations based on query that uses the DISTINCT keyword, or a query that contains a GROUP BY clause.
* Outer joins that contain syntax that is not directly supported by the remote database server.
* The LIKE operator used with Text or Memo fields
* Multi-level grouping and totaling operations
* GROUP BY clauses that are based on a query with the DISTINCT keyword, or the GROUP BY clause.
* Crosstab queries that have more than one aggregate, or that have field, row, or column headings that contain aggregates, or that have an ORDER by clause
* User-defined functions, or functions that are not supported by the remote server
* Complex combinations of INNER JOIN, LEFT JOIN, or RIGHT JOIN operations in nested queries.

In some cases 'SQL passthrough queries' can be helpful. They completely bypass the Access parser and execution engine and are directly invoked on MSSQL. In most cases this should provide the highest performance as it is bypassing some layers within the Access stack. But often it requires changes in the query to be MSSQL-compliant (e.g. date calculations). Passthrough queries can not be defined through the Query Designer, they only work with the SQL view. Results of passthrough queries are readonly. Plus passthrough queries don't support input parameters from Access through the UI; they would need to be coded in VBA and then programmatically invoked. Additionally every passthrough query is configured with its own ODBC datasource. When using filebased DSNs or DSN-less connections and a change is required, every passthrough query also needs to be updated (just like with Linked Tables). However the Linked Table manager doesn't include queries, therefore custom VBA code to change these settings is required. Passthrough queries seem to be particular helpful when invoking mass updates via INSERT/UPDATE statements.

Creating views on MSSQL can be another approach. With this the server-side processing can be enforced to reduce the number of recordset processed by client-side Access. However views on MSSQL can not be parametrised and therefore can also not provide performance improvements in every case. Views will appear as normal linked tables in Access and can also only provide the starting point with simple/simpler calculations. However if access to frontend-local tables is required, views can't be used either. Lastly the setup and administration is higher (compared to the current Access-only approach) and views tend to be more 'heavyweight' in terms of setup effort.

So it seems that the best approach is to try and identify the most problematic queries first, e.g. the ones that are called most often, the ones that take most time and/or where the speed of the frontend is most crucial. From there a rewrite of the query/queries to make sure the most 'time expensive' operations to break down a bigger query into  subqueries to help filtering the majority of recordsets in MSSQL. Afterwards have other queries doing the Access-specific things with the already limited dataset. 

Debug with ODBC SQL logging (via sqlout.log)
[[https://msdn.microsoft.com/en-us/library/bb177636(v=office.12).aspx]]
[[http://blog.dafran.ca/post/2011/09/20/MSAccess-(2003)-SQL-Trace-(TraceSQLMode).aspx]]

### Lookup Columns

In Access Lookup columns with its RowSource setting serve these multiple purposes from below and blurry the line between client (UI) and server (backend) with convenient features:

1. Define foreign key relationship optionally define a constraint to ensure only valid foreign keys are used, e.g. map District ID to District name
1. Define a 'filtered' foreign key relationship with a WHERE clause, e.g. only allow relationship to certain parent concepts
1. Define the UI elements/component to be used for edit, e.g. a Combobox
1. Define a static set of possible values
1. Define formatting and behavior of the UI element, e.g. size of dropdown box and restriction to values of underlying query
1. 'Derived forms' inherit/copy these settings as defaults to set up standard UI elements

Lookup column rowsource properties can be defined in different flavours' (TODO: describe what the SSMA is doing in each case, if at all)

* Lookup columns referring to pre-defined Access (Select) queries
* Lookup columns using SQL SELECT statements (in Access SQL dialect)
* Lookup columns with static set of possible values (e.g. 'N', 'Y', '')

Current usage of Lookup columns:

* 109 Lookup columns
* 17 Lookups make use of 5 predefined select queries
* 18 have static mappings like 0 for N, 1 for Y, 9 for blank
    * 5 'categories' of mappings, could be worthwhile to also refer to an externalised definition to avoid future copy&paste and increase consistency (e.g. always representing 0 with N instead of No in one case)
* 74 have direct SQL SELECT statements
    * ~30 queries across 6 categories are exact clones, for maintenance & consistency already candidates to be externalised/unified in dedicated queries/views
    * ~13 overall 'categories' of mappings (assuming minor differences can be unified), worthwhile to try and unify the ones with minor differences
	
(Notes to myself: The Lookup definition can be summarized and partially analysed by custom CSV dump of Access table definitions and some scripting: tr '|' '\n' < TableCreateDefinition.csv | grep Lookup | sort)

### Updateable views

With MSSQL tables Access looses the implicit feature of having RowSource Lookup Column (semi-) automatically populate the generic datasheet with 'proper names' for relations with foreign keys (instead of displaying the IDs).

Through updateable views there might be a way to gain back some/most of this convenience: View and Edit with RowSource Lookup columns appear to be possible; Create and Delete most likely not. However when then editing a row make sure that only columns from one underlying table of the view is changed. Another problem is that the RowSource property of a LinkedTable disappears, when relinking/updating the links. So these RowSource properties would need to be redefined as well. Maybe there is a clever way to automate this setup. 

Setup:

1. A materialised view in MSSQL (https://msdn.microsoft.com/en-us/library/ms180800.aspx) with linking the Lookup values together
1. Linking this view as a linked table into Access
1. Define the identifying column for the 'base table'
1. Configure RowSource properties for every column accordingly

An alternative approach could be to create a 'continuation form' for every relevant linked table where a RowSource Lookup feature could be helpful.

### Query sorting

The order of records within the queries seem to differ at time. In the SQL standard an ORDER BY can not be provided during view creation. MSSQL offers a workaround, but even with Access queries using linked tables appear to have (minor) differences in the sorting. Current assumption is that this doesn't matter too much.

### Creation of AutoNumber IDs

Within Access AutoNumber IDs are already generated when a new record is about to be created. In Forms and also datasheet tablegrid views these numbers already show up as soon as the data entry is ready to enter data for the new record. With MSSQL IDs are only assigned once the data is saved (via ODBC). 

Todo: Check all place with AddNew code. 

### ODBC call failed (error 3146): 

Maybe old version of jet engine? https://support.microsoft.com/en-us/kb/303257. But seems that even with Access 2007 this error persists.


### Validation messages are not user friendly

Often/always? quite cryptic and generic messages are displayed from the ODBC connection, e.g. when a constraint violation occurred on MSSQL.

Possible custom error handler
```
Sub Update_Temp()
On Error GoTo ErrorTrap
    ' Execute connect code at this point
Exit_errortrap:
    Exit Sub
ErrorTrap:
    Dim myerror As Error
    For Each myerror In DBEngine.Errors
        With myerror
            If .Number <> 3146 Then
                MsgBox .Description
            End If
        End With
    Next
    Resume Exit_errortrap

End Sub
````


### Datatypes Float vs. Real vs. Decimal/numeric

In general prefer Decimal whenever less precision than 38 digits is needed [[http://stackoverflow.com/questions/1056323/difference-between-numeric-float-and-decimal-in-sql-server]].

When comparing data through the Access frontend technology with a direct MSSQL connection (through its internal TDS protocol from a nodejs Javascript client), different representations of numbers occurred. In particular the MSSQL type float tends to return slightly different raw numbers. However when comparing the output of the Access frontend linked to the Access backend and an Access frontend linked to the MSSQL database, both Access frontends behave the same. Therefore no action points arise from this, just documented for reference.

Float representation of 0:

* rounding differences in table obs
* -0.00 instead of 0.00
* -many 'close-to-0' floats like 1.0e-03 (0.001)

Datatype Currency:

* used 3x in pop_map and pop_sex_district
* will be converted to MSSQL datatype Money

### Time-only date fields

Access can use “time-only datetime fields” where the date part is hidden with an Input mask. Still Access stores a full timestamp including the date part, but defaults the date fraction automatically to '12/30/1899' (default minimum date value in Access?). Validation Rules in Access for these fields do not need to specify this 'default' date fraction and the automatic migration also works, but constraints within MSSQL need to explicitly include this date. Like: (([start_time]>='12/30/1899 6:30:0' AND [start_time]<='12/30/1899 18:0:0' OR [start_time] IS NULL))
Time-only fields are only actively used in table art_clinic_obs for the fields start_time and end_time and defined for table htc_site_obs which doesn't have any records.

### Misc

### SSMA_TimeStamp

Due to different locking and concurrency behaviour, some tables (depending on the used columns) need an additional readonly column as a 'rowversion'. This is used by Access to detect and potentially cancel concurrent edits.

* Relevant for Access Frontends for concurrency as for some columns it can't detect whether its local dataset is still the most recent one on the server; apparently Access automatically detects such a column in linked tables and includes it in its UPDATE and DELETE statements.
* Useful to add a TimeStamp column as a default to every MSSQL table.
* MS recommends to switch to datatype rowversion, but the SSMS doesn't support it. Appears as if rowversion and timestamp are fully synonymic.
* Should not/never be updated manually, e.g. via INSERT/UPDATE statements or (partial) data imports.
* [[http://stackoverflow.com/a/12943961]]
* [[https://support.office.com/en-us/article/Move-Access-data-to-a-SQL-Server-database-by-using-the-Upsizing-Wizard-5d74c0df-c8cd-4867-8d07-e6e759d72924?CorrelationId=6463e63a-3477-4526-8b62-5ae4f6c4b788&ui=en-US&rs=en-US&ad=US&ocmsassetID=HA010275537]]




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
