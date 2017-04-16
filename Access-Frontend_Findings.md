## Common


### ODBC Timeouts

### ODBC File-based DSN (datasource name)

file with ending .dsn

[ODBC]
DRIVER=ODBC Driver 11 for SQL Server
DATABASE=HIVData3
WSID=IE11WIN7
APP=Microsoft® Windows® Operating System
Trusted_Connection=Yes
SERVER=IE11WIN7\SQLEXPRESS


### Field properties

Esp Caption, Format, Lookup Columns

First save field properties from DE, then from analyse in ODBC linked table field_properties. Then link in migrated frontends to it and reapply these properties.


```sql
USE [HIVData3]
GO

/****** Object:  Table [dbo].[field_properties]    Script Date: 4/7/2017 8:55:59 AM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE TABLE [dbo].[field_properties](
	[ID] [int] IDENTITY(1,1) NOT NULL,
	[Table] [nvarchar](255) NULL,
	[Field] [nvarchar](255) NULL,
	[Caption] [nvarchar](255) NULL,
	[DecimalPlace] [nvarchar](255) NULL,
	[Format] [nvarchar](255) NULL,
	[IMESentenceMode] [nvarchar](255) NULL,
	[ShowDatePicker] [nvarchar](255) NULL,
	[TextAlign] [nvarchar](255) NULL,
	[TextFormat] [nvarchar](255) NULL,
	[DisplayControl] [nvarchar](255) NULL,
	[RowSourceType] [nvarchar](255) NULL,
	[RowSource] [nvarchar](max) NULL,
	[BoundColumn] [nvarchar](255) NULL,
	[ColumnCount] [nvarchar](255) NULL,
	[ColumnHeads] [nvarchar](255) NULL,
	[ColumnWidths] [nvarchar](255) NULL,
	[ListRows] [nvarchar](255) NULL,
	[ListWidth] [nvarchar](255) NULL,
	[LimitToList] [nvarchar](255) NULL,
	[AllowMultipleValues] [nvarchar](255) NULL,
	[AllowValueListEdits] [nvarchar](255) NULL,
	[ListItemEditForm] [nvarchar](255) NULL,
	[ShowOnlyRowSource] [nvarchar](255) NULL,
 CONSTRAINT [PK_field_properties] PRIMARY KEY CLUSTERED 
(
	[ID] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]

GO

```

### Form controls Event handlers

Every (most?) controls on Forms can potentially have multiple Eventhandlers (like OnClick or OnUpdate). These Eventhandlers are labeled after the name of the control plus a postfix of the type of event (like btnDoSomething_OnClick).

Typically these handlers are automatically created when clicking in the Form Designer to the matching Control property. However after this event handler is generated in code, it is possible to remove the link/reference to this particular event handler from the Control properties. This will leave the code of event handler (including its name) intact, but removes the reference from the control to this handler. It won't be used anymore. It could be considered to be bad practice to do this, but nevertheless possible.

During the upgrade process of the old MDB frontend file to the new ACCDB format, all objects including controls and code were imported (a simple 'Save as' in the new file format didn't properly work). But this import of Access re-creates links between event handlers of controls and code whenever it finds a matching name (like btnDoSomething_OnClick) regardless of what the property of this control contained. Therefore during this upgrading previously deactivated event handlers were activated again.

The code in ExportAllControlEventHandlers loops through every control of every form and creates a file called controls.csv in the directory of the Access file. Doing this for old and migrated frontend allows a file diff to spot the differences.

#### DE

Within 3000 potential Event Handlers these differences were detected:
* htc_provider_obs,htc_prov_id,OnExit,
* htc_provider_obs,Correct_pt_result,OnDirty,[Event Procedure]
* art_drug_stocks_supply_item_v10,expiry_date_min,OnDirty,[Event Procedure]
* art_clinic_obs_v8,year_quarter_id,AfterUpdate,[Event Procedure]

#### Analyse

No differences detected among ~6300 potential event handlers.

### Backend DB selector

In Switchboard for Change Backend Button
Private Sub UpdateLinkedTables_Click()
    DoCmd.OpenForm "Switchboard Backend Selector"
End Sub

Copy/paste Form Switchboard Backend Selector from blueprint DB

Add to Switchboard:
1 Textfields DbUser, ServerName, DbInstance, DbTrustedConnection
1 Modify switchboard form load to
```
Private Sub Form_Load()

    ' leave app if no db access
    If Not databaseAccess() Then
        MsgBox "No Database access." & vbCrLf & "Either wrong user credentials or Database Server not available)." & vbCrLf & "username, server" & vbCrLf & "Exiting now."
        Application.Quit
    End If

	' ... do your stuff 
	
    Call updateConnectionDetails
    Me.DbUser.value = CurrentUser()
    Me.ServerName.value = CurrentServer()
    Me.DbInstance.value = CurrentDbInstance()
    Me.DbTrustedConnection = CurrentDbTrustedConnection()
End Sub
```
1 Modify Switchboard to
```sql
Private Sub UpdateLinkedTables_Click()
    'RunCommand acCmdLinkedTableManager
    DoCmd.OpenForm "Switchboard Backend Selector"
    Call updateConnectionDetails
    Me.DbUser.value = CurrentUser()
    Me.ServerName.value = CurrentServer()
    Me.DbInstance.value = CurrentDbInstance()
    Me.DbTrustedConnection = CurrentDbTrustedConnection()
End Sub
```

Create SQL passthrough query current_user
```sql
SELECT system_user;
```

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

### Query sorting

The order of records within the queries seem to differ at time. In the SQL standard an ORDER BY can not be provided during view creation. MSSQL offers a workaround, but even with Access queries using linked tables appear to have (minor) differences in the sorting. Current assumption is that this doesn't matter too much.

### Creation of AutoNumber IDs

Within Access AutoNumber IDs are already generated when a new record is about to be created. In Forms and also datasheet tablegrid views these numbers already show up as soon as the data entry is ready to enter data for the new record. With MSSQL IDs are only assigned once the data is saved (via ODBC). 

Todo: Check all place with AddNew code. 

### ODBC call failed (error 3146): 

Maybe old version of jet engine? https://support.microsoft.com/en-us/kb/303257. But seems that even with Access 2007 this error persists.

### Newer Access versions

More recent Access versions might have a more optimised communication layer between Access Frontends and MSSQL backend tables. It might be that more queries can be parsed and offloaded to the server. Worthwhile to explore.

## Admin Frontend

22 Forms
1800 lines of VBA code

### concept_set and concept creation

Unsure at the same time a new concept_set with new concepts can be created. If yes, it might fail because of different ID generation.

## DE Frontend

6 Local tables (excluding linked tables of backend)
~71 queries (35 without params, 36 with)
21 Forms
4 Reports
2 Macros
~2000 lines of code (use VBA script ExportAllCode to dump every VBA script into external files and run a 'wc -l' on them; Alternatively: http://allenbrowne.com/vba-CountLines.html)

### Comparing results of queries dumps

For Select, union, crosstab without parameters and selected queries where the parameters could be replaced with hardcoded values. Appears to be ok, differences in art_drug_stock_tmptbl_formdata, chksum_obs_set_left, chksum_obs_set_left_right, chksum_obs_set_right, obs_set_tmptbl_frmdata occur, but they seem to be related due to change (AutoNumber) values. A (maybe incomplete) manual check didn't reveal differences with significance.

In total 75 MB CSV data of query results were compared.

### Opening index MDB (index) file for fast seek

Adding unregistered HTC counsellor with ID 4444 (which form?)

DBEngine(0).OpenDatabase(DbPath) - OpenDatabase with LinkedTables leads to runtime error 3024; once in Form_htc_provider_obs and twice in Form_obs_set. Instead of directly open the MDB files to use their index (which doesn't work with Linked Tables), it should be possible to rewrite this to directly use the proper queries.

Some sources recommend the use of .LastModified right after the record was saved to bookmark and retrieve the ID of the newly created record. There is a small chance for a race condition / concurrency conflict, so instead of using this, a new query is invoked to lookup the ID of this new record.

Import from github project / access / de-frontend / Form...

### Page 3 (Inventory count) is empty for new form entry

For existing forms the data for page 3 is loaded together with the historical data, for new forms the page is empty. This is due to the different approach with AutoNumber fields. New numbers in Access are already created when opening a new record, while in MSSQL the number is calculated during the insert activity on the server. Therefore the newly assigned ID is only available after the insert was completed. 

But for the page 3 the VBA code already pre-populates the temporary tables for drug stocks as soon as the Access backends provides an ID. With the MSSQL backend this ID is at this point in time not yet present and therefore leaving the temp drug stocks tables empty.

Adding this fetch to the event AfterInsert of the form art_clinic_obs_v8 makes the data available again:
```
Private Sub Form_AfterInsert()
    Drug_Stocks_Fetch
End Sub
```

### Invalid query art_clinic_obs_drug_set

Underlying table art_clinic_drug_set does not exist. To be removed?

### dbSeeChanges

You must use the dbSeeChanges option with OpenRecordset when accessing a SQL Server table that has an IDENTITY column. (e.g. in Sub Form_Load of Form_art_clinic_obs_v8).

Used 20 times in 5 'files' (Form_art_clinic_obs_v8.cls, Form_htc_provider_obs.cls, Form_obs_set.cls, Form_psm_ro_item_set.cls, PubFunctions.bas).

Change OpenRecordset method to include additional 'dbSeeChanges' option (use + if multiple options need to be specified, use ', , dbSeechanges' if no type is specified before the options like dbSeeChanges)

### Form_htc_provider_obs htc_prov_id_AfterUpdate

### Form_obs_dim_set.form_section_select_AfterUpdate

Comment requery line to avoid the weird runtime error 2485. Unclear if not invoking this requery has any other negative side effect.

### Database Documenter

Access Database Documenter generates 820 pages. During the process the following error messages pop up.

The MS Office Access database engine cannot find the input table or query 'art_clinic_drug_set_'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_clinic_obs_drug_set'. Continue?

## Analyse frontend

49 Local tables (excluding linked tables of backend)

* ~ 500 queries
    * 369 select
	    * 16 invalid, 233 with params, 120 without params
    * 6 Make Table
    * 7 Update
    * 13 Delete
    * 23 Append
    * 63 Crosstab
	    * 38 with params, 25 without params
    * 16 Union
	    * 11 with params, 5 without params
* 40 Forms
* 57 Reports
* 32 Macros
* ~4000 lines of VBA code

### dbSeeChanges

OpenRecordset used 18 times across 9 files (Form_psm_dist_round.cls, Form_psm_relo_item.cls, Form_psm_relo_transact.cls, Form_psm_relo_transact_item_review.cls, Form_psm_relocate.cls, Form_psm_relocate_relo.cls (???), Form_psm_ro_item_set.cls, Module1.bas, PubFunctions.bas).

Use MigrateCodeToMssql to change all (known) occurences

### Comparing results of queries dumps

Among 145 automatically tested queries there are 13 which produced different dumps. The severity is unclear and it could be that some queries (e.g. union) update data. If then these queries are run multiple during testing purpose it might change data in a different way.

Roughly 500 MB of CSV dumps are compared by this approach.

### Method called test for Twillio SMS tests

The SMS module contains a method called 'test'. Unsure about the scope and visibility within Access, but this seems to be invoked from other modules when these module use a local variable test (without explicitly defining it). This can cause test messages be sent through the SMS gateway. Better to rename (remove?) this test method.

Add reference to MS XML 6.0 (via Tools - References)

### Enable edits for ad-hoc deliveries

### psm_relocate_subform expiry_date_AfterUpdate

Event doesn't seem to fire on old Access-only backend (even though it is there). Yet on the migrated frontend the existing procedure seems to be invoked again. Most likely in the old frontend the event AfterUpdate was removed on the form, but the procedure remained in the code. And now during migrating from .MDB to .ACCDB Access automatically reactivated this event.

This procedure recalculates the expiry_date, but apparently wrong (at least for the migrated DB). So it replaces the old entered value with a new invalid value blocking further processing.

For now the event procedure is renamed to expiry_date_AfterUpdate_deactivated to clearly indicate that it isn't used.

```
Private Sub expiry_date_AfterUpdate()
 If Not IsNull(Me.expiry_date) Then
    Me.expiry_date = DateAdd("m", 1, DateValue("1/" & DatePart("m", Me.expiry_date) & "/20" & DatePart("d", Me.expiry_date))) - 1
 Else
    Me.expiry_date = Null
 End If
End Sub
```

### psm_relocate_subform auth_key

Control Source is set to =authkey([ID]); a function from Module PubFunctions. This takes a record ID and generates the auth token for the text message. With the new frontend, this ID is only available once the record has been saved. Therefore this field only is populated once the record is saved.


### Invalid queries

to be removed?:

* art_clinic_obs_outc_site_quart_new
* art_clinic_old
* art_regimens
* check_cd4
* concept_lev_rep_obs
* htc_site_agg
* map_regimen_supply_rule_frmdata
* psm_distribution_list_accpac
* psm_DL6_diff
* psm_DL6_diff_error
* psm_DL6_diff_error_sites
* psm_DL6_receive
* psm_relo_item_frmdata
* psm_relo_transact_frmdata
* psm_relo_transact_item_review
* psm_rule_supply_item_frmdata
* survival_set_data
* tb_data_year_quarter

### Performance Analyser

Run for long time (exact time unknown)

* ~15 recommendations to add indexes to various fields to improve performance for different queries; impact unclear because usage of both reported tables and queries unknown.
    * Table NMCP_DL27_export: Add index to '1109' to optimze query art_supervision_mainreport_tmptbl_team
    * Table art_clinic_obs: Add index to fields year_qurater_id, car_regno, visit_date, start_... for query mileage
    * art_supervision_mainreport_tmptbl: Add index to team for query art_supervision_mainreport_tmptbl
    * concept: Add index to concept_id_parent, concept_name for query concept_period_label_all
    * concept_ Add index to concept_ID_parent, sort_weight for query concept_sub_group_all
    * concept: Add index to field Retired for query chksum_qry_right
    * map_regimen_supply_rule: Add index to field default_rule for query art_drug_stock_consum_year_quarter
    * map_regimen_supply_rule: Add index to active for query psm_regimen_consum_growth
    * psm_DL_item: Add index to units_received for query psm_DL_chk_missing
    * psm_DL_sheet: add index to receive_date for query psm_DL_chk_missing
    * psm_relocate: Add index to field hdepartment_id_send, hdepartment_id_receive... for query psm_relocate_relo
    * psm_rule_dim_de_list_tbl: Add index to field data_element for query concept_period_label_filter
    * supply_item: Add index to field display_label for query psm_DL_export
* Many suggestions about additional relations between tables; impact unclear

### Database Documenter

Access Database Documenter generates roughly 3700 pages. During the process the following error messages pop up.

The microsoft office access database engine cannot find the input table or query 'chk_outc_site_quart'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_clinic_obs_outc_site_quart_new'. Continue?

the microsoft office access database engine cannot find the input table or query 'code_zone'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_clinic_old'. Continue?

the microsoft office access database engine cannot find the input table or query 'map_regimen_stock'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'art_regimens'. Continue?

The action query 'report_levels_app' cannot be used as a row source.
Unable to document Query 'concept_lev_rep_obs'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_rule_dim_de_list'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'map_regimen_supply_rule_firmdata'. Continue?

the microsoft office access database engine cannot find the input table or query 'supply_item_accpac'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_distribution_list_accpac'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_distribution_list_LD6_recs'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_diff'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_distribution_list_LD6_recs'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_diff_error'. Continue?

the microsoft office access database engine cannot find the input table or query 'psm_distribution_list_LD6_recs'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_diff_error_sites'. Continue?

the microsoft office access database engine cannot find the input table or query 'temp_DL6_qty'. make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_DL6_receive'. Continue?

The SQL statement could not be executed because it contains ambiguous outer joins. To enforce one of the joins to be performed first, create a separate query that performs the first join and then include that query in your SQL statement.
Unable to document Query 'psm_regim_consum_growth' Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_item_app'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_item_frmdata'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_transact_frmdata'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_relo_transact'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_relo_transact_item_review'. Continue?

The MS Office Access database engine cannot find the input table or query 'psm_rule_supply_item_'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'psm_rule_supply_item_frmdata'. Continue?

The MS Office Access database engine cannot find the input table or query 'survival_set_agegroup'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'survival_set_data'. Continue?

The MS Office Access database engine cannot find the input table or query 'temp_tb_'. Make sure it exists and that its name is spelled correctly.
Unable to document Query 'tb_data_year_quarter'. Continue?

### Queries

#### art_clinic_obs_odo

no longer required

change from 
```ORDER BY art_sched_set.team, [visit_date] + [start_time];```
to
```ORDER BY art_sched_set.team, [visit_date], [start_time];```

### GetLinkedDBName

No longer required as parking feature won't be used for regular logistics offline usage. Remove 'Non-Q' pathes in Form_psm_relo_transact.Form_Activate and Form_psm_relocate_relo.Form_Load and then Method GetLinkedDBName from PubFunctions

