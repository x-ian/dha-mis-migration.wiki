### Performance optimizations Query Builder

The Query Builder (and export) tool allows generic access to every data point from the various Services deliveries. Besides creating summary reports whole data sets can be exported in a datasheet and Excel view.

However especially the speed of the bulk export seems improvable (depending on network and/or hard disk speed) a more complex export can take 10 minutes and more. The query analysis showed that a lot of data is going over the network (>500 MB for an above query). So the performance is heavily tied to the network speed or the speed of local hard drive if the Offline version of DHAMIS is used.

The uery uses temporary (frontend-) local Access tables and combines them with multiple joins to server-side tables. Access doesn't do a good job in optimizing such a situation and is doing a (partial) full-table scan to process the data locally. Rearranging this query and introducing a MSSQL view gives Access 'hints' to prevent this excessive data transfer. With such performance improvements of 50% and more were gained.

It is additionally noted that especially for the Offline version (which usually provides highest speed), switching the local computer's hard disk to a Solid State Disk (SSD) will increase the speed further.

### User interface

Introduce Ribbon menus incl dynamic activation by role

export to excel

#### Catching errors with backend connections

DHAMIS needs to be robust with varying backend DB connections. If a frontend is configured to connect Live DB, but is no in the local network, then a switch to Offline DB needs to be possible. Similarily a switch to Offline DB should only work when the MSSQLLocalDB is available.

Errors during initial ODBC connections are hard to catch within Access. A workaround with opening a 2nd ODBC connection (this time via ADODB) is implemented. A failing backend connection requires to wait for a timeout and then proceed.

Note that the Tabs of the Custom Ribbon also need backend connectivity to determine if if they should be shown for a particular user and its role or not. 

As much as possible the different constellations are tired to caught in the Ribbon-related code as well as during switching DBs. Additionally a new startup form called AutoExec is used to do the initial backend checks and once they are successful, it opens the Homepage form.

#### New Homepage

A new simplistic landing page / homepage was added to welcome to user and make use of the screen space which became available after the old switchboard menus were removed.

This could be used to add more of a Dashboard-like view and a graphically less appealing attempt was implemented in the Form homepage_full.

#### Set Application title and icon

Create hidden Form AutoExec

```
Private Sub Form_Current()
    Dim db As DAO.Database
    Set db = CurrentDb
    If IsLiveDatabase() Then
        db.Properties("AppTitle").value = "DHAMIS - Live DB (" & db.Properties("Name").value & ")"
    Else
        db.Properties("AppTitle").value = "DHAMIS - Local DB (" & db.Properties("Name").value & ")"
    End If
    Application.RefreshTitleBar
End Sub
```

#### UI Permissions based on Active Directory roles

UI elements should be enabled or disabled based on the AD role of the user.

Create Frontend SQL passthrough query internal_current_roles
```
select distinct(substring(name, 8, 99)) from sys.login_token where name like 'MOHHIV\DHA%'
```

Used by Ribbon VBA code further down

#### Custom Ribbons

Moving from Switchboard to Office Ribbons for menus.

Ribbon customization is kept in XML file and stored in hidden Access table USysRibbon. (Hint: If the Ribbon gets corrupted (or the IDBE RibbonCreator fails), delete the contents of table USysRibbon.)

No out-of-the-box graphical Ribbon Editor is part of Office. To not edit the XML manually an external commercial tool named IDBE RibbonCreator (http://www.ribboncreator2016.de/, ~US $ 40) was used. Alternatively Visual Studio 'Office Developer Tools for Visual Studio' is a 5 GB install (which requires .NET 4.6 install) and should have a Ribbon Designer too. There is another (?) Visual Studio addon called 'Visual Studio 2010 Tools for Office Runtime' which claims to also be compatible with Office 2016. No Visual Studio was tested (https://msdn.microsoft.com/en-us/library/bb386089.aspx)

To activate the display of error messages in Ribbon XML: File - Options - Client Settings - General - Show add-in user interface errors. Otherwise loading of invalid Ribbon XML will silently fail.

Custom Ribbons are not opened in Access Design Mode (when holding the SHIFT key during database load). But the Ribbons can be load also during Form load of a Form. So attaching the Ribbon to the Homepage Form and opening it will bring back the Ribbons in Design Mode.

The IDBE RibbonCreator creates a single Event handler procedure. As a default this is called by every (button) / ribbon entry and receives the ControlID as a parameter. Keeping the Switchboard style approach this control ID could then be looked up in a Switchboard Items table (or similar) to decide which action to invoke (open form, report, or run macro are currently used). But if the ControlID  already has the action included in its name, such an indirection isn't needed anymore. E.g. a ribbon button named btnReport_report_qrybuild already has the action included and can be parsed and invoked by the generic onAction event handler. If custom coding is needed for a particular button, then this one could always be configured with its own dedicated event onAction handler.

Besides creating new Custom Ribbons the 'Backstage Menu' (File) can title bar can be configured through the Ribbon XML. The most recent version of the RibbonXML is in dhamis-ribbon.xml

onAction callback code
```vba
' Belongs to basRibbonCallbacks
Sub OnActionButton(control As IRibbonControl)
    Call handleRibbonButton(control)
End Sub

' Belongs to RibbonCustomization
Public Sub handleRibbonButton(control As IRibbonControl)
   
    If InStr(control.ID, "btn_Form_") = False And InStr(control.ID, "btn_Report_") = False And InStr(control.ID, "btn_Macro_") = False Then
        MsgBox "Invalid Format for Control ID (required format btn[Form|Report|Macro]): " & control.ID
        Exit Sub
    End If
    
    Dim Command As String
    Command = Mid(control.ID, 5, InStr(5, control.ID, "_") - 5)
    Dim accessObject As String
    accessObject = Right(control.ID, Len(control.ID) - InStr(5, control.ID, "_"))
    
    Select Case Command
    
        Case "Form"
            DoCmd.OpenForm accessObject
        Case "Report"
            'DoCmd.OpenForm accessObject
            DoCmd.OpenReport accessObject, acPreview
        Case "Macro"
            DoCmd.RunMacro accessObject
        Case Else
            MsgBox "Invalid Format for Control ID (required format btn[Form|Report|Macro]): " & control.ID
    End Select
End Sub
```

Additionally controls can be shown or hidden depending on the current role of the user. It seems overkill to decide this for every single ribbon entry. Grouping the ribbon items in Tabs and deciding for each tab if a particular role is allowed to see the tab is more straight forward.

GetVisible callback code
```vba
' belongs to basRibbonCallbacks
Sub GetVisible(control As IRibbonControl, ByRef visible)

    Call hasRibbonPermissionVisible(control, visible)
    
End Sub


' belongs to RibbonCustomization
Public Function hasRole(isUser As Boolean, isProgramOfficer As Boolean, isDataEntry As Boolean, isLogistics As Boolean, isCareAndTreatment As Boolean, isAdmin As Boolean)
    Dim db As DAO.Database, rs As DAO.Recordset
    Set db = CurrentDb()
    Set rs = db.OpenRecordset("internal_current_roles", dbOpenSnapshot)
    rs.MoveFirst
    Do While Not rs.EOF
        Select Case rs![Expr1000]
            Case "DHA Admin"
                If isAdmin Then hasRole = True
            Case "DHA User"
                If isUser Then hasRole = True
            Case "DHA Data Entry"
                If isDataEntry Then hasRole = True
            Case "DHA Logistics"
                If isLogistics Then hasRole = True
            Case "DHA Program Officer"
                If isProgramOfficer Then hasRole = True
            Case "DHA Care and Treatment"
                If isAdmin Then hasRole = True
            Case "db_owner"
                hasRole = True
                Exit Function
            Case Else
                MsgBox "Unknown role " & rs![name]
        End Select
        rs.MoveNext
    Loop

End Function

Public Sub hasRibbonPermissionVisible(control As IRibbonControl, ByRef visible)
    
    ' for now limit to contraols starting with tab
    If Left(control.ID, 3) <> "tab" Then
        visible = True
        Exit Sub
    End If
    
    Select Case control.ID
        
        Case "tabAnalyse"
            visible = hasRole(True, True, False, True, True, True)
        Case "tabSupplyManagement"
            visible = hasRole(False, False, False, True, False, True)
        Case "tabDataEntry"
            visible = hasRole(False, True, True, True, True, True)
        Case "tabAdmin"
            visible = hasRole(False, False, False, False, False, True)
        Case "tabFrontendMaintenance"
            visible = hasRole(False, False, False, False, False, True)
        Case Else
            visible = False

    End Select

End Sub
```

More links/resources:

* http://www.accessribbon.de/en/?FAQ
* https://msdn.microsoft.com/en-us/library/bb386097.aspx
* https://stackoverflow.com/questions/25641532/database-specific-custom-ribbon-not-loading

Activate "Show add-in user interface errors" to show errors in Ribbon XML (otherwise it will be silently ignored). Set it e.g. from Word via File - Options - Advanced - Show add-in user interface errors" (in section General). This is a per user setting (per system) for all Office applications.

If the XML for the Custom Ribbon is corrupt / has mistakes, then typically Access complains while opening the DB with 'error found in custom ui xml ...'. There is no (obvious?) place to delete such a defect XML Ribbon. Go to the (hidden?) table USysRibbon and delete the records from there.

Show hidden Access table USysRibbon.

#### Hide default Ribbon Tabs (Home, Create, ...)

Not (easily) possible on a per-role basis. 

Ideally:

* hide application ribbon for everybody except m&e and admin
* hide external data tab for m&e

Ribbon customization through File - Option is global for every Access database

Add to Ribbon XML. Careful: IDBE RibbonCreator isn't capable of this; so it will overwrite them
```xml
        <tab idMso="TabHomeAccess" getVisible="GetVisibleDefaultTab"/>
        <tab idMso="TabPrintPreviewAccess" getVisible="GetVisibleDefaultTab"/>
        <tab idMso="TabCreate" getVisible="GetVisibleDefaultTab"/>
        <tab idMso="TabDatabaseTools" getVisible="GetVisibleDefaultTab"/>
        <tab idMso="TabExternalData" getVisible="GetVisibleDefaultTab"/>
```

```vba
' belongs to RibbonCustomizations

Sub GetVisibleDefaultTab(control As IRibbonControl, ByRef visible)

    ' for now limit to controls starting with tab
    If Left(control.ID, 3) <> "Tab" Then
        visible = True
        Exit Sub
    End If
    
    Select Case control.ID
        
        Case "TabHomeAccess"
            visible = hasRole(True, True, True, True, True, True)
        Case "TabPrintPreviewAccess"
            visible = hasRole(True, True, True, True, True, True)
        Case "TabCreate"
            visible = hasRole(False, False, False, False, False, True)
        Case "TabDatabaseTools"
            visible = hasRole(False, False, False, False, False, True)
        Case "tabFrontendMaintenance"
            visible = hasRole(False, False, False, False, False, True)
        Case Else
            visible = False

    End Select
    
End Sub
```

### Merging of frontends

Historically 3 frontend (Analyse, Admin, Data Entry) existed under DHAMIS. They were targeted to different groups of users. While these frontends had different release cycles, they also shared a lot of implementation details (mostly queries and VBA code). Merging them into one frontend should make use and maintenance easier.

This is a new activity not in initial Scoping estimation.

#### Custom groups and categories

Merging all Access objects from the different frontends will make the navigation for developing purposes harder (simply because there are more Access objects to can 'clutter' up the Navigation Pane). With the default Access Navigation Pane all Object types across the previous Frontends are shown together. Custom Groups and Categories in the Navigation Pane can be used ease this. Every Access object can be tagged with one or more Groups (and therefore fall under the associated Category). The manual association of categories and groups through the user interface is tedious and time-consuming.

However the automatic default grouping by Object Types (Tables, Queries, Forms, ...) is not available for Custom Categories. Prior to the merge for every frontend the included Access objects were identified and their names exported into a dedicated table internal_frontend_components. The VBA module MaintenanceFrontend contains code create Custom Categories Admin, DataEntry and Analyse, loops through this table and sorts the entries into the frontend categories and establishes the default groups per Access Object Type.

Additional custom grouping could be added to the table internal_frontend_components and they will automatically be re-applied.

Re-linking tables when switching backends will remove table associations. So they would need to be recreated after every relink.

All VBA code resides in FrontendMaintenance.vba.

Dev note to prepare content for initial population of internal_frontend_components
```
SELECT name,type, 
switch( 
   type = 1, "Table",
   type = 2, "Database",
   type = 3, "Container",
   type = 4, "Linked ODBC Table",
   type = 5, "Query",
   type = 6, "Linked Access Table",
   type = 8, "Sub datasheet",
   type = -32768, "Form",
   type = -32766, "Macro",
   type = -32764, "Report",
   type = -32761, "Module",
   type = -32758, "User",
   type = -32757, "Database Document",
   true, "something else")
  from MSysobjects
```

#### Merge of duplicates Queries, Reports, VBA code

Based on the internal_frontend_components table which contains all access objects from all frontends, additional analysis is possible to spot duplicates across frontends

```
select [Object name], type, [type as text], count(*) from internal_frontend_components 
WHERE type NOT in (1, 4, 6)
group by [Object name], type, [type as text]
having count(*) > 1
```

These duplicates were then further assessed (by automatic comparison) to identify Access objects with same names, but different implementations.

To be completed: Objects named ...1 and ...2

#### concept_live and concept_set_live for data entry

The Data Entry frontend contained local copies of the tables concept and concept_set for optimization purposes. These tables are populated at startup. As this caching takes a bit of time and is only needed for data entry, this shouldn't be done in the unified frontend in the same way. Instead now these local tables are updated whenever a new data entry happens.

### Maintenance activities

#### Optimize deployment / release of new frontend version

#### ReapplyFieldProperties

VBA code

#### Open & close event in internal_app_trail

Add to AutoExec
```
Private Sub Form_Close()

    On Error Resume Next
    Call updateInternalAuditTrail("unified", CurrentFrontendVersionID(), "close")
    On Error GoTo 0

End Sub

Private Sub Form_Open(Cancel As Integer)
   If Get_locale_country <> 44 Then
    MsgBox "Region Settings of your computer are not set to United Kingdom (UK). Please see the IT administration. Exiting now."
     DoCmd.Quit
   End If

    On Error Resume Next
    Call updateInternalAuditTrail("unified", CurrentFrontendVersionID(), "open")
    On Error GoTo 0

End Sub
```

Change end of on_Timer of AutoExec to
```
    ' now open Homepage if all good
    DoCmd.OpenForm "Homepage"
   ' DoCmd.Close acForm, "AutoExec"
    Forms![AutoExec].visible = False
```

#### Maintenance Custom Groups and Categories

Forms maintenance_custom_groups*

#### Maintenance Publish new version

Compacting reopens current DB (and as default not in Design (shift) mode)

Afterwards the Backstage Office menu isn't available anymore to save and create a MDE

The automatic compact (via undocumented SysCmd call) silently fails if the DB isn't compiling.

Form maintenance_release

#### Apply SQL Permissions

New SQL passthrough modify_sql_permissions query without returning results

ReapplyPermissions.vba
```
Option Compare Database
Option Explicit

Sub main_reapply_permissions()

    Dim rs As Recordset
    Dim table As String
    Dim readonly As String
    Dim User As String
    Dim data_entry As String
    Dim care_and_treatment As String
    Dim logistics As String
    Dim program_officer As String
    Dim admin As String
    Dim typ As String
    
    Set rs = CurrentDb.OpenRecordset("internal_permissions", dbOpenDynaset, dbSeeChanges)
    'populate the table
    rs.MoveLast
    rs.MoveFirst

    Do While Not rs.EOF
        table = rs!table
        readonly = rs!role_dha_readonly
        User = rs!role_dha_user
        data_entry = rs!role_dha_data_entry
        program_officer = rs!role_dha_program_officer
        care_and_treatment = rs!role_dha_care_and_treatment
        logistics = rs!role_dha_logistics
        admin = rs!role_dha_admin
        
        ' revoke permissions for dha_user and _readonly, ignore _admin for now (unsure if we could lock ourselves out)
        'Call revokePermissions(table, "dha_user")
        'Call revokePermissions(table, "dha_readonly")
        'Call revokePermissions(table, "dha_program_officer")
        Call revokePermissions(table, "dha_data_entry")
        'Call revokePermissions(table, "dha_logistics")
        'Call revokePermissions(table, "dha_care_and_treatment")
        Call revokePermissions(table, "dha_admin")
        
        ' apply new permissions
        'Call grantPermissions(table, "dha_user", user)
        Call grantPermissions(table, "dha_data_entry", data_entry)
        'Call grantPermissions(table, "dha_program_officer", program_officer)
        'Call grantPermissions(table, "dha_care_and_treatment", care_and_treatment)
        'Call grantPermissions(table, "dha_logistics", logistics)
        'Call grantPermissions(table, "dha_readonly", readonly)
        Call grantPermissions(table, "dha_admin", admin)
        
        rs.MoveNext
    Loop
End Sub

Private Sub revokePermissions(table As String, role As String)
    Dim p As String
    p = "REVOKE SELECT, INSERT, UPDATE, DELETE ON " & table & " FROM " & role & ";"
    Debug.Print p
    modifySqlPermissions (p)
    
End Sub

Private Sub grantPermissions(table As String, role As String, permissions As String)
    Dim p As String
    If permissions = "noaccess" Then
        Exit Sub
    ElseIf permissions = "read" Then
        p = "SELECT"
    ElseIf permissions = "write" Then
        p = "SELECT, INSERT, UPDATE, DELETE"
    End If
    
    p = "GRANT " & p & " ON " & table & " TO " & role & ";"
    Debug.Print p
    
    modifySqlPermissions (p)
    
End Sub

Sub modifySqlPermissions(sql As String)

    Dim qdf As DAO.QueryDef
    Set qdf = CurrentDb.QueryDefs("modify_sql_permissions")
    qdf.sql = sql
    qdf.Execute
    
End Sub
```

### Bug fixes / Additions

Query Builder: enable multi quarter selection for Cumulative Export
Start date of dist round
Retrospectively set new/final date for start of dist round
change date when a delivery note is scanned with an earlier date than the tentative dist round start date
add physical stock count day from warehouse

#### Query invocation from Ribbon buttons

No need anymore to use Macros just to invoke Queries (if the readonly datasheet view is needed)

#### Check for Windows Locale settings during start

Exit DB if not set to UK country settings.

#### introduce table internal_config for customizations

A key/value table to store configs (and other constants) like

* path to LocalDB database files
* MSQL server + instance for LocalDB and Live
* timestamp set by a job through scheduler to indicate a most recent point in time when the DB was taken from the server

Table internal_config (ID, Key, Value, Description) created

#### Showing timestamp / date of local offline copy on switchboard

maybe by a schedule job updating a field in internal_config (to be created) every hour or so. this way a local offline copy would (roughly) know from when its baseline is

Create scheduled job 'Update Database Timestamp Field' to update an entry within table internal_config every hour. This way the database files themselves contain the information from when it is and can be displayed especially in the offline scenario.

```
delete from internal_config where [key] = 'database.timestamp';

INSERT INTO [dbo].[internal_config]([Key],[Value],[Description])
     VALUES ('database.timestamp' ,getdate(),'Timestamp of scheduled job marking the DB to be used as Database age for Offline setup');
```

#### Relink to MSSQL tables based on content of table internal_permissions

No longer a static collection in RelinkTables, but drive it from local table internal_permissions

### Facility proximity tool

### Mapping table for partners

### Calculated data elements (expanding current calc rules)

### Investigation in alternative charting engine (Excel, PowerBI, ...)

### Small stuff to be done

#### to be done

changes to staff from previous supervision don't changes
prevent changes to query design
order of districts in query builder
scripting of pulling latest live db to offline
analyse - more tables - remove HTC report
psm_DL_site_sheet_item_report, psm_DL_export lost captions and lookup columns
cancel from queries

roles when offline?

Analyse
More tables - ART reg in pub priv sector
List / Schedules - HTC inventory

publish frontend - enable to work with accdbs and version tag in the name, so that this can be used for the basis of new versions

openqry_check_diflucannmn

file size of DB

# to be moved into production

Form_Timer of AutoExec

USysRibbon
