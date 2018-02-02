### Security & permissions

At the end of phase 1 the (database) permissions for users were set to sys_admin for every Active Directory (AD) Domain User. It was clear that this needs to change, but as most users use the dedicated frontends (admin, analyse, data entry) where access is is already limited, it wasn't a high priority to address at phase 1.

The initial integration of Active Directory and MSSQL allows to 'outsource' of the user and permissions management mostly to AD users. 'Trusted Connections' are already used to automatically grant access to DHAMIS whenever a valid AD user is accessing it.

Now additionally database roles ('principals') have been defined. Every user of the default AD group 'Domain Users' is already granted with readonly access to the DB via the mapping to the MSSQL role 'DHA Readonly'. Additionally the database roles 'DHA User' and 'DHA Admin' map to the additional (and optional) AD groups (OU - org units) 'DHA Admin' and 'DHA User'. Whereas the role 'DHA Readonly' grants select permissions to every table, the role DHA User has additional change permissions (INSERT, UPDATE, DELETE) to the table necessary for members of PSM and data entry. The role 'DHA Admin' finally has write permission to every table, including the ones like concept or map_users to fully access/customize/config DHA-MIS.

Besides the DHA-MIS roles every user of the AD group 'Domain Admin' is attached to the MSSQL role 'sys_admin'.

MSSQL offers several different and flexible ways to authenticate and authorize users. For DHA-MIS the following process is used ((https://dba.stackexchange.com/questions/2572/how-do-i-assign-an-entire-active-directory-group-security-access-in-sql-server-2)):

1. Create AD groups (org units), for now DHA Admin and DHA User
1. Create DB global logins, for now DHA Admin, DHA User and Domain Users
1. Create DB specific user for each login, DHA Admin, DHA User, DHA Readonly (note that unlike the name DB user indicates this doesn't need to be a concrete user, but can also act as a placeholder for all users of a specific AD group)
1. Create DB specific roles for each 

Note: Changing AD group memberships requires a Windows logout/login for users to become active (as the membership is part of Kerberos token which is generated during logins).

Once the above settings to AD and MSSQL are created, ordinary SQL permissions (like SELECT, INSERT, UPDATE, DELETE) can be granted (or revoked) to these roles. Although MSSQL allows to assign permission even on a column level, DHA-MIS only makes use of table-level permissions. So for every table and MSSQL view (currently around 65) and every DB role (currently 3) one GRANT (and potentially a previous REVOKE statement to reset previous permissions) need to be created (or clicked through the UI). To simply this process the table permissions is created. This table has a row for every table or view and columns for every role. In the cells the permissions can be defined. The VBA script 'ReapplyPermissions' iterates over these cells and generates matching GRANT and REVOKE statements. For now these statements need to be manually copy and executed on MSSQL to activate. 

It is thinkable to have this manual step also be done automatically, e.g. through the admin frontend.

Table permissions
Columns ID, table, dha_readonly, dha_user, dha_admin
LookupColumn table: SELECT msysobjects.name FROM msysobjects WHERE type = 4; (all linked ODBC tables)
LookupColumns role_dha_*: noaccess;read;write

VB module ReapplyPermissions:
```
Option Compare Database
Option Explicit

Sub main_reapply_permissions()

    Dim Rs As Recordset
    Dim table As String
    Dim readonly As String
    Dim user As String
    Dim data_entry As String
    Dim care_and_treatment As String
    Dim logistics As String
    Dim program_officer As String
    Dim admin As String
    Dim typ As String
    
    Set Rs = CurrentDb.OpenRecordset("internal_permissions", dbOpenDynaset, dbSeeChanges)
    'populate the table
    Rs.MoveLast
    Rs.MoveFirst

    Do While Not Rs.EOF
        table = Rs!table
        readonly = Rs!role_dha_readonly
        user = Rs!role_dha_user
        data_entry = Rs!role_dha_data_entry
        program_officer = Rs!role_dha_program_officer
        care_and_treatment = Rs!role_dha_care_and_treatment
        logistics = Rs!role_dha_logistics
        admin = Rs!role_dha_admin
        
        ' revoke permissions for dha_user and _readonly, ignore _admin for now (unsure if we could lock ourselves out)
        Call revokePermissions(table, "dha_user")
        Call revokePermissions(table, "dha_readonly")
        Call revokePermissions(table, "dha_program_officer")
        Call revokePermissions(table, "dha_data_entry")
        Call revokePermissions(table, "dha_logistics")
        Call revokePermissions(table, "dha_care_and_treatment")
        'Call revokePermissions(table, "dha_admin")
        
        ' apply new permissions
        Call grantPermissions(table, "dha_user", user)
        Call grantPermissions(table, "dha_data_entry", data_entry)
        Call grantPermissions(table, "dha_program_officer", program_officer)
        Call grantPermissions(table, "dha_care_and_treatment", care_and_treatment)
        Call grantPermissions(table, "dha_logistics", logistics)
        Call grantPermissions(table, "dha_readonly", readonly)
        Call grantPermissions(table, "dha_admin", admin)
        
        Rs.MoveNext
    Loop
End Sub

Private Sub revokePermissions(table As String, role As String)
   Debug.Print "REVOKE SELECT, INSERT, UPDATE, DELETE ON " & table & " FROM " & role & ";"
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
    
    Debug.Print "GRANT " & p & " ON " & table & " TO " & role & ";"
End Sub
```

Not necessary, but maybe helpful. Showing all permissions and roles to a MSSQL login:
```
EXECUTE AS LOGIN = N'MOHHIV\DHA Admin';
GO

DECLARE @login NVARCHAR(256), @user NVARCHAR(256);

SELECT @login = login_name FROM sys.dm_exec_sessions WHERE session_id = @@SPID;

SELECT @user = d.name
  FROM sys.database_principals AS d
  INNER JOIN sys.server_principals AS s
  ON d.sid = s.sid
  WHERE s.name = @login;

SELECT u.name, r.name
  FROM sys.database_role_members AS m
  INNER JOIN sys.database_principals AS r
  ON m.role_principal_id = r.principal_id
  INNER JOIN sys.database_principals AS u
  ON u.principal_id = m.member_principal_id
  WHERE u.name = @user;

SELECT class_desc, major_id, permission_name, state_desc
  FROM sys.database_permissions
  WHERE grantee_principal_id = USER_ID(@user);

GO
```

### MSSQL LocalDB

With the move from the Access backend to MSSQL the easy way to have a completely offline and workstation local installation of the DB disappeared. During phase 1 a substitute process of installation a local MSSQL edition (MS SQL Server Express) was created. This requires a couple of manual initial installation steps, implies a less than lightweight installation environment (by requiring a MSSQL service running on the workstation all the time), and requires a slightly sophisticated automated process to update the local database with the most recent live database snapshot.

Recently MSSQL introduces a new deployment variant called LocalDB. With this the MS ODBC driver basically embeds the MSSQL server engine and restores the MSSQL environment whenever a special ODBC connection string is used. This is transparent to the user and can read straight from the binary MSSQL database files (.mdf and .ldf). MSSQL Database file can be directly attached to a LocalDB instance, so that taking the live database offline is achieved by mostly copying the physical database files. (However to copy the live database from the server, the server instance needs to be stopped first.)

Note: LocalDB the same limitations as MSSQL 2014 Express version (1 GB of memory, 1 CPU or 4 cores, 10 GB of database file sizes (incl log file)). Unclear if MSSQL Developer version could also be used. Doesn't seem to have limits in used resources, but is not labeled as 'for production' (although maybe DHA's use case might not be a typical production setup). But it looks as if the Developer Edition requires permanent online access to local networks licensing server (?).

Note that the bundled version 13.0 of the MS ODBC driver with MSSQL 2014 (and 2016?) has a bug with automatic DB instance creation. So either version 11.0 or 13.1 should be used. Connections weren't accepted, but switching back to ODBC v11 worked; potentially v13.1 fixes this. So for now like this: ODBC;DRIVER=ODBC Driver 11 for SQL Server;SERVER=(localdb)\MSSQLLocalDB;DATABASE=HIVData-live;Trusted_Connection=Yes;OPTION=3;

In case the automatic DB instance creation is used (recommend as the decreases the required config steps, but also requires changes to the Access frontend)
ODBC;DRIVER=ODBC Driver 11 for SQL Server;Server=(LocalDB)\MSSQLLocalDB;Integrated Security=true;AttachDbFileName=D:\Data\MyDB1.mdf"

A running LocalDB instance can be connected to via the SSMS or a (potentially only workstation-local) ODBC connection. The server name for a MSSQL 2014 is (localdb) and its default DB instance is named MSSQLLocalDB. Hence with the server connection string of (localdb)\MSSQLLocalDB it is possible to connect.

Compacting MSSQL database is helpful to reduce claimed disk space before copy/pasting to LocalDB; maybe a simple automated nightly dump of the live DB to a dedicated folder is enough.

LocalDB is managed (if necessary) through the command line  sqllocaldb.exe or the SSMS
https://docs.microsoft.com/en-us/sql/database-engine/configure-windows/sql-server-2016-express-localdb
sqllocaldb.exe i
sqllocaldb i MSSQLLocalDB
sqllocaldb c | d MSSQLLocalDB
sqllocaldb s MSSQLLocalDB
(localdb)\MSSQLLocalDB

Attach MDF file through SSMS
or via sqlcmd: https://technet.microsoft.com/en-us/library/ms165673(v=sql.105).aspx

The existing VB module Database Backup Selector is already able to set up such connections; by simply using (localdb)\MSSQLLocalDB as server with instance HIVData-live and a Trusted connection.

Invoking the above connection for the first time implicitly creates the default instance MSSQLLocalDB on the system. Subsequent connections, also from the Access frontends, do not require the AttachDbFilename parameter anymore as the default instance MSSELLocalDB is now permanently configured. 
 
Connection via SSMS for autmated initial DB instance creation
Login: (localdb)\MSSQLLocalDB
Win Auth
Connection Properties. Connect to database: HIVData-live
AttachDbFilename=c:\Users\cmkandawire\Documents\HIVData-live.mdf

#### Extended error handling in Switchboard - Switch DB backend

Form_Switchboard: replace Form_load with this:
Private Sub Form_Load()
   If runningOnAccessRuntime Then On Error GoTo ERROR_HANDLER_RUNTIME ' GENERATED ERROR

   ' capture height offset for later rearrange to dynamically add scrollbars
   heightOffsetOption1 = Me("Option1").Top
   distanceBetweenOptions = Me("Option2").Top - Me("Option1").Top

   If Not IsBackendConnectionWorking() Then
       Dim text As String
       If IsLiveDatabase() Then
           text = "Connection to Live DB failed. Do you want to try switching to Offline DB (Yes) or Exit (No)?"
       Else
           text = "Connection to Offline DB failed. Do you want to try switching to Live DB (Yes) or Exit (No)?"
       End If
       If MsgBox(text, vbYesNo) = vbYes Then
           cmdQuickSwitchLive_Click
       Else
           Application.Quit
       End If
   End If

   Call RefreshConnectionDetails

   ' allowing keyboard navigation
   Me.KeyPreview = True

   DoCmd.Maximize
   Exit Sub ' GENERATED ERROR HANDLER
ERROR_HANDLER_RUNTIME: ' GENERATED ERROR HANDLER
   MsgBox "Error happened: " & Err.Description & " " & Err.Number ' GENERATED ERROR HANDLER
End Sub


Add to Module RelinkTables
Function IsBackendConnectionWorking()
   On Error GoTo TestError

   'Dim dbs As DAO.Database
   Dim qdf As DAO.QueryDef
   Dim connectString As String
   Dim objConn As Object

   Set qdf = CurrentDb.QueryDefs("internal_current_user")
   connectString = qdf.Connect

   ' Use ADODB to open another connection as this allows to catch/trap errors from VBA (unlike the default DAO )
   Set objConn = CreateObject("ADODB.Connection")
   ' use ODBC from existing DAO link, but throw away the ODBC; prefix
   objConn.Open Replace(connectString, "ODBC;", "") '"DRIVER=ODBC Driver 13 for SQL Server;SERVER=XIANWIN7\SQLEXPRESS;Trusted_Connection=Yes;DATABASE=HIVData-live", "a", "b"

   IsBackendConnectionWorking = True
   Exit Function

TestError:
   ' MsgBox Err.Description
   IsBackendConnectionWorking = False
   Exit Function
End Function

### Facility proximity tool

code_healthsite: lat & long fiels missing in form of admin frontend
switch the field labels for lat / lon on the code_hfacility table and add the 2 fields to the hfaciltiy form in the admin frontend....

Integration into:

* issues & consumptions
* stocks & tranactions -> psm_site_stock_consumpt_adjust (44 - 70)
* column with distance (or travel time?)

MapWinGIS 
4.9.3.5 win64: http://mapwingis.codeplex.com/releases/view/615102
4.9.3.6 x86: http://mapwingis.codeplex.com/releases/view/618794
http://download-codeplex.sec.s-msft.com/Download/Release?ProjectName=mapwingis&DownloadId=1525833&FileTime=130936357338670000&Build=21055

Label bugs
https://plus.google.com/111423356054890877430/posts/CkZZToCUE38
https://github.com/MapWindow/MapWinGIS/issues/12
http://mapwingis.codeplex.com/discussions/662863

Docs:
http://www.mapwindow.org/documentation/mapwingis4.9/index.html
https://mapwingis.codeplex.com/wikipage?title=Shapefile%20common%20tasks
http://docplayer.net/storage/27/10794207/1506667965/2hXY9FcAFQnBzU8q94T27A/10794207.pdf
http://agecon.okstate.edu/gis/files/Practical%20Look%20at%20MapWindows.pdf

MapWinGIS
```
Private Sub map_Enter()
    Dim objMap As MapWinGIS.map

    Dim ogrLayer As MapWinGIS.ogrLayer
    ogrLayer.OpenFromFile ("c:\test.kml")

    
    Set objMap = Me!map.Object

    
    objMap.ZoomToMaxExtents
    objMap.KnownExtents = keMalawi
    objMap.AddLayerFromFilename
End Sub
```

```
<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
<Document>
  <Placemark>
    <name>Zürich</name>
    <description>Zürich</description>
    <Point>
      <coordinates>8.55,47.3666667,0</coordinates>
    </Point>
  </Placemark>
</Document>
</kml>
```

```SQL
-- found in stackoverflow.com/questions/13026675
						 CREATE VIEW [dbo].[view_code_hfacility_distances]
						 AS
						 SELECT        a.ID as source_id, a.hfacility_name as source_name, b.ID AS id, b.hfacility_name, b.district, b.hfactype, b.rururb, b.HMIU_code, b.Site_code, b.gps_x, b.gps_y, b.[User], b.TimeStamp, 
						                          b.UpdateUser, b.UpdateTimeStamp, b.Voided, b.VoidedBy, b.VoidedTimeStamp, b.access_timestamp, 
round(geography::Point(a.gps_x, a.gps_y, 4326)
.STDistance(geography::Point(b.gps_x, b.gps_y, 4326)) 
/ 1000,0) as dist_km
						 FROM            dbo.code_hfacility AS a CROSS JOIN
						                          dbo.code_hfacility AS b
						where not(a.gps_x is null) and not(a.gps_y is null) and not(b.gps_x is null) and not(b.gps_y is null) 
						and a.voided=0 and b.voided=0 and a.id <> b.id
						

GO
```

```SQL
-- select dbo.distance(34.65306, -15.33056, 34.65361, -15.395); -- matandani - neno 7.5
-- select dbo.distance(34.825, -15.523, 34.65361, -15.395); -- zalewa - neno 26
-- select dbo.distance(-15.523, 34.825, -15.395, 34.65361); -- zalewa - neno 26

-- drop function dbo.Distance;

-- 'stolen from http://www.geodatasource.com/developers/mssql
-- potentially also (in JS) https://stackoverflow.com/questions/27928/calculate-distance-between-two-latitude-longitude-points-haversine-formula

create function dbo.Distance( @lat1 float , @long1 float , @lat2 float , @long2 float)
returns float

as

begin

declare @DegToRad as float
declare @Ans as float
declare @Miles as float

set @DegToRad = 57.29577951
set @Ans = 0
set @Miles = 0

if @lat1 is null or @lat1 = 0 or @long1 is null or @long1 = 0 or @lat2 is
null or @lat2 = 0 or @long2 is null or @long2 = 0

begin

return ( @Miles )

end

set @Ans = SIN(@lat1 / @DegToRad) * SIN(@lat2 / @DegToRad) + COS(@lat1 / @DegToRad ) * COS( @lat2 / @DegToRad ) * COS(ABS(@long2 - @long1 )/@DegToRad)

-- 3959 for miles
-- 6387.7 for km

set @Miles = 6387.7 * ATAN(SQRT(1 - SQUARE(@Ans)) / @Ans)

set @Miles = CEILING(@Miles)

return ( @Miles )

end
```

http://www.geodatasource.com/developers/vb:
```VBA
':::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
':::                                                                         :::
':::  This routine calculates the distance between two points (given the     :::
':::  latitude/longitude of those points). It is being used to calculate     :::
':::  the distance between two locations using  GeoDataSource(TM) products   :::
':::                                                                         :::
':::  Definitions:                                                           :::
':::    South latitudes are negative, east longitudes are positive           :::
':::                                                                         :::
':::  Passed to function:                                                    :::
':::    lat1, lon1 = Latitude and Longitude of point 1 (in decimal degrees)  :::
':::    lat2, lon2 = Latitude and Longitude of point 2 (in decimal degrees)  :::
':::    unit = the unit you desire for results                               :::
':::           where: 'M' is statute miles (default)                         :::
':::                  'K' is kilometers                                      :::
':::                  'N' is nautical miles                                  :::
':::                                                                         :::
':::  Worldwide cities and other features databases with latitude longitude  :::
':::  are available at http://www.geodatasource.com	                         :::
':::                                                                         :::
':::  For enquiries, please contact sales@geodatasource.com                  :::
':::                                                                         :::
':::  Official Web site: http://www.geodatasource.com                        :::
':::                                                                         :::
':::             GeoDataSource.com (C) All Rights Reserved 2017              :::
':::                                                                         :::
':::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::

const pi = 3.14159265358979323846

Function distance(lat1, lon1, lat2, lon2, unit)
  Dim theta, dist
  theta = lon1 - lon2
  dist = sin(deg2rad(lat1)) * sin(deg2rad(lat2)) + cos(deg2rad(lat1)) * cos(deg2rad(lat2)) * cos(deg2rad(theta))
  response.write "dist = " & dist & "<br>"
  dist = acos(dist)
  dist = rad2deg(dist)
  response.write "dist = " & dist & "<br>"
  distance = dist * 60 * 1.1515
  Select Case ucase(unit)
    Case "K"
      distance = distance * 1.609344
    Case "N"
      distance = distance * 0.8684
  End Select
End Function


'::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
':::  This function get the arccos function using arctan function   :::
'::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
Function acos(rad)
  If Abs(rad) <> 1 Then
    acos = pi/2 - Atn(rad / Sqr(1 - rad * rad))
  ElseIf rad = -1 Then
    acos = pi
  End If
End function


'::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
':::  This function converts decimal degrees to radians             :::
'::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
Function deg2rad(Deg)
	deg2rad = cdbl(Deg * pi / 180)
End Function

'::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
':::  This function converts radians to decimal degrees             :::
'::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
Function rad2deg(Rad)
	rad2deg = cdbl(Rad * 180 / pi)
End Function

msgbox(distance(32.9697, -96.80322, 29.46786, -98.53506, "M") & " Miles<br>")
msgbox(distance(32.9697, -96.80322, 29.46786, -98.53506, "K") & " Kilometers<br>")
msgbox(distance(32.9697, -96.80322, 29.46786, -98.53506, "N") & " Nautical Miles<br>")
```

#### Next attempt

Using a subform with the query psm_site_stock_consumpt_adjust as SourceObject the below error occurs.

You can't use a pass-through query or non-fixed-column crosstab query as a record source for a subform or subreport. Before you bind the subform or subreport to a crosstab query, set the query's ColumnHeadings property

Caused by psm_relocate_adjust_rep
(TRANSFORM Sum(psm_relocate_receive_remove_rep.adjust_units) AS adjust_units
SELECT psm_relocate_receive_remove_rep.art_clinic_obs_id, Sum(Nz([adjust_units],0)) AS adjust_units_net
FROM psm_relocate_receive_remove_rep
GROUP BY psm_relocate_receive_remove_rep.art_clinic_obs_id
PIVOT psm_relocate_receive_remove_rep.adjust_cat;
)

```sql
USE [HIVData-live]
GO

/****** Object:  View [dbo].[view_code_hfacility_distances]    Script Date: 10/24/2017 12:56:53 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

						 CREATE VIEW [dbo].[view_code_hfacility_distances_2]
						 AS
						 
SELECT        
a.ID as from_id, a.hfacility_name as from_name,
b.ID AS to_id, b.hfacility_name as to_name,
iif(
  (not(a.gps_x is null) and not(a.gps_y is null) and not(b.gps_x is null) and not(b.gps_y is null)),
  round(geography::Point(a.gps_x, a.gps_y, 4326).STDistance(geography::Point(b.gps_x, b.gps_y, 4326)) / 1000,0),
  -1)
as dist_km					

FROM dbo.code_hfacility AS a CROSS JOIN dbo.code_hfacility AS b

WHERE a.voided=0 and b.voided=0
						

GO


```

#### Next attempt 2

subdata sheet (similar to issues and consumption)
select / bookmark and requery distance calcs

display transactions on demand as a subform
select quarter is the base quarter / everything that occured after that date 

Facility proximity tool / Stocks & Transactions
I’ve spent now a good day to work on the facility proximity tool for ‘Stock & Transactions’ to get the distance for a selected base facility displayed. The initial idea of having a simple (continuous) subform with a grid like the original query psm_site_stock_consumpt_adjust plus a column for the distance isn’t straight forward. This is mainly because a cross tab (transform) query is used (among others also psm_relocate_adjust_rep). And Access doesn’t allow the (static) creation of a subform for these pivots. 

I’ve played with a couple of different approaches (like a always visible) popup window for the base facility selection, but I’m not satisfied with this.

If I want to stick to the initial idea, the most promising approach seems to be the (semi-) dynamic creation of a continuous form where the field (and their names) are dynamically adjusted/created. This way the form could be bound to the dynamic column behaviour of the query. This is only necessary for columns like DL34_receipt, DL35_receipt, DL36_receipt, DL37_transits (they vary and depend on the selected quarter).

But before going this path (which should work according to my web research, but increase the implementation complexity), I wanted to get your thoughts on this. Maybe there is another way to achieve the same thing? Maybe I’m overcomplicating stuff?

### Mapping table for implementing partners

Support for multiple IPs for one service potentially needed

Currently partners are concepts (Facility attribute - supporting partner)

Used only in quarterly data export (from query builder); maybe a separate export is more suitable. Currently all program report exports are copy/pasted into one XLS with different sheets and then handed over to PEPFAR.

Data is fed into datem (pepfar reporting system)

mapping table to define associations between 
* facility (code_hfacility?)
* service (SELECT concept.ID, concept.concept_name FROM concept WHERE (((concept.concept_ID_parent)=293)) ORDER BY concept.concept_name;)
* quarter (code_year_quarter) 
* implementing partner (IP) (Concepts - Facility Attributes -  Supporting Partner Organization: SELECT concept.ID, concept.concept_name FROM concept WHERE (((concept.concept_ID_parent)=1629)) ORDER BY concept.concept_name)

Mapping Implementing Partners
Just for Export from Query Builder
Group by IP (similar to Quarters, Sub groups, Periods)?
Aggregation level

### indicator mapping 

### calc elements

map_data_element_dashboard for PIU dashbaord

art patients in transit (query builder)
concept art program - cohort analysis 


calc data element model in its own table 

### Performance improvements

### Interactive Charts

like query builder
start page like query builder
new blank charts with all possible data elements
maybe similar to charts in XLS

NEW: choose between appending and aggregating reports from query builder by sub groups (currently always appended)
 and periods (currently always aggregated)

### Drug consumption forecasting capabilities

program fnction deliver on polynominal regression
maybe similar to interactive charts, to e.g. plot past data points for e.g. a specific regimen and apply a (modifiable) regression

1. projection for total alive and on treatment
2. binary forecast for every regimen group

art_projection_regimen_forecast . XLS
ARV_quant_2014_guidelines

binary groups are already started in cponcept dic

forecast in sep table

1. regimen_trend -> total_alive_trend
2. aRV_quant_2014_guidelines -> with 4 panes

quatnfication rules map patient groups
binary hierarchy groups in concepts
table for forecast
pricing for supply_items (through add table)

### Minor improvements

#### Bug in 'Change DB backend' for Admin frontend

#### Detection of live database 8.3.1

PubFunctions.IsLiveDatabasd
```
    IsLiveDatabase = InStr(t.Connect, "NDX-HAD1\DHA_MIS")
```

#### Navigation path / bread crumbs in Switchboard

Form_Switchboard: Add 2 Labels below ItemText (with blue text color and underlined) named lblPath1 and lblPath2

```
Private Sub lblPath1_Click()

    Me.Filter = "[ItemNumber] = 0 AND [SwitchboardID]=1"
    
End Sub

Private Sub lblPath2_Click()

    Me.Filter = "[ItemNumber] = 0 AND [SwitchboardID]=3"
    
End Sub

Private Function switchboardHierarchyLevel(sbId As Integer)

    Select Case sbId
        Case 1
            switchboardHierarchyLevel = 0
        Case 8
            switchboardHierarchyLevel = 2
        Case Else
            switchboardHierarchyLevel = 1
    End Select
    
End Function

```

Append to FillOptions()
```    Select Case switchboardHierarchyLevel(Me!SwitchboardID)
        Case 0
            Me.lblPath1.Caption = ""
            Me.lblPath2.Caption = ""
        Case 1
            Me.lblPath1.Caption = "Main"
            Me.lblPath2.Caption = ""
        Case 2
            Me.lblPath1.Caption = "Main"
            Me.lblPath2.Caption = "Tables"
    End Select
```

#### Update switchboard DB connection after relinking DB 8.3.1

Form_Switchboard
```
Public Sub RefreshConnectionDetails()
    Call updateConnectionDetails
    Me.DbUser = CurrentDbUser()
    Me.DhaUser.value = CurrentUser()
    Me.ServerName.value = CurrentServer()
    Me.DbInstance.value = CurrentDbInstance()
    Me.DbTrustedConnection = CurrentDbTrustedConnection()
End Sub

Private Sub UpdateLinkedTables_Click()
    DoCmd.OpenForm "Switchboard Backend Selector"
End Sub
```

Form_Switchboard Backend selector
```
Private Sub Command1_Click()
  
   If IsNull(Text3) Then
       RelinkTables.main_RelinkAllTables Combo0.value, Combo2.value
    Else
        RelinkTables.main_RelinkAllTables Combo0.value, Combo2.value, Text3.value, Text5.value
    End If
    Call Form_Switchboard.RefreshConnectionDetails
    MsgBox "Backend DB changed"
    DoCmd.Close acForm, Me.name
End Sub
```

#### query builder /  program reports: disable multiselect of quarter and cumulative period 8.3.1

avoid selecting multiple quarters when choosing cumulative. Disabling multiselect propery of listbox during runtime isn't possible (only in Design mode). Simply deselect multi values whenever in Cumulative period is a workaround

Change text of label30 (Select one or several Periods)
to 
Select one or several Periods
(only one Quarter for Cumulative)

Form_report_qrybuild
```
Private Sub select_period_AfterUpdate()
    Call simulateSingleSelectForSelectYearQuarter
End Sub

Private Sub simulateSingleSelectForSelectYearQuarter()
    
    ' make sure only one quarter is selected when using cumulative period
    ' Me.select_year_quarter.MultiSelect can not be changed through code, only (staticly) in form desgn mode
    Dim counter As Integer
    If Me.select_period.Selected(1) = True Then
        ' cumulative selected
        If Me.select_year_quarter.ItemsSelected.Count > 1 Then
            For counter = Me.select_year_quarter.ItemsSelected.Count To 2 Step -1
                ' loop backwards to deselect all except first quarter in list
                Me.select_year_quarter.Selected(select_year_quarter.ItemsSelected.item(counter - 1)) = False
            Next counter
        End If
    End If

End Sub

Private Sub select_year_quarter_AfterUpdate()
    Call simulateSingleSelectForSelectYearQuarter
End Sub

```

#### Scrollbars for Switchboard, 8.3.4

Add to Form.Load of FormSwitchboard and 
```
    Dim heightOffsetOption1 As Integer
    Dim distanceBetweenOptions As Integer
```

```
    ' capture height offset for later rearrange to dynamically add scrollbars
    heightOffsetOption1 = Me("Option1").Top
	distanceBetweenOptions = Me("Option2").Top - Me("Option1").Top
```

```
Private Sub FillOptions()
' Fill in the options for this switchboard page.

    ' The number of buttons on the form.
    Const conNumButtons = 16
    
    Dim con As Object
    Dim rs As Object
    Dim stSql As String
    Dim intOption As Integer
    
    ' Set the focus to the first button on the form,
    ' and then hide all of the buttons on the form
    ' but the first.  You can't hide the field with the focus.
    Me![Option1].SetFocus
    For intOption = 2 To conNumButtons
        Me("Option" & intOption).Visible = False
        Me("OptionLabel" & intOption).Visible = False
        Me("Option" & intOption).Top = heightOffsetOption1
        Me("OptionLabel" & intOption).Top = heightOffsetOption1
    Next intOption
    
    ' Open the table of Switchboard Items, and find
    ' the first item for this Switchboard Page.
    Set con = Application.CurrentProject.Connection
    stSql = "SELECT * FROM [Switchboard Items]"
    stSql = stSql & " WHERE [ItemNumber] > 0 AND [SwitchboardID]=" & Me![SwitchboardID]
    stSql = stSql & " ORDER BY [ItemNumber];"
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open stSql, con, 1   ' 1 = adOpenKeyset
    
    ' If there are no options for this Switchboard Page,
    ' display a message.  Otherwise, fill the page with the items.
    If (rs.EOF) Then
        Me![OptionLabel1].Caption = "There are no items for this switchboard page"
    Else
        Dim i As Integer
        Dim offset As Integer
        offset = 1502 ' where 1st switchboad entry starts
        i = 0
        While (Not (rs.EOF))
            Me("Option" & rs![ItemNumber]).Visible = True
            Me("OptionLabel" & rs![ItemNumber]).Visible = True
            Me("OptionLabel" & rs![ItemNumber]).Caption = rs![ItemText]
            Me("Option" & rs![ItemNumber]).Top = heightOffsetOption1 + i * distanceBetweenOptions
            Me("OptionLabel" & rs![ItemNumber]).Top = heightOffsetOption1 + i * distanceBetweenOptions
            rs.MoveNext
            i = i + 1
        Wend
        ' just to invoke a resize which then fits according to visible controls
        Me.Detail.Height = 2000
    End If

    ' Close the recordset and the database.
    rs.Close
    Set rs = Nothing
    Set con = Nothing

End Sub
```

#### Keyboard navigation for Switchboard 8.3.1

Pressing ESC to return to previous level (except Main switchboard); hitting keys 1 - 9 for quick invocation of Switchboard items

Add to Form_Switchboard.Form_load ```Me.KeyPreview = True```

```
Private Sub Form_KeyPress(KeyAscii As Integer)
    
    Dim Rs As Recordset
    
    If KeyAscii = vbKeyEscape Then
        ' return to higher level with ESC
        If SwitchboardID > 1 Then
            ' not main switchboard, so ESC should work
            Set Rs = CurrentDb.OpenRecordset("select * from [switchboard items] where switchboardid=" & SwitchboardID & " order by itemnumber desc", dbOpenDynaset, dbSeeChanges)
            If Not Rs.EOF Then
                Call HandleButtonClick(Rs!ItemNumber)
            End If
        End If
        'DoCmd.Close acForm, Me.name, False
    ElseIf KeyAscii > 48 And KeyAscii < 58 Then
        ' respond to keys 1 to 9 (ascii codes 49 to 57), subtract 48 to go from ASCII code to number
        Call HandleButtonClick(KeyAscii - 48)
    End If
    
End Sub
```

#### Quick switch DB env 8.3.1

RelinkTables
```
Private Function createOdbcConnectString(stServer As String, stDatabase As String, Optional stUsername As String, Optional stPassword As String)
'ODBC;DRIVER=ODBC Driver 11 for SQL Server;SERVER=IE11WIN7\SQLEXPRESS;Trusted_Connection=Yes;APP=Microsoft® Windows® Operating System;DATABASE=HIVData2;;TABLE=dbo.art_accom

    If Len(stUsername) = 0 Then
        '//Use trusted authentication if stUsername is not supplied.
        
        If stServer = "(localdb)\MSSQLLocalDB" Then
            createOdbcConnectString = "ODBC;DRIVER=ODBC Driver 11 for SQL Server;SERVER=" & stServer & ";Trusted_Connection=Yes;DATABASE=" & stDatabase & ";AttachDbFilename=c:\HIVData-live.mdf;"
        Else
            createOdbcConnectString = "ODBC;DRIVER=ODBC Driver 11 for SQL Server;SERVER=" & stServer & ";Trusted_Connection=Yes;DATABASE=" & stDatabase & ";;"
        End If
    Else
        '//WARNING: This will save the username and the password with the linked table information.
        createOdbcConnectString = "ODBC;DRIVER=ODBC Driver 11 for SQL Server;SERVER=" & stServer & ";DATABASE=" & stDatabase & ";UID=" & stUsername & ";PWD=" & stPassword
    End If
End Function
```

Between live & local offline

#### introduce new roles 8.3.2

* readonly
* data entry (former DHA User)
* logistics (former DHA User)
* program officers (former DHA User) (mostly readonly)
* care & treatment (former DHA User)
* admin

#### rename field_properties to internal_field_properties 8.3.2

#### 'Are you sure' question when locking distribution list 8.3.3

#### Merge 'Switch to live DB' and 'Switch to local DB' buttons, 8.3.3

Currently these are 2 separate buttons, but they could be merged into one 'toggle' button.

#### create app usage trail for every switchboard menuitem, 8.3.4

```
CREATE TABLE [dbo].[internal_app_trail](
	[ID] [int] IDENTITY(1,1) NOT NULL,
	[Frontend] [nvarchar](7) NOT NULL,
		[FrontendVersionID] [int] NOT NULL,
	[SwitchboardID] [int] NOT NULL,
	[Item] [int] NOT NULL,
	[User] [nvarchar](6) NOT NULL,
	[OpenedAt] [datetime] NOT NULL
) ON [PRIMARY]

GO
```

```
...
    Call updateInternalAuditTrail("analyse", Me!SwitchboardID, intBtn)
...
Sub updateInternalAuditTrail(frontend As String, SwitchboardID As Integer, intBtn As Integer)

    Dim sql As String
    sql = "INSERT INTO [dbo].[internal_app_trail] ([Frontend],[SwitchboardID],[Item],[User],[OpenedAt]) " & _
        "VALUES ('" & frontend & "'," & SwitchboardID & "," & intBtn & ",'" & CurrentUser() & "',getdate())"
    Debug.Print sql
    Debug.Print sql
    
End Sub
```

SQL Passthrough Query insert_into_internal_app_trail with property 'Returns Records' = No
INSERT INTO [dbo].[internal_app_trail] ([Frontend],[SwitchboardID],[Item],[User],[OpenedAt]) VALUES ('analyse',1,1,'chrneu',getdate())

plus 'öbbes' un documented

#### Relink to MSSQL tables based on content of table internal_permissions, 8.3.4

No longer a static collection in RelinkTables, but drive it from internal_permissions

### Minor improvements to be done

#### Set Application title and icon

```
Set db = CurrentDb
db.properties("AppTitle").value = "blabla"
db.properties("AppIcon).value = CurrentProjectPath & "....ico"
db.properties("UseAppIconForFrmRpt).value = true
Application.RefreshTitleBar
db.properties("Name).value
```

#### decomposing Access objects into text files

SaveAsText acForm, "Homepage", "C:\Users\IEUser\Desktop\Homepage.form"

#### Data transfer optimization of updating local offline database

Currently the binary DB files are approx 3 GB. The assumption is that most of its contents are not changing. So instead of transferring the whole content of the files in order update a local offline DB installation, a partial sync (like rsync) might speed up the update process. The default tool robocopy (part of every Win7+ installation) doesn't seem to do such syncs. An additional tool is needed and investigated if this speeds up the process.

#### get rid of map_user

E.g. by including/maintaining the short DHAMIS username in ActiveDirectory

Extending the AD schema appears heavyweight. Plus there doesn't seem to be a generic place where to edit such custom attributes (at least not in the DHA default AD configuration). So it seems as if 'creatively' reusing an existing AD attribute like the fields Initials is the easier option. As most attributes are not sync'ed to the local login profile, a direct AD (LDAP) query helps to retrieve these attributes.

```
Sub getShortusername()
    Set objad = CreateObject("ADSystemInfo")
    Set objUser = GetObject("LDAP://" & objad.username)
    Debug.Print objad.username
Debug.Print CurrentDbUser()

End Sub

Function queryADInitials(username As String)
    Dim initials As String
    
    Set rootDSE = GetObject("LDAP://RootDSE")
    base = "<LDAP://" & rootDSE.Get("defaultNamingContext") & ">"
    'filter on user objects with the given account name
    fltr = "(&(objectClass=user)(objectCategory=Person)" & _
        "(sAMAccountName=" & username & "))"
    'add other attributes according to your requirements
    attr = "initials"
    scope = "subtree"

    Set conn = CreateObject("ADODB.Connection")
    conn.Provider = "ADsDSOObject"
    conn.Open "Active Directory Provider"

    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = conn
    cmd.CommandText = base & ";" & fltr & ";" & attr & ";" & scope

    Set Rs = cmd.Execute
    Do Until Rs.EOF
    '  Debug.Print Rs.Fields("distinguishedName").value
        initials = Rs.Fields("initials").value
        Rs.MoveNext
    Loop
    Rs.Close
    conn.Close
    queryADInitials = initials
End Function
```

https://stackoverflow.com/questions/21110232/getting-ad-details-based-on-username

#### custom ribbon as switchboard alternative?

Or maybe Navigation forms

Or simply recreating Switchboard with new Access version

Maybe also to be inspired by http://www.aadconsulting.com/swbds.html

Visual Studio 'Office Developer Tools for Visual Studio' is a 5 GB install (which requires .NET 4.6 install). There is another (?) Visual Studio addon called 'Visual Studio 2010 Tools for Office Runtime' which claims to also be compatible with Office 2016. All just to get the graphical Ribbon Designer (with unknown features). (https://msdn.microsoft.com/en-us/library/bb386089.aspx)

To activate display of error messages in Ribbon XML: File - Options - Client Settings - General - Show add-in user interface errors

Custom Ribbons are not opened in Access Design Mode (when holding the SHIFT key during database load). But the Ribbons can be load also during Form load of a Form. So attaching the Ribbon to the Homepage Form and opening it will bring back the Ribbons in Design Mode.

store in table USysRibbons

The IDBE RibbonCreator creates a single Event handler procedure. As a default this is called by every (button) / ribbon entry and receives the ControlID as a parameter. Keeping the Switchboard style approach this control ID could then be looked up in a Switchboard Items table (or similar) to decide which action to invoke (open form, report, or run macro are currently used). If the ControlID would already have the action included in the name, such an indirection wouldn't be needed anymore. E.g. a ribbon button named btnReport_report_qrybuild already has the action included and could be parsed and invoked by the generic onAction event handler. If custom coding is needed for a particular button, then this one could always be configured with its own dedicated event onAction handler.

Additionally controls could be enabled or disabled (maybe with disabled as default) (or even made invisible) depending on the current role of the user. And maybe this decision doesn't need to be made for every single ribbon entry, but whole Ribbons Tabs could be activated/deactivated by the role. If this decision can't be made for whole block / tabs, but rather needs to be done on each Ribbon item level, then maybe using the table internal_permissions is worthwhile to extend to also configure access to these Ribbon items.

http://www.accessribbon.de/en/?FAQ
http://www.ribboncreator2016.de/
https://msdn.microsoft.com/en-us/library/bb386097.aspx

https://stackoverflow.com/questions/25641532/database-specific-custom-ribbon-not-loading

If the XML for the Custom Ribbon is corrupt / has mistakes, then typically Access complains while opening the DB with 'error found in custom ui xml ...'. There is no (obvious?) place to delete such a defect XML Ribbon. Go to the (hidden?) table USysRibbon and delete the records from there.

```
Sub onAction(Control As IRibbonControl)
 Select Case Control.ID
 Case "btnKundenuebersicht"
 DoCmd.OpenForm "frmKundenuebersicht"
 Case "btnNeuerKunde"
 DoCmd.OpenForm "frmKundeDetail", windowMode:=acDialog, DataMode:=acFormAdd
 If IstFormularGeoeffnet("frmKundenuebersicht") Then
 Forms!frmKundenuebersicht!sfm.Form.Requery
 End If
 Case "btnArtikeluebersicht"
 DoCmd.OpenForm "frmArtikeluebersicht"
 Case "btnNeuerArtikel"
 DoCmd.OpenForm "frmArtikelDetail", windowMode:=acDialog, _
 DataMode:=acFormAdd
 If IstFormularGeoeffnet("frmArtikeluebersicht") Then
 Forms!frmArtikeluebersicht!sfm.Form.Requery
 End If
 Case "btnRechnungsberichtStammdaten"
 DoCmd.OpenForm "frmStammdatenRechnungsbericht"
 Case "btnRechnungsEMailStammdaten"
 DoCmd.OpenForm "frmStammdatenRechnungsEMails"
 Case "btnStandardEMailStammdaten"
 DoCmd.OpenForm "frmStammdatenStandardEMails"
 Case "btnEMailVorlagen"
 DoCmd.OpenForm "frmVorlagentexte
```

#### merge admin frontend into analyse

showing switchboard menuitem based on role

```
exec sp_helpuser 'MOHHIV\cneumann'
exec sp_helpuser 'DHA Admin'
```

```
select 
[Login Type]=
case sp.type
when 'u' then 'WIN'
when 's' then 'SQL'
when 'g' then 'GRP'
end,
convert(char(45),sp.name) as srvLogin, 
convert(char(45),sp2.name) as srvRole,
convert(char(25),dbp.name) as dbUser,
convert(char(25),dbp2.name) as dbRole
from 
sys.server_principals as sp join
sys.database_principals as dbp on sp.sid=dbp.sid join
sys.database_role_members as dbrm on dbp.principal_Id=dbrm.member_principal_Id join
sys.database_principals as dbp2 on dbrm.role_principal_id=dbp2.principal_id left join 
sys.server_role_members as srm on sp.principal_id=srm.member_principal_id left join
sys.server_principals as sp2 on srm.role_principal_id=sp2.principal_id 
```

```
SELECT p.name AS [loginname] , 
p.type , p.type_desc , 
p.is_disabled, 
CONVERT(VARCHAR(10),p.create_date ,101) AS [created], 
CONVERT(VARCHAR(10),p.modify_date , 101) AS [update]
FROM sys.server_principals p 
JOIN sys.syslogins s ON p.sid = s.sid
--WHERE p.type_desc IN ('SQL_LOGIN', 'WINDOWS_LOGIN', 'WINDOWS_GROUP') 
-- Logins that are not process logins 
AND p.name NOT LIKE '##%' -- Logins that are sysadmins 
AND s.sysadmin = 1
```

```
SELECT p.NAME, m.NAME
FROM sys.database_role_members rm
JOIN sys.database_principals p ON rm.role_principal_id = p.principal_id
JOIN sys.database_principals m ON rm.member_principal_id = m.principal_id 
```

#### merge data entry frontend into analyse

The Frontend DB wil become kind of a mess. Maybe Custom Categories and Groups can help out

Custom categories & groups 
like an optional layer (easy to forget, to not maintain)
MakeTable queries end up in Unassigned
categories e.g. for analyse, data entry & admin, but no longer possible to group by object type (e.g. tables, queries, reports, ...). Now all in one big list.
groups contain shortcuts to access objects, not like folders
Renaming needs to be done on the org object, not just the shortcut
use prefixes to sep object types
re=linking to MSSQL Backend looses the grouping , potential solution: https://stackoverflow.com/questions/27366038/change-navigation-pane-group-in-access-through-vba

TODO: handle concept and concept_set vs concept_live and concept_set_live

Getting a dedicated mapping table to map access objects to custom category and group will be best. so it can be redone and refined without manual intervention

Use MaintenanceFrontend.vb to (re-) classify objects based on table internal_frontend_components (file table-internal_frontend_components)

```
sELECT name,type, 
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

##### Detect duplicate objects types across different frontends

all these need additional verification 

```
select [Object name], type, [type as text], count(*) from internal_frontend_components 
WHERE type NOT in (1, 4, 6)
group by [Object name], type, [type as text]
having count(*) > 1
```

Object name	type	type as text	Expr1003
art_accom	-32768	Form	2
art_clinic	5	Query	2
art_clinic_obs_drug_stocks	5	Query	2
art_clinic_year_quarter	5	Query	2
art_coh_reg_target_maxdate	5	Query	2
art_cohort_reg_target_5a	5	Query	2
art_person	-32768	Form	2
art_person_data	5	Query	3
art_person_deduplicate	5	Query	2
art_reg_cum_now_valid	5	Query	2
art_reg_cum_outc_valid	5	Query	2
art_reg5A_data	5	Query	2
art_reg5A_data_ANC_mat	5	Query	2
art_reg5A_data_ART	5	Query	2
art_sched_append	-32766	Macro	2
art_sched_chk_all	5	Query	2
art_sched_chk_cancelled	5	Query	2
art_sched_chk_dup	5	Query	2
art_sched_chk_duplicates	5	Query	2
art_sched_chk_missed	5	Query	2
art_sched_chk_union	5	Query	2
art_sched_date	5	Query	2
art_sched_person subreport	-32764	Report	2
art_sched_report	5	Query	2
art_sched_set_app	5	Query	2
art_sched_set_del	5	Query	2
art_sched_set_rank	5	Query	2
art_sched_set_rank_select	5	Query	2
art_sched_set_select	5	Query	2
art_schedule	-32768	Form	2
art_schedule	-32764	Report	2
art_schedule_date_range	5	Query	2
art_schedule_date_range_rank_mktbl	5	Query	2
art_target_reg5_int	5	Query	2
art_target_reg5_int_min	5	Query	2
art_target_reg5_quart	5	Query	2
art_target_reg5_quart_cum	5	Query	2
art_target_reg5_quart_cum_sum	5	Query	2
calc_test	5	Query	2
calc_test_result	5	Query	2
chksum_qry_right	5	Query	2
code_hdepartment_tb_bmu	5	Query	2
concept_set_ctl_type	5	Query	2
concept_set_data	5	Query	2
current_user	5	Query	2
data_entry_stats	-32764	Report	2
data_entry_stats_page2	5	Query	2
data_entry_stats_page3	5	Query	2
data_entry_stats_union	5	Query	2
data_entry_stats_union_group	5	Query	2
hdepartment_name	5	Query	2
map_psm_ro_item_set_clear	5	Query	2
map_psm_ro_item_set_fill	5	Query	2
map_psm_ro_item_set_ID	5	Query	2
obs_dim_set	5	Query	2
obs_dim_set_tmptbl_app	5	Query	2
obs_dim_set_tmptbl_clear	5	Query	2
obs_set_tmptbl_app	5	Query	2
obs_set_tmptbl_clear	5	Query	2
psm_dist_batch	-32768	Form	2
psm_dist_item_check_frm	-32768	Form	2
psm_dist_round	-32768	Form	2
psm_DL_chk_deviate	-32764	Report	2
psm_DL_chk_deviate	5	Query	2
psm_DL_chk_missing	-32764	Report	2
psm_DL_chk_missing	5	Query	2
psm_DL_item	-32768	Form	2
psm_DL_item_frmdata	5	Query	2
psm_DL_sheet	-32768	Form	2
psm_DL_sheet_frmdata	5	Query	2
psm_relocate	-32768	Form	2
psm_relocate_quarter_stopdate	5	Query	2
psm_relocate_report	5	Query	2
psm_ro_item_set	-32768	Form	2
psm_ro_item_set	5	Query	2
psm_ro_sheet	-32768	Form	2
psm_stock_report_balance	-32768	Form	2
PubFunctions	-32761	Module	2
ReapplyFieldProperties	-32761	Module	3
RelinkTables	-32761	Module	3
subfrm_art_sched_day	-32768	Form	2
subfrm_art_sched_day_accom	-32768	Form	2
subfrm_art_sched_person	-32768	Form	2
subfrm_art_sched_site	-32768	Form	2
subfrm_psm_dist_item_sum	-32768	Form	2
supply_item_label	5	Query	3
supply_item_set_data	5	Query	3
supply_item_set_label	5	Query	3
supply_item_set_version	5	Query	3
supply_item_set_version_art_drug_stocks	5	Query	2
Switchboard	-32768	Form	3
Switchboard Backend Selector	-32768	Form	3
version	-32768	Form	3
version_max	5	Query	3

##### Homepage

Form homepage in file Homepage.form

query internal_homepage
```
SELECT 'userid' as [key], expr1000 as [value], '1' from internal_current_user
UNION 
select 'name', namefirst & ' ' & namelast, '1' from map_user where activedirectoryuser = (select expr1000 from internal_current_user)
union 
select 'DhamisVersion', version_max, '1' from version_max
union 
(select top 1 'DhamisDate', UpdateTimestamp, '1' from version  ORDER BY version DESC , revision DESC , Fix DESC)
union
select 'DbSchemaChange', modify_date, '1' from internal_homepage_last_schema_change
union
select 'DbSize', total, '1' from internal_homepage_db_size
union 
select 'ActiveUsersLastWeek', count(*), '1' from (select distinct [user] from internal_app_trail where openedat >= date()-7)
union 
select 'QueriesLastWeek', count(*), '1' from internal_app_trail where openedat >= Date() - 7
union
select 'Facilities', count(*), '1' from code_hdepartment_active where hservice=294
union
select 'Providers', count(*), '1' from htc_prov where printed=1
union
select 'RecordsInDb', records, '1' from internal_homepage_records_in_db
UNION 
select 'ActiveArt', SumOfData_value, '1' from internal_homepage_active_art
union
select 'LastDbUpdate', value, '1' from internal_config where key = 'database.timestamp';
```

internal_homepage_last_schema_change (SQL Passthrough query)
```sql
select top 1 modify_date  from sys.objects order by modify_date desc
```

internal_homepage_db_size (SQL Passthrough)
```sql
select sum(t.total_mb) as total from (
SELECT 
CAST(ROUND((SUM(a.total_pages) / 128.00), 2) AS NUMERIC(36, 2)) AS Total_MB
FROM sys.tables t
INNER JOIN sys.indexes i ON t.OBJECT_ID = i.object_id
INNER JOIN sys.partitions p ON i.object_id = p.OBJECT_ID AND i.index_id = p.index_id
INNER JOIN sys.allocation_units a ON p.partition_id = a.container_id
INNER JOIN sys.schemas s ON t.schema_id = s.schema_id
GROUP BY t.Name, s.Name, p.Rows
) as t
```

internal_homepage_records_in_db (SQL Passthrough)
```sql
SELECT 'dummy', sum(i.rowcnt) as records
FROM sysindexes AS i
  INNER JOIN sysobjects AS o ON i.id = o.id 
WHERE i.indid < 2  AND OBJECTPROPERTY(o.id, 'IsMSShipped') = 0
```

internal_homepage_active_art
```sql
SELECT TOP 1 art_clinic_obs.year_quarter_id, obs.data_element, Sum(obs.data_value) AS SumOfdata_value
FROM code_year_quarter, code_hfacility INNER JOIN (((concept INNER JOIN code_hdepartment ON concept.ID = code_hdepartment.hsector) INNER JOIN (art_clinic_obs INNER JOIN obs_dimensions ON art_clinic_obs.ID = obs_dimensions.art_clinic_obs_id) ON code_hdepartment.ID = art_clinic_obs.hdepartment_id) INNER JOIN obs ON obs_dimensions.ID = obs.obs_dimensions_ID) ON code_hfacility.ID = code_hdepartment.hfacility_id
WHERE (((obs.data_element)=96) AND ((obs_dimensions.period_report)=394) AND ((obs_dimensions.sub_group)=398) AND ((code_year_quarter.year)=2030) AND ((code_year_quarter.quarter)=1) AND ((art_clinic_obs.year_quarter_id)<=[code_year_quarter].[id]))
GROUP BY art_clinic_obs.year_quarter_id, obs.data_element
ORDER BY art_clinic_obs.year_quarter_id DESC;
```

internal_homepage_crosstab
```
TRANSFORM First(internal_homepage.[value]) AS FirstOfvalue
SELECT internal_homepage.[Expr1002]
FROM internal_homepage
GROUP BY internal_homepage.[Expr1002]
PIVOT internal_homepage.[key];
```

also check [[Showing timestamp / date of local offline copy on switchboard]] and [[add DB statistics page]]

###### active DB connections
```
SELECT 
    DB_NAME(dbid) as DBName, 
    COUNT(dbid) as NumberOfConnections,
    loginame as LoginName
FROM
    sys.sysprocesses
WHERE 
    dbid > 0 and DB_Name(dbid) = 'HIVData-live'
GROUP BY 
    dbid, loginame
```

#### Activate/deactivate UI features based on AD group / role

expose roles to frontend features, like switching db backends or lock finalized list 

Create Frontend SQL passthrough query internal_current_roles
```
SELECT u.name, r.name
  FROM sys.database_role_members AS m
  INNER JOIN sys.database_principals AS r
  ON m.role_principal_id = r.principal_id
  INNER JOIN sys.database_principals AS u
  ON u.principal_id = m.member_principal_id
  WHERE u.name = (SELECT d.name
  FROM sys.database_principals AS d
  INNER JOIN sys.server_principals AS s
  ON d.sid = s.sid
  WHERE s.name = (select login_name FROM sys.dm_exec_sessions WHERE session_id = @@SPID));
```

add ribbon-item-id column to internal_permissions

#### Investigate if changing from 6 chars usernames to id decreases DB size

Currently dedicated 6 chars long shortnames are used to created by and updated by columns. Potentially changing these to 1 or 2 bytes ints could reduce the DB size.

#### add DB statistics page

Form draft in database_statistics_form.accdb

* Top 10 tables with #rows and size: internal_stats_biggest_tables

SELECT top 10
t.Name AS TableName,
p.rows AS RowCounts,
CAST(ROUND((SUM(a.total_pages) / 128.00), 2) AS NUMERIC(36, 2)) AS Total_MB
FROM sys.tables t
INNER JOIN sys.indexes i ON t.OBJECT_ID = i.object_id
INNER JOIN sys.partitions p ON i.object_id = p.OBJECT_ID AND i.index_id = p.index_id
INNER JOIN sys.allocation_units a ON p.partition_id = a.container_id
INNER JOIN sys.schemas s ON t.schema_id = s.schema_id
GROUP BY t.Name, s.Name, p.Rows
ORDER BY rowcounts desc

#### Showing timestamp / date of local offline copy on switchboard

maybe by a schedule job updating a field in internal_config (to be created) every hour or so. this way a local offline copy would (roughly) know from when its baseline is

Create scheduled job 'Update Database Timestamp Field' to update an entry within table internal_config every hour. This way the database files themselves contain the information from when it is and can be displayed especially in the offline scenario.

```
delete from internal_config where [key] = 'database.timestamp';

INSERT INTO [dbo].[internal_config]([Key],[Value],[Description])
     VALUES ('database.timestamp' ,getdate(),'Timestamp of scheduled job marking the DB to be used as Database age for Offline setup');
```

#### Performance improvement of new server

Overall minor improvements, e.g. between 10 to 20 % could be observed. But as the adhoc performance tests where done in active live installation, there are most likely additional confounding factors; most likely leading towards a higher variance of the old live server.

Generic Query Builder Export: same / same
ART Graphs and figures: similar expect for 6 (pregnant & breast feeding) 3:30 vs 4:45 and 6:30

#### introduce table internal_config for customizations

A key/value table to store configs (and other constants) like

* path to LocalDB database files
* MSQL server + instance for LocalDB and Live
* timestamp set by a job through scheduler to indicate a most recent point in time when the DB was taken from the server

Table internal_config created

#### Enforce new ODCB setup for internal_permissions prior to RelinkTables 

#### Add release / publish new frontend version to DHA Admin

Form maintenance_release.form

#### Switch to live only when connection to live DB works

Most likely by static, predefined SQLPassthroughQuery wit fixed ODBC connection string

#### RelinkAllTables.main_RelinkAllTables

```
    ' relink internal_permissions first, so that the list of tables can be taken from there
    available = CurrentDb.TableDefs("internal_permissions").name
    If Err <> 3265 Then
        Call DeleteTable("internal_permissions")
    End If
    If Not AttachDSNLessTable("internal_permissions", "dbo.internal_permissions", Server, db, stUsername, stPassword) Then
        MsgBox "Error (re-) linking table dbo.internal_permissions from server " & Server & " " & db
    End If
    ' grab all table and view names from internal_permissions
    Set Rs = CurrentDb.OpenRecordset("SELECT [table] FROM internal_permissions", dbOpenDynaset, dbSeeChanges)
    Rs.MoveFirst
```
