Option Compare Database
Option Explicit

Sub deleteCategoryAndDependentObjects(categoryName As String)

    Dim sql As String
    
    sql = "delete from MSysNavPaneGroupToObjects where groupid in (select MSysNavPaneGroups.id from MSysNavPaneGroups, MSysNavPaneGroupCategories where MSysNavPaneGroups.groupcategoryid = MSysNavPaneGroupCategories.id and MSysNavPaneGroupCategories.name = '" & categoryName & "')"
    CurrentDb.Execute sql, dbFailOnError

    sql = "delete from MSysNavPaneGroupToObjects where groupid in (select MSysNavPaneGroups.id from MSysNavPaneGroups, MSysNavPaneGroupCategories where MSysNavPaneGroups.groupcategoryid = MSysNavPaneGroupCategories.id and MSysNavPaneGroupCategories.name = '" & categoryName & "')"
    CurrentDb.Execute sql, dbFailOnError
    
    sql = "delete from msysnavpanegroupcategories where name = '" & categoryName & "'"
    CurrentDb.Execute sql, dbFailOnError
    
End Sub

Sub reCreateNavCategoriesAndGroups()

    deleteCategoryAndDependentObjects ("DATA ENTRY")
    deleteCategoryAndDependentObjects ("ANALYSE")
    deleteCategoryAndDependentObjects ("ADMIN")
    
    createCategoryWithDefaultGroups ("DATA ENTRY")
    createCategoryWithDefaultGroups ("ANALYSE")
    createCategoryWithDefaultGroups ("ADMIN")
    
    Call assignAllTablesToGroup("DATA ENTRY", "Tables")
    Call assignAllTablesToGroup("ANALYSE", "Tables")
    Call assignAllTablesToGroup("ADMIN", "Tables")
    
    Call assignGroupsFromInternalFrontendComponents
    
    ' Find all relevant Access objects that have not been captured in table internal_frontend_components
    ' SELECT MSysObjects.Name, MSysObjects.type FROM MSysObjects
    ' WHERE
    '   NOT EXISTS(select null from internal_frontend_components WHERE MSysObjects.Type = internal_frontend_components.type AND internal_frontend_components.[Object name] = MSysObjects.Name)
    ' AND  MSysObjects.name NOT LIKE 'MSys*' AND  MSysObjects.name NOT LIKE '~*'  AND  MSysObjects.name NOT IN ('Tables', 'Databases', 'Queries', 'Relationships', 'Forms',  'Reports', 'Scripts', 'DataAccessPages', 'Modules', 'SysRel', 'SummaryInfo', 'UserDefined', 'Name AutoCorrect Save Failures')

End Sub

Sub assignGroupsFromInternalFrontendComponents()

    Dim rs As DAO.Recordset
    Dim db As DAO.Database
    
    Set db = CurrentDb
    Dim sql As String
    sql = "select * from internal_frontend_components"
    Set rs = db.OpenRecordset(sql)
    While Not rs.EOF
        Select Case rs!Type
            Case 1
            Case 4
            Case 6
                
            Case 5
                Call AddToNavGroup(rs!frontend, "Queries", rs![Object name], rs!Type)
                
            Case -32768
                Call AddToNavGroup(rs!frontend, "Forms", rs![Object name], rs!Type)
            
            Case -32761
                Call AddToNavGroup(rs!frontend, "Modules", rs![Object name], rs!Type)
            
            Case -32764
                Call AddToNavGroup(rs!frontend, "Reports", rs![Object name], rs!Type)
            
            Case -32766
                Call AddToNavGroup(rs!frontend, "Macros", rs![Object name], rs!Type)
            
            Case Null
            
            Case Else
                MsgBox "Unknown type " & rs!Type
        End Select
        rs.MoveNext
    Wend
    
End Sub

Sub assignAllTablesToGroup(catName As String, groupName As String)

    Dim rs As DAO.Recordset
    Dim db As DAO.Database
    
    Set db = CurrentDb
    Dim sql As String
    sql = "select [Object name], type from internal_frontend_components where type = 1 or type = 4 or type = 6"
    Set rs = db.OpenRecordset(sql)
    While Not rs.EOF
        Call AddToNavGroup(catName, groupName, rs![Object name], rs!Type)
        rs.MoveNext
    Wend
    
End Sub
Sub createCategoryWithDefaultGroups(catName As String)

    CurrentDb.Execute "INSERT INTO MSysNavPaneGroupCategories (Flags, Name, Type) VALUES (0, '" & catName & "', 4)", dbFailOnError
    
    Dim catId As Integer
    Dim rs As DAO.Recordset
    Dim sql As String
    sql = "select id from MSysNavPaneGroupCategories where name = '" & catName & "'"
    Set rs = CurrentDb.OpenRecordset(sql)
    If rs.EOF Then
        MsgBox "No category of name found: '" & catName & "'", vbOKOnly
        Exit Sub
    Else
        catId = rs!ID
    End If

    CurrentDb.Execute "INSERT INTO MSysNavPaneGroups (Flags, GroupCategoryId, Name, Position) VALUES (0, " & catId & ", 'Tables', 1 )", dbFailOnError
    CurrentDb.Execute "INSERT INTO MSysNavPaneGroups (Flags, GroupCategoryId, Name, Position) VALUES (0, " & catId & ", 'Queries', 2 )", dbFailOnError
    CurrentDb.Execute "INSERT INTO MSysNavPaneGroups (Flags, GroupCategoryId, Name, Position) VALUES (0, " & catId & ", 'Forms', 3 )", dbFailOnError
    CurrentDb.Execute "INSERT INTO MSysNavPaneGroups (Flags, GroupCategoryId, Name, Position) VALUES (0, " & catId & ", 'Reports', 4 )", dbFailOnError
    CurrentDb.Execute "INSERT INTO MSysNavPaneGroups (Flags, GroupCategoryId, Name, Position) VALUES (0, " & catId & ", 'Macros', 5 )", dbFailOnError
    CurrentDb.Execute "INSERT INTO MSysNavPaneGroups (Flags, GroupCategoryId, Name, Position) VALUES (0, " & catId & ", 'Modules', 6 )", dbFailOnError
    
End Sub

Sub ddd()
    Dim sql As String
    Dim categoryId As Integer
    Dim groupId As Integer
    
    
    sql = "select id from MSysNavPaneGroupCategories where name = '" & catName & "'"
    Set rs = dbs.OpenRecordset(sql)
    If rs.EOF Then
        MsgBox "No category of name found: '" & catName & "'", vbOKOnly
        Exit Sub
    Else
        categoryId = rs!ID
    End If
    
    ' check if group exists
    sql = "select id from MSysNavPaneGroups where name = '" & groupName & "' and groupcategoryid = " & categoryId
    Set rs = dbs.OpenRecordset(sql)
    If rs.EOF Then
        MsgBox "No group of name found: '" & groupName & "'", vbOKOnly
        Exit Sub
    Else
        groupId = rs!ID
    End If
    
    ' check if objectname with objecttype already exists in group
    sql = "select id from MSysNavPaneGroupToObjects where groupid = " & groupId & " and objectId = " & objectId
    Set rs = dbs.OpenRecordset(sql)
    If Not rs.EOF Then
        ' custom group already assigned, just stop here
'        Exit Function
    End If

    
End Sub

Function SetNavGroup(strGroup As String, strTable As String, strType As String) As String
    ' from https://stackoverflow.com/questions/27366038/change-navigation-pane-group-in-access-through-vba
    
Dim strSQL          As String
Dim dbs             As DAO.Database
Dim rs              As DAO.Recordset
Dim lCatID          As Long
Dim lGrpID          As Long
Dim lObjID          As Long
Dim lType           As Long

    SetNavGroup = "Failed"
    Set dbs = CurrentDb

' Ignore the following code unless you want to manage 'Categories'
    ' Table MSysNavPaneGroupCategories has fields: Filter, Flags, Id (AutoNumber), Name, Position, SelectedObjectID, Type
'    strSQL = "SELECT Id, Name, Position, Type " & _
'            "FROM MSysNavPaneGroupCategories " & _
'            "WHERE (((MSysNavPaneGroupCategories.Name)='" & strGroup & "'));"
'    Set rs = dbs.OpenRecordset(strSQL)
'    If rs.EOF Then
'        MsgBox "No group named '" & strGroup & "' found. Will quit now.", vbOKOnly, "No Group Found"
'        rs.Close
'        Set rs = Nothing
'        dbs.Close
'        Set dbs = Nothing
'        Exit Function
'    End If
'    lCatID = rs!ID
'    rs.Close

    ' When you create a new table, it's name is added to table 'MSysNavPaneObjectIDs'

    ' Types
        ' Type TypeDesc
        '-32768  Form
        '-32766  Macro
        '-32764  Reports
        '-32761  Module
        '-32758  Users
        '-32757  Database Document
        '-32756  Data Access Pages
        '1   Table - Local Access Tables
        '2   Access object - Database
        '3   Access object - Containers
        '4   Table - Linked ODBC Tables
        '5   Queries
        '6   Table - Linked Access Tables
        '8   SubDataSheets
    If LCase(strType) = "table" Then
        lType = 1
    ElseIf LCase(strType) = "linked_table" Then
        lType = 4
    ElseIf LCase(strType) = "query" Then
        lType = 5
    ElseIf LCase(strType) = "form" Then
        lType = -32768
    ElseIf LCase(strType) = "report" Then
        lType = -32764
    ElseIf LCase(strType) = "module" Then
        lType = -32761
    ElseIf LCase(strType) = "macro" Then
        lType = -32766
    Else
        MsgBox "Add your own code to handle the object type of '" & strType & "'", vbOKOnly, "Add Code"
        dbs.Close
        Set dbs = Nothing
        Exit Function
    End If

    ' Table MSysNavPaneGroups has fields: Flags, GroupCategoryID, Id, Name, Object, Type, Group, ObjectID, Position
    Debug.Print "---------------------------------------"
    Debug.Print "Add '" & strType & "' " & strTable & "' to Group '" & strGroup & "'"
    strSQL = "SELECT GroupCategoryID, Id, Name " & _
            "FROM MSysNavPaneGroups " & _
            "WHERE (((MSysNavPaneGroups.Name)='" & strGroup & "') AND ((MSysNavPaneGroups.Name) Not Like 'Unassigned*'));"
    Set rs = dbs.OpenRecordset(strSQL)
    If rs.EOF Then
        MsgBox "No group named '" & strGroup & "' found. Will quit now.", vbOKOnly, "No Group Found"
        rs.Close
        Set rs = Nothing
        dbs.Close
        Set dbs = Nothing
        Exit Function
    End If
    Debug.Print rs!GroupCategoryID & vbTab & rs!ID & vbTab & rs!name
    lGrpID = rs!ID
    rs.Close

Try_Again:
    ' Filter By Type
    strSQL = "SELECT Id, Name, Type " & _
            "FROM MSysNavPaneObjectIDs " & _
            "WHERE (((MSysNavPaneObjectIDs.Name)='" & strTable & "') AND ((MSysNavPaneObjectIDs.Type)=" & lType & "));"
    Set rs = dbs.OpenRecordset(strSQL)
    If rs.EOF Then
        ' Seems to be a refresh issue / delay!  I have found no way to force a refresh.
        ' This table gets rebuilt at the whim of Access, so let's try a different approach....
        ' Lets add the record vis code.
        Debug.Print "Table not found in MSysNavPaneObjectIDs, try MSysObjects."
         strSQL = "SELECT * " & _
            "FROM MSysObjects " & _
            "WHERE (((MSysObjects.Name)='" & strTable & "') AND ((MSysObjects.Type)=" & lType & "));"
        Set rs = dbs.OpenRecordset(strSQL)
        If rs.EOF Then
            MsgBox "This is crazy! Table '" & strTable & "' not found in MSysObjects.", vbOKOnly, "No Table Found"
            rs.Close
            Set rs = Nothing
            dbs.Close
            Set dbs = Nothing
            Exit Function
        Else
            Debug.Print "Table not found in MSysNavPaneObjectIDs, but was found in MSysObjects. Lets try to add via code."
            strSQL = "INSERT INTO MSysNavPaneObjectIDs ( ID, Name, Type ) VALUES ( " & rs!ID & ", '" & strTable & "', " & lType & ")"
            dbs.Execute strSQL
            GoTo Try_Again
        End If
    End If
    Debug.Print rs!ID & vbTab & rs!name & vbTab & rs!Type
    lObjID = rs!ID
    rs.Close

    ' Add the table to the Custom group
    strSQL = "INSERT INTO MSysNavPaneGroupToObjects ( GroupID, ObjectID, Name ) VALUES ( " & lGrpID & ", " & lObjID & ", '" & strTable & "' )"
    dbs.Execute strSQL

    dbs.Close
    Set dbs = Nothing
    SetNavGroup = "Passed"

End Function


Function AddToNavGroup(catName As String, groupName As String, objectName As String, objectType As Integer) As String
    ' from https://stackoverflow.com/questions/27366038/change-navigation-pane-group-in-access-through-vba
    
Dim strSQL          As String
Dim dbs             As DAO.Database
Dim rs              As DAO.Recordset
Dim lCatID          As Long
Dim lGrpID          As Long
Dim lObjID          As Long
Dim lType           As Long

    AddToNavGroup = "Failed"
    Set dbs = CurrentDb


    Dim sql As String
    Dim objectId As Long
    Dim categoryId As Integer
    Dim groupId As Integer
    
    ' check if objectname with objecttype exists
    sql = "select id from msysobjects where name = '" & objectName & "' and type = " & objectType
    Set rs = dbs.OpenRecordset(sql)
    If rs.EOF Then
       ' MsgBox "No element of name and type found: '" & objectName & "' '" & objectType & "'", vbOKOnly
        Exit Function
    Else
        objectId = rs!ID
    End If
    
    ' check if category exists
    sql = "select id from MSysNavPaneGroupCategories where name = '" & catName & "'"
    Set rs = dbs.OpenRecordset(sql)
    If rs.EOF Then
        MsgBox "No category of name found: '" & catName & "'", vbOKOnly
        Exit Function
    Else
        categoryId = rs!ID
    End If
    
    ' check if group exists
    sql = "select id from MSysNavPaneGroups where name = '" & groupName & "' and groupcategoryid = " & categoryId
    Set rs = dbs.OpenRecordset(sql)
    If rs.EOF Then
        MsgBox "No group of name found: '" & groupName & "'", vbOKOnly
        Exit Function
    Else
        groupId = rs!ID
    End If
    
    ' check if objectname with objecttype already exists in group
    sql = "select id from MSysNavPaneGroupToObjects where groupid = " & groupId & " and objectId = " & objectId
    Set rs = dbs.OpenRecordset(sql)
    If Not rs.EOF Then
        ' custom group already assigned, just stop here
        Exit Function
    End If
    
    ' all above tests successful, so add it

Try_Again:
    ' Filter By Type
    strSQL = "SELECT Id, Name, Type " & _
            "FROM MSysNavPaneObjectIDs " & _
            "WHERE (((MSysNavPaneObjectIDs.Name)='" & objectName & "') AND ((MSysNavPaneObjectIDs.Type)=" & objectType & "));"
    Set rs = dbs.OpenRecordset(strSQL)
    If rs.EOF Then
        ' Seems to be a refresh issue / delay!  I have found no way to force a refresh.
        ' This table gets rebuilt at the whim of Access, so let's try a different approach....
        ' Lets add the record vis code.
        Debug.Print "Table not found in MSysNavPaneObjectIDs, try MSysObjects."
         strSQL = "SELECT * " & _
            "FROM MSysObjects " & _
            "WHERE (((MSysObjects.Name)='" & objectName & "') AND ((MSysObjects.Type)=" & objectType & "));"
        Set rs = dbs.OpenRecordset(strSQL)
        If rs.EOF Then
            MsgBox "This is crazy! Table '" & objectName & "' not found in MSysObjects.", vbOKOnly, "No Table Found"
            rs.Close
            Set rs = Nothing
            dbs.Close
            Set dbs = Nothing
            Exit Function
        Else
            Debug.Print "Table not found in MSysNavPaneObjectIDs, but was found in MSysObjects. Lets try to add via code."
            strSQL = "INSERT INTO MSysNavPaneObjectIDs ( ID, Name, Type ) VALUES ( " & rs!ID & ", '" & objectName & "', " & objectType & ")"
            dbs.Execute strSQL
            GoTo Try_Again
        End If
    End If
    Debug.Print rs!ID & vbTab & rs!name & vbTab & rs!Type
    lObjID = rs!ID
    rs.Close

    ' Add the table to the Custom group
    strSQL = "INSERT INTO MSysNavPaneGroupToObjects ( GroupID, ObjectID, Name ) VALUES ( " & groupId & ", " & lObjID & ", '" & objectName & "' )"
    dbs.Execute strSQL

    dbs.Close
    Set dbs = Nothing
    AddToNavGroup = "Passed"

End Function


Sub testit()

' debug.print DLookup("Type","MSysObjects","NAME = '" & "obs" & "'")

    Dim strresult As String
    
    strresult = AddToNavGroup("Data Entry", "Query Builder", "obs", "4")
    Debug.Print strresult

End Sub

Private Sub AddHighlightRibbon()
    Dim ribbonXml As String
    
    ribbonXml = "<mso:customUI xmlns:mso=""http://schemas.microsoft.com/office/2009/07/customui"">"
    ribbonXml = ribbonXml + "  <mso:ribbon>"
    ribbonXml = ribbonXml + "    <mso:qat/>"
    ribbonXml = ribbonXml + "    <mso:tabs>"
    ribbonXml = ribbonXml + "      <mso:tab id=""highlightTab"" label=""Highlight"" insertBeforeQ=""mso:TabFormat"">"
    ribbonXml = ribbonXml + "        <mso:group id=""testGroup"" label=""Test"" autoScale=""true"">"
    ribbonXml = ribbonXml + "          <mso:button id=""highlightManualTasks"" label=""Toggle Manual Task Color"" "
    ribbonXml = ribbonXml + "imageMso=""DiagramTargetInsertClassic"" onAction=""ToggleManualTasksColor""/>"
    ribbonXml = ribbonXml + "        </mso:group>"
    ribbonXml = ribbonXml + "      </mso:tab>"
    ribbonXml = ribbonXml + "    </mso:tabs>"
    ribbonXml = ribbonXml + "  </mso:ribbon>"
    ribbonXml = ribbonXml + "</mso:customUI>"
    
    ActiveProject.SetCustomUI (ribbonXml)
End Sub



