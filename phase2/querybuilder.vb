Option Compare Database
Option Explicit

Private Sub Form_Load()
	Dim ctrl As Control
    
    For Each ctrl In Me.Controls
        If ctrl.Tag = "ControlGroupExport" Then
            ctrl.Visible = False
        End If
    Next

	Me.select_geolist.Selected(0) = True
	Me.select_year_quarter.Selected(0) = True
End Sub

Private Sub FrameRepTyp_AfterUpdate()
	Dim ctrl As Control
	If Me.FrameRepTyp = 2 Then
	    For Each ctrl In Me.Controls
	        If ctrl.Tag = "ControlGroupExport" Then
	            ctrl.Visible = True
	        End If
	    Next
	Else
	    For Each ctrl In Me.Controls
	        If ctrl.Tag = "ControlGroupExport" Then
	            ctrl.Visible = False
	        End If
	    Next
	End If
End Sub

Private Sub rep_select_qry_Click()
   
   Dim Dbs As Database
   Dim QryNew As QueryDef, QryPivot As QueryDef
   Dim CriteriaGeo As String, CriteriaQtr As String, CriteriaPer As String, CriteriaSubgp As String
   Dim CriteriaGeoTxt As String, CriteriaQtrTxt As String, CriteriaPerTxt As String, CriteriaSubgpTxt As String
   Dim StrSQL As String, StrSQLPivot As String, StrRightSQL As String
   Dim WhereStr As String
   Dim PivotTransformStr, PivotSelectStr, PivotGroupStr, PivotGroupQtr As String
   Dim PivotGroupSubgp, PivotGroupPer, PivotGroupGeo, PivotGroupCriteria, PivotFromStr, PivotPivotStr, PivotInStr As String
   Dim CtlGeo As Control, CtlQtr As Control, CtlPer As Control, CtlSubgp As Control
   Dim Itm As Variant

	' Build a list of the area selections.
	Set CtlGeo = Me![select_geolist]

	For Each Itm In CtlGeo.ItemsSelected
	    If Len(CriteriaGeo) = 0 Then
	        CriteriaGeo = CtlGeo.ItemData(Itm)
	        CriteriaGeoTxt = CtlGeo.Column(1, Itm)
	    Else
	        CriteriaGeo = CriteriaGeo & "," & CtlGeo.ItemData(Itm)
	        CriteriaGeoTxt = CriteriaGeoTxt & ", " & CtlGeo.Column(1, Itm)
	    End If
	Next Itm

	If Len(CriteriaGeo) = 0 Then
	    Itm = MsgBox("Select one or more areas from the list", 0, "Select Areas")
	    Exit Sub
	Else
	    Me!geo_txt = CriteriaGeoTxt
	End If
   
	' Build a list of the year_quarter selections.
	Set CtlQtr = Me![select_year_quarter]

	For Each Itm In CtlQtr.ItemsSelected
	    If Len(CriteriaQtr) = 0 Then
	        CriteriaQtr = CtlQtr.ItemData(Itm)
	        CriteriaQtrTxt = CtlQtr.Column(1, Itm)
	    Else
	        CriteriaQtr = CriteriaQtr & "," & CtlQtr.ItemData(Itm)
	        CriteriaQtrTxt = CriteriaQtrTxt & ", " & CtlQtr.Column(1, Itm)
	    End If
	Next Itm

	If Len(CriteriaQtr) = 0 Then
	    Itm = MsgBox("Select one or more quarters from the list", 0, "Select Year and Quarter")
	    Exit Sub
	Else
	    Me!qtr_txt = CriteriaQtrTxt
	End If

	' Build a list of the period selections.
	Set CtlPer = Me![select_period]

	For Each Itm In CtlPer.ItemsSelected
	    If Len(CriteriaPer) = 0 Then
	        CriteriaPer = CtlPer.ItemData(Itm)
	        CriteriaPerTxt = CtlPer.Column(1, Itm)
	    Else
	        CriteriaPer = CriteriaPer & "," & CtlPer.ItemData(Itm)
	        CriteriaPerTxt = CriteriaPerTxt & ", " & CtlPer.Column(1, Itm)
	    End If
	Next Itm

	If Len(CriteriaPer) = 0 Then
	    Itm = MsgBox("Select one or more periods from the list", 0, "Select Registration Period")
	    Exit Sub
	Else
	    Me!per_txt = CriteriaPerTxt
	End If

	' Build a list of the subgroup selections.
	Set CtlSubgp = Me![select_subgroup]

	For Each Itm In CtlSubgp.ItemsSelected
	    If Len(CriteriaSubgp) = 0 Then
	        CriteriaSubgp = CtlSubgp.ItemData(Itm)
	        CriteriaSubgpTxt = CtlSubgp.Column(1, Itm)
	    Else
	        CriteriaSubgp = CriteriaSubgp & "," & CtlSubgp.ItemData(Itm)
	        CriteriaSubgpTxt = CriteriaSubgpTxt & ", " & CtlSubgp.Column(1, Itm)
	    End If
	Next Itm

	If Len(CriteriaSubgp) = 0 Then
	    Itm = MsgBox("Select one or more sub groups from the list", 0, "Select Sub Groups")
	    Exit Sub
	Else
	    Me!subgp_txt = CriteriaSubgpTxt
	End If

	'Concatenate the WHERE statement used in the QUERYDEF

	WhereStr = " WHERE (((report_select_obs_dimensions.[" & Me!select_geolevel & "]) In (" & CriteriaGeo & _
	")) AND ((report_select_obs_dimensions.year_quarter_id) In (" & CriteriaQtr & _
	")) AND ((report_select_obs_dimensions.period_report) In (" & CriteriaPer & _
	")) AND ((report_select_obs_dimensions.sub_group) In (" & CriteriaSubgp & ")));"


	Set Dbs = CurrentDb()
	Set QryNew = Dbs.QueryDefs("report_select_obs_dimensions_ID")
	QryNew.sql = "SELECT art_clinic_obs_id, obs_dimensions_ID, period_report, sub_group " & _
	             "FROM report_select_obs_dimensions" & WhereStr

	'Set prog_value control to the 2nd column of the select_program control
	'(needed as parameter in following append query)

	Me.prog_value = Me.select_program.Column(2)

	'Clear and append to temp tabl the list of data elements that belong to the selected program report

	DoCmd.SetWarnings False
	DoCmd.OpenQuery ("report_levels_del")
	DoCmd.OpenQuery ("report_levels_app")
	DoCmd.OpenQuery ("obs_calc_del")
	DoCmd.OpenQuery ("report_select_obs_dimensions_ID_obs")
	DoCmd.SetWarnings True

	If Me.FrameRepTyp = 1 Then
	    ' Call the public function that calculates and appends to the obs_calc temp table
	    ' the calculated data elements
	    ' according to the calculation rules defined by concept sets
    
	    CalculateDE
    
	    ' Open report
    
	    DoCmd.OpenReport "report_levels_generic", acViewPreview

	Else
    
	    'Populate the group criteria from the option group control selected on the report_qrybuild form
    
	    If Me.FrameQtr = 1 Then
	        PivotGroupQtr = ", year_quarter_id"
	    Else
	        PivotGroupQtr = ""
	    End If
    
	    If Me.FrameSubgp = 1 Then
	        PivotGroupSubgp = ", sub_group"
	    Else
	        PivotGroupSubgp = ""
	    End If
    
	    If Me.FramePer = 1 Then
	        PivotGroupPer = ", period_report"
	    Else
	        PivotGroupPer = ""
	    End If
    
	    Select Case Me.FrameGeo
            
	        Case 1 'User selected Site level aggregation
	            PivotSelectStr = "SELECT cz.concept_ID_parent AS Region, cd.concept_ID_parent AS Zone, " & _
	                            "code_hfacility.district AS District, art_clinic_obs.hdepartment_id, code_hdepartment.hsector"
	            PivotGroupGeo = "GROUP BY cz.concept_ID_parent, cd.concept_ID_parent, " & _
	                            "code_hfacility.district, art_clinic_obs.hdepartment_id, code_hdepartment.hsector"
        
	        Case 2 'User selected District aggregation
	            PivotSelectStr = "SELECT cz.concept_ID_parent AS Region, cd.concept_ID_parent AS Zone, " & _
	                            "code_hfacility.district AS District"
	            PivotGroupGeo = "GROUP BY cz.concept_ID_parent, cd.concept_ID_parent, " & _
	                            "code_hfacility.district"
        
	        Case 3 'User selected Zonal aggregation
	            PivotSelectStr = "SELECT cz.concept_ID_parent AS Region, cd.concept_ID_parent AS Zone"
	            PivotGroupGeo = "GROUP BY cz.concept_ID_parent, cd.concept_ID_parent"
        
        
	        Case 4 'User selected Regional aggregation
	            PivotSelectStr = "SELECT concept_region.concept_ID_parent AS Nation, cz.concept_ID_parent AS Region"
	            PivotGroupGeo = "GROUP BY concept_region.concept_ID_parent, cz.concept_ID_parent"
        
	        Case 5 'User selected National aggregation
	            PivotSelectStr = "SELECT concept_region.concept_ID_parent AS Nation"
	            PivotGroupGeo = "GROUP BY concept_region.concept_ID_parent"
            
	    End Select
    
	    PivotGroupStr = PivotGroupGeo & PivotGroupQtr & PivotGroupPer & PivotGroupSubgp
    
	    'Define the elements of the Pivot SQL string
    
	    PivotTransformStr = "TRANSFORM Sum(obs.data_value) AS SumOfdata_value"
	    PivotSelectStr = PivotSelectStr & PivotGroupQtr & PivotGroupPer & PivotGroupSubgp
	    PivotFromStr = "FROM (concept AS concept_data_element INNER JOIN (((code_hfacility INNER JOIN concept AS cd ON " & _
	                    "code_hfacility.district = cd.ID) INNER JOIN concept AS cz ON " & _
	                    "cd.concept_ID_parent = cz.ID) INNER JOIN (code_hdepartment INNER JOIN " & _
	                    "(((report_select_obs_dimensions_ID INNER JOIN art_clinic_obs ON report_select_obs_dimensions_ID.art_clinic_obs_id = " & _
	                    "art_clinic_obs.ID) INNER JOIN obs ON report_select_obs_dimensions_ID.obs_dimensions_ID = " & _
	                    "obs.obs_dimensions_ID) INNER JOIN report_levels ON obs.data_element = report_levels.data_element) ON " & _
	                    "code_hdepartment.ID = art_clinic_obs.hdepartment_id) ON code_hfacility.ID = code_hdepartment.hfacility_id) ON " & _
	                    "concept_data_element.ID = obs.data_element) INNER JOIN concept AS concept_region ON " & _
	                    "cz.concept_ID_parent = concept_region.ID"
	   ' PivotFromStr = "FROM (concept AS concept_data_element INNER JOIN (((code_hfacility INNER JOIN concept AS concept_district ON " & _
	  '                  "code_hfacility.district = concept_district.ID) INNER JOIN concept AS concept_zone ON " & _
	 '                   "concept_district.concept_ID_parent = concept_zone.ID) INNER JOIN (code_hdepartment INNER JOIN " & _
	'                    "(((report_select_obs_dimensions_ID INNER JOIN art_clinic_obs ON report_select_obs_dimensions_ID.art_clinic_obs_id = " & _
	    '                "art_clinic_obs.ID) INNER JOIN obs ON report_select_obs_dimensions_ID.obs_dimensions_ID = " & _
	   '                 "obs.obs_dimensions_ID) INNER JOIN report_levels ON obs.data_element = report_levels.data_element) ON " & _
	  '                  "code_hdepartment.ID = art_clinic_obs.hdepartment_id) ON code_hfacility.ID = code_hdepartment.hfacility_id) ON " & _
	 '                   "concept_data_element.ID = obs.data_element) INNER JOIN concept AS concept_region ON " & _
	'                    "concept_zone.concept_ID_parent = concept_region.ID"
	    PivotPivotStr = "PIVOT concept_data_element.concept_name"
	    PivotInStr = "IN (" & XTabColHead & ");"
    
	'    Debug.Print PivotInStr
	'    Stop
    
	    Set Dbs = CurrentDb
	    StrSQLPivot = PivotTransformStr & Chr(10) & PivotSelectStr & Chr(10) & PivotFromStr & Chr(10) & _
	                  PivotGroupStr & Chr(10) & PivotPivotStr & Chr(10) & PivotInStr
	 '   Debug.Print StrSQLPivot
	'    Stop
	    'Set QryPivot = Dbs.QueryDefs("report_site_data")
	    'QryPivot.sql = StrSQLPivot
	    On Error Resume Next
	    Dbs.QueryDefs.Delete "report_site_data_temp"
	    On Error GoTo 0
	    Dim qdf As QueryDef
    
	    Set qdf = Dbs.CreateQueryDef("report_site_data_temp", StrSQLPivot)

	    DoCmd.OpenQuery ("report_site_data_temp")

	End If
End Sub

Private Sub select_geolevel_AfterUpdate()
	Me.select_geolist.Requery
	If IsNull(Me.select_geolist) Then
	  Me.select_geolist.Selected(0) = True
	End If
End Sub

Private Sub select_period_AfterUpdate()
    Call simulateSingleSelectForSelectYearQuarter
End Sub

Private Sub select_program_AfterUpdate()

	With Me.select_period
	    .Requery
	    .Selected(0) = True
	End With

	With Me.select_subgroup
	    .Requery
	    .Selected(0) = True
	End With

End Sub

Private Sub select_year_quarter_AfterUpdate()
    Call simulateSingleSelectForSelectYearQuarter
End Sub

Private Sub simulateSingleSelectForSelectYearQuarter()
    
    ' make sure only one quarter is selected when using cumulative period
    ' Me.select_year_quarter.MultiSelect can not be changed through code, only (staticly) in form desgn mode
    ' but only do this if the values are Quarter and Cumulative
    Dim counter As Integer
    If Me.select_period.Column(1, 0) = "Quarter" And Me.select_period.Column(1, 1) = "Cumulative" And Me.select_period.Selected(1) = True Then
        ' cumulative selected
        If Me.select_year_quarter.ItemsSelected.count > 1 Then
            For counter = Me.select_year_quarter.ItemsSelected.count To 2 Step -1
                ' loop backwards to deselect all except first quarter in list
                Me.select_year_quarter.Selected(select_year_quarter.ItemsSelected.Item(counter - 1)) = False
            Next counter
        End If
    End If

End Sub

