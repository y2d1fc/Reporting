Imports RWebObjects.Conversion
Imports System.Collections.ObjectModel
Imports System.Data.Linq.Mapping
Imports System.Data.SqlClient
Imports System.Data.SqlTypes


<CLSCompliant(True)>
Public Class DataRepository
    Public Event ClassError(ByRef sender As Object, ByRef ex As Exception)  'ARS-20121008

    Protected Overridable Sub OnClassError(ByRef sender As Object, ByRef ex As Exception)   'ARS-20121008
        RaiseEvent ClassError(sender, ex)
    End Sub

    Private Sub WellObject_ClassError(ByRef sender As Object, ByRef ex As Exception) 'ARS-20121008
        OnClassError(sender, ex)
    End Sub

    Public Sub New(ByVal dbConnection As String)
        Me.dbConnectionString = dbConnection
    End Sub

    Private _WellObjectCache As New Dictionary(Of String, WellObject)

    Public Property Convertor As UnitConvertor
    Public Property CurrentHoleId As String
    Public ReadOnly Property CurrentWell As WellObject
        Get
            If Me.CurrentHoleId Is Nothing Then
                Return Nothing
            Else
                Dim wellObject As WellObject = Nothing
                _WellObjectCache.TryGetValue(Me.CurrentHoleId, wellObject)
                Return wellObject
            End If
        End Get
    End Property
    Public Property CurrentUser As RWebUser
    Public Property DataObjectList As New ObservableCollection(Of Object)
    Public Property dbConnectionString As String = String.Empty
    Public Property ProjectList As New ObservableCollection(Of Project)
    Public Property WordApplication As Object = CreateObject("Word.Application")

    'Public Property CategoryTemplate As String


    Public Sub InitialiseRepository(ByVal usr As RWebUser)
        Me.CurrentUser = usr
        Me.Convertor = New UnitConvertor()
        Me.LoadDictionaries()
        Me.LoadProjects()
    End Sub

    Private Function checkWellObjectCache(ByVal well As WellDefinition) As WellObject
        Dim wellObject As WellObject = Nothing
        _WellObjectCache.TryGetValue(well.HoleId, wellObject)
        Return wellObject
    End Function

    Public Sub AddWellObjectCache(ByVal well As WellDefinition)
        _WellObjectCache(well.HoleId) = New WellObject(well)
        AddHandler _WellObjectCache(well.HoleId).ClassError, AddressOf Me.WellObject_ClassError 'ARS-20121008

        Me.CurrentWell.BuildCategoryList(Me)
    End Sub

    ''Add YFC 20230516
    'Private Sub TreeCategoryReport(ByVal ReportCategoryList As List(Of ReportCategory))
    '    For Each cat As ReportCategory In ReportCategoryList
    '        If cat IsNot Nothing Then   'ARS-20121008
    '            If cat.DatasetReportCategoryList IsNot Nothing Then
    '                TreeCategoryReport(cat.DatasetReportCategoryList)
    '            Else
    '                For Each bc As BaseClass In cat.DatasetList
    '                    DataObjectList.Add(bc)
    '                    For Each prop As BaseProperty In bc.PropertyList
    '                        DataObjectList.Add(prop)
    '                    Next
    '                Next
    '            End If
    '        End If
    '    Next
    'End Sub

    Public Sub PopulateCategories(ByVal well As WellDefinition, Optional ByVal forceRefresh As Boolean = False)
        Me.CurrentHoleId = well.HoleId
        If forceRefresh OrElse Me.CurrentWell Is Nothing Then
            _WellObjectCache(well.HoleId) = New WellObject(well)
            AddHandler _WellObjectCache(well.HoleId).ClassError, AddressOf Me.WellObject_ClassError 'ARS-20121008

            Me.CurrentWell.BuildCategoryList(Me)
        End If

        DataObjectList.Clear()
        'TreeCategoryReport(CurrentWell.CategoryList)

        For Each cat As ReportCategory In CurrentWell.CategoryList
            If cat IsNot Nothing Then   'ARS-20121008
                For Each bc As BaseClass In cat.DatasetList
                    DataObjectList.Add(bc)
                    For Each prop As BaseProperty In bc.PropertyList
                        DataObjectList.Add(prop)
                    Next
                Next
            End If
        Next


    End Sub

    Public Sub LoadDictionaries()
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        conn.Open()

        Dim sql As String
        sql = String.Format("select * from tbl_Unit_Conversions")

        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(sql, conn)

        Dim reader As SqlDataReader
        reader = cmd.ExecuteReader()

        Dim dt As New DataTable
        dt.Load(reader)
        If dt.Rows.Count > 0 Then
            For Each row As DataRow In dt.Rows
                Convertor.unitConversionLookupDictionary.Add(CStr(BaseClass.CToString(row("TableName"))).ToLower + CStr(BaseClass.CToString(row("FieldName"))).ToLower, New TableUnitConversion(row))
            Next
        End If

        reader.Close()

        sql = String.Format("select * from lu_units")
        cmd = New SqlClient.SqlCommand(sql, conn)
        reader = cmd.ExecuteReader()
        dt = New DataTable
        dt.Load(reader)
        If dt.Rows.Count > 0 Then
            For Each row As DataRow In dt.Rows
                Convertor.unitDictionary.Add(CInt(BaseClass.CToInteger(row("LU_Id"))), New TableLU_Unit(row))
            Next
        End If
        reader.Close()

        sql = String.Format("select * from lu_unit_categories")
        cmd = New SqlClient.SqlCommand(sql, conn)
        reader = cmd.ExecuteReader()
        dt = New DataTable
        dt.Load(reader)
        If dt.Rows.Count > 0 Then
            For Each row As DataRow In dt.Rows
                Convertor.unitCategoryDictionary.Add(CInt(BaseClass.CToInteger(row("Unit_Cat_Id"))), New TableLU_Unit_Categories(row))
            Next
        End If
        reader.Close()


        sql = String.Format("select * from Posc_Conv")
        cmd = New SqlClient.SqlCommand(sql, conn)
        reader = cmd.ExecuteReader()
        dt = New DataTable
        dt.Load(reader)
        If dt.Rows.Count > 0 Then
            For Each row As DataRow In dt.Rows
                Convertor.unitConversionDictionary.Add(CInt(BaseClass.CToInteger(row("Unit_Id"))), New TablePos_Conv(row))
            Next
        End If
        reader.Close()
        cmd.Dispose()
        conn.Close()


    End Sub



    Public Sub LoadProjects()
        Dim sql = <temp>
                SELECT  
                    W.Project_ID,
                    WP.Project_Name,
                    W.Well,  
                    W.Seq, 
                    ST.HoleID, 
                    ST.ParentHoleId,
                    ST.WellType,
                    ST.Sidetrack,
                    location,
                    Elevation_Code, 
                    FormationThicknessTVT, 
                    Rig_RT_Above_Datum,
                    project_units_id, 
                    ReportPeriod, 
                    ko_depth, 
                    td_drillermd
                FROM 
                    tblSideTrack AS ST 
                    INNER JOIN Well_Table AS W ON ST.WellID = W.Seq 
                    INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID 
                    INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID 
                    LEFT OUTER JOIN LU_Well_Elevations ON W.WEAuto = LU_Well_Elevations.WEAuto, 
                    tbladmin 
                WHERE Well_User_Sec.Sec_User = <%= BaseClass.SqlGUID(CurrentUser.UserId) %>
                GROUP BY 
                    WP.Project_Name,
                    W.Well,
                    W.Seq,
                    ST.HoleId, 
                    ST.ParentHoleID, 
                    ST.WellType, 
                    ST.Sidetrack, 
                    W.Project_ID,
                    location,
                    Elevation_Code, 
                    FormationThicknessTVT, 
                    Rig_RT_Above_Datum,
                    project_units_id,
                    ReportPeriod, 
                    ko_depth, 
                    td_drillermd
                ORDER BY 
                    WP.Project_Name,
                    W.Well,
                    ST.HoleID
              </temp>.Value

        Using conn = New SqlClient.SqlConnection(dbConnectionString)
            conn.Open()
            Using cmd = New SqlClient.SqlCommand(sql, conn)
                Using reader = cmd.ExecuteReader()

                    Dim dt = New DataTable()
                    dt.Load(reader)
                    If dt.Rows.Count > 0 Then


                        Dim currProject As Project = Nothing
                        Me.ProjectList = New ObservableCollection(Of Project) 'YFC 20211029

                        For Each row As DataRow In dt.Rows
                            Dim projectId = row.Item(dt.Columns("Project_ID")).ToString()
                            Dim projectName = CStr(BaseClass.CToString(row.Item(dt.Columns("Project_Name"))))

                            If currProject Is Nothing OrElse currProject.ProjectName <> projectName Then
                                currProject = New Project(projectId, projectName)
                                Me.ProjectList.Add(currProject)
                            End If

                            'load well defn and any associated sidetracks
                            If IsDBNull(row.Item(dt.Columns("ParentHoleID"))) Then
                                Dim wd As WellDefinition = CreateWellDefinition(row, dt)
                                LoadSideTracks(wd, dt)
                                currProject.WellDefintionList.Add(wd)
                            End If

                        Next
                    End If

                End Using
            End Using
        End Using
    End Sub

    Private Sub LoadSideTracks(ByVal wd As WellDefinition, ByVal dt As DataTable)
        Dim filter As String = " ParentHoleID = " + BaseClass.SqlGUID(wd.HoleId)

        For Each row As DataRow In dt.Select(filter)
            Dim st = CType(CreateWellDefinition(row, dt), SideTrackDefinition)
            st.loadParentInfo(wd)
            wd.SideTracks.Add(st)
            LoadSideTracks(st, dt)
        Next
    End Sub

    Private Function CreateWellDefinition(ByVal row As DataRow, ByVal dt As DataTable) As WellDefinition
        'determine if well or sidetrack
        Dim wd As WellDefinition

        If IsDBNull(row.Item(dt.Columns("ParentHoleID"))) Then
            wd = New WellDefinition()
        Else
            wd = New SideTrackDefinition()
        End If

        wd.WellId = SafeToString(row.Item("seq"))
        wd.WellName = SafeToString(row.Item("well"))
        wd.WellLocation = SafeToString(row.Item("location"))
        wd.WellUom = SafeToString(row.Item("project_units_id"))
        Select Case wd.WellUom
            Case "CustomUnits_Id"
                wd.WellUomType = UnitConvertor.UnitMeasurmentType.Custom
            Case "ImperialUnits_Id"
                wd.WellUomType = UnitConvertor.UnitMeasurmentType.Imperial
            Case "MetricUnits_Id"
                wd.WellUomType = UnitConvertor.UnitMeasurmentType.Metric
            Case "API_Units_Id"
                wd.WellUomType = UnitConvertor.UnitMeasurmentType.API
            Case Else
                wd.WellUomType = UnitConvertor.UnitMeasurmentType.Internal
        End Select

        wd.HoleId = SafeToString(row.Item("holeID"))
        wd.ElevationCode = SafeToString(row.Item("Elevation_Code"))
        wd.UseThicknessTvt = CNBool(row.Item("FormationThicknessTVT")).GetValueOrDefault(False)
        wd.RigRtAboveDatum = CNDbl(row.Item("Rig_RT_Above_Datum")).GetValueOrDefault(0.0)
        wd.ReportPeriod = CNInt(row.Item("ReportPeriod")).GetValueOrDefault(0)
        wd.WellType = SafeToString(row.Item("WellType"))
        wd.KoDepth = CNDbl(row.Item("ko_depth")).GetValueOrDefault(0.0)
        wd.TdDrillerMd = CNDbl(row.Item("td_drillermd")).GetValueOrDefault(0.0)

        'wd.DGRDate = "kurang ajar"

        ''YFC 20150311
        'wd.CategoryTemplate = CategoryTemplate


        Return wd
    End Function


    Public Function GetDays(ByVal pStartDate As DateTime, ByVal pEndDate As DateTime) As Double
        Dim dblSecond As Double
        Dim dblHours As Double
        Dim dblDays As Double

        'dblSecond = (pEndDate - pStartDate).TotalDays
        'dblSecond = DateDiff(DateInterval.Second, pStartDate, pEndDate)
        'dblHours = dblSecond / 3600
        dblDays = (pEndDate - pStartDate).TotalDays ' dblHours / 24

        getDays = dblDays
    End Function

    Public Function GetWellDefinition(ByVal forWellId As String, ByVal forHoleID As String) As WellDefinition
        Dim wellDefnFound As WellDefinition = Nothing
        'Add YFC 20120812
        'Dim i As Integer = 0
        For Each p As Project In Me.ProjectList
            'p.WellDefintionList(i).DGRDate = Nothing
            wellDefnFound = DataRepository.MatchWellDefinition(p.WellDefintionList, forWellId, forHoleID)
            If wellDefnFound IsNot Nothing Then
                Return wellDefnFound
            End If
            'i += 1
        Next
        Return wellDefnFound
    End Function

    Private Shared Function MatchWellDefinition(ByVal wdcol As IEnumerable(Of WellDefinition), ByVal forWellId As String, ByVal forHoleID As String) As WellDefinition
        If forWellId Is Nothing OrElse forHoleID Is Nothing Then Return Nothing

        Return Aggregate wellDefinition In wdcol
               Select found = DataRepository.MatchSelfAndDescendants(wellDefinition, forWellId, forHoleID)
               Where found IsNot Nothing
               Into FirstOrDefault()
    End Function

    Private Shared Function MatchSelfAndDescendants(ByVal wellDefinition As WellDefinition, ByVal forWellId As String, ByVal forHoleId As String) As WellDefinition
        Return Aggregate descendant In wellDefinition.SelfAndDescendants()
               Where descendant.WellId.ToUpper() = forWellId.ToUpper() AndAlso descendant.HoleId.ToUpper() = forHoleId.ToUpper()
               Into found = FirstOrDefault()
    End Function

    Public Function ValidateUser(ByVal userName As String, ByVal password As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        conn.Open()

        Dim SQL As String

        SQL = " SELECT  * from tblSecurity_User  Where lower(sec_UserName) = " & BaseClass.SqlGUID(userName.ToLower)

        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

        Dim reader As SqlDataReader
        reader = cmd.ExecuteReader()

        Dim dt As New DataTable
        dt.Load(reader)

        reader.Close()
        cmd.Dispose()
        conn.Close()

        Return dt
    End Function

    Public Sub RefreshDataStores()
        _WellObjectCache.Clear()
    End Sub

    Function GetDataTable(ByVal sql As String) As DataTable
        Dim dataTable = New DataTable()
        Using conn = New SqlClient.SqlConnection(Me.dbConnectionString)
            conn.Open()
            Using cmd = New SqlClient.SqlCommand(sql, conn)
                Using reader = cmd.ExecuteReader()
                    dataTable.Load(reader)
                    Return dataTable
                End Using
            End Using
        End Using
    End Function

    Public Function GetParentWell(ByVal dtSource As DataTable, ByVal dtHasil As DataTable, ByVal internalName As String) As DataTable
        Dim HoleId As String = String.Empty
        Dim WellId As String = String.Empty
        Dim WellType As String
        Dim CountSideTrack As Integer
        Dim sql As String = String.Empty

        'Dim dtHasil As DataTable = createDT()
        If dtSource.Rows.Count > 0 Then
            For intI As Integer = 0 To dtSource.Rows.Count - 1
                If internalName.EndsWith("CrossTab") Then
                    WellType = dtSource.Rows(intI)("Well").ToString.Trim() ' String.Empty
                Else
                    WellType = String.Empty
                End If


                If CBool(dtSource.Rows(intI)("Sidetrack")) = True Then
                    WellId = dtSource.Rows(intI)("WellID").ToString()
                    sql = <temp>
                            select 
                                Count(Parent.Sidetrack) AS Count
                            from tblSideTrack Parent 
                                inner join Well_Table ParentWell ON ParentWell."Seq" = Parent."WellID"  
                            where Parent.WellID = <%= BaseClass.SqlGUID(WellId) %>
                          </temp>.Value

                    Dim dtCountSideTrack = GetDataTable(sql)
                    If dtCountSideTrack.Rows.Count > 0 Then
                        CountSideTrack = CInt(dtCountSideTrack.Rows(0)("Count"))
                        HoleId = dtSource.Rows(intI)("ParentHoleId").ToString()
                        If internalName.EndsWith("CrossTab") Then
                            WellType = dtSource.Rows(intI)("Well").ToString.Trim() ' String.Empty
                        Else
                            WellType = String.Empty
                        End If

                        For intJ As Integer = 0 To CountSideTrack - 1
                            sql = <temp>
                            select 
                                Case Parent.Sidetrack When 0 Then  ParentWell.Well Else Parent.WellType end as WellType
                                , Parent.ParentHoleId
                            from tblSideTrack Parent 
                                inner join Well_Table ParentWell ON ParentWell."Seq" = Parent."WellID"  
                            where Parent.HoleId = <%= BaseClass.SqlGUID(HoleId) %>
                                  </temp>.Value

                            Dim dtSideTrack = GetDataTable(sql)
                            If dtSideTrack.Rows.Count > 0 Then
                                If internalName.EndsWith("CrossTab") Then
                                    WellType = dtSideTrack.Rows(0)("WellType").ToString() + "|" + WellType
                                Else
                                    WellType = dtSideTrack.Rows(0)("WellType").ToString() + " " + WellType
                                End If
                                If dtSideTrack.Rows(0)("ParentHoleId") Is DBNull.Value Then
                                    HoleId = "00000000-0000-0000-0000-000000000000"
                                Else
                                    HoleId = dtSideTrack.Rows(intJ)("ParentHoleId").ToString()
                                End If
                            End If
                        Next
                    End If

                    'If WellType <> String.Empty Then
                    '    WellType = Mid(WellType, 1, Len(WellType) - 1)
                    'End If
                End If

                Select Case internalName
                    Case "LessonByCategoryCrossTab"
                        dtHasil = LessonLearnByCategoryCrossTab.addRow(intI, dtSource, dtHasil, WellType)
                    Case "LessonByFormationCrossTab"
                        dtHasil = LessonLearnByFormationCrossTab.addRow(intI, dtSource, dtHasil, WellType)
                    Case "LessonLearnedByFormation"
                        dtHasil = LessonLearnFormationMultiWell.addRow(intI, dtSource, dtHasil, WellType)
                    Case "LessonLearnedByCategory"
                        dtHasil = LessonLearnMultiWell.addRow(intI, dtSource, dtHasil, WellType)
                    Case "LinkedDocuments"
                        dtHasil = LinkedDocumentsMultiWell.addRow(intI, dtSource, dtHasil, WellType)
                End Select
            Next
        End If

        Return dtHasil

    End Function

    Private Function GetCalcEMW(ByVal pDepth As Double, ByVal pRTDatum As Double, ByVal pValue As Double) As Double
        Const CSI As Double = 0.3048
        Const CPressure1 As Double = 6894.76
        Const CPressure2 As Double = 0.052
        Const CUnits As Double = 119.826

        Dim result As Double
        pDepth = pDepth / CSI
        pDepth = pDepth + (pRTDatum / CSI)

        pValue = pValue / CPressure1
        result = pValue / (pDepth * CPressure2)
        result = result * CUnits

        Return result
    End Function

    Public Sub PropertyCalcEMW(ByVal dt As DataTable, ByVal rt As Double, ByVal pretestDepth As BaseProperty, ByRef EMWFSIPList As List(Of BaseProperty.ValueObject), ByRef EMWHAList As List(Of BaseProperty.ValueObject), ByRef EMWHAUnitsList As List(Of BaseProperty.ValueObject), ByRef EMWHBList As List(Of BaseProperty.ValueObject), ByRef EMWHBUnitsList As List(Of BaseProperty.ValueObject), ByRef EMWInitialFormationList As List(Of BaseProperty.ValueObject), ByRef EMWFormation1List As List(Of BaseProperty.ValueObject), ByRef EMWFormation2List As List(Of BaseProperty.ValueObject), ByRef baseClass As RWebObjects.BaseClass, ByRef PropertyList As List(Of BaseProperty))
        Dim dblResult As Double?
        Dim i As Integer = 0
        If dt.Rows.Count > 0 Then
            For Each vo As BaseProperty.ValueObject In pretestDepth.BaseValues
                If Not vo.BaseValue Is Nothing Then
                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("FSIP_psia")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("FSIP_psia")))
                    End If
                    EMWFSIPList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("Hydrostatic_After_psia")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_After_psia")))
                    End If
                    EMWHAList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("Hydrostatic_After_psig")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_After_psig")))
                    End If
                    EMWHAUnitsList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("Hydrostatic_before_psia")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_before_psia")))
                    End If
                    EMWHBList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("Hydrostatic_Before_psig")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_Before_psig")))
                    End If
                    EMWHBUnitsList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("ISIP_psia")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("ISIP_psia")))
                    End If
                    EMWInitialFormationList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("RepeateFormationPressure1")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("RepeateFormationPressure1")))
                    End If
                    EMWFormation1List.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    dblResult = Nothing
                    If Not IsDBNull(dt.Rows(i)("RepeateFormationPressure2")) Then
                        dblResult = GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("RepeateFormationPressure2")))
                    End If
                    EMWFormation2List.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

                    i += 1
                End If
            Next

            PropertyList.Add(New DoubleProperty("EMWFSIP", "EMW FSIP", baseClass, EMWFSIPList))
            baseClass.SetKeyOverride("EMWFSIP", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWHA", "EMW HA", baseClass, EMWHAList))
            baseClass.SetKeyOverride("EMWHA", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWHAUnits", "EMW HA Units", baseClass, EMWHAUnitsList))
            baseClass.SetKeyOverride("EMWHAUnits", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWHB", "EMW HB", baseClass, EMWHBList))
            baseClass.SetKeyOverride("EMWHB", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWHBUnits", "EMW HB Units", baseClass, EMWHBUnitsList))
            baseClass.SetKeyOverride("EMWHBUnits", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWInitialFormation", "EMW Initial Formation", baseClass, EMWInitialFormationList))
            baseClass.SetKeyOverride("EMWInitialFormation", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWRepeatFormation1", "EMW Repeat Formation 1", baseClass, EMWFormation1List))
            baseClass.SetKeyOverride("EMWRepeatFormation1", "MUD_DATAMudWeight")

            PropertyList.Add(New DoubleProperty("EMWRepeatFormation2", "EMW Repeat Formation 2", baseClass, EMWFormation2List))
            baseClass.SetKeyOverride("EMWRepeatFormation2", "MUD_DATAMudWeight")
        End If
    End Sub



    'YFC 20260210 == Add method to get gas data by category
    'DgrGasSummary => DgrGasSummary, DgrGasSummaryBackgroundOnly, DgrGasSummaryOther, DgrGasSummaryPeakOnly
    'DgrGasInorganicSummary => DgrGasInorganicSummary, DgrGasInorganicSummaryBackgroundOnly, DgrGasInorganicSummaryOther, DgrGasInorganicSummaryPeakOnly
    'DgrInorganicCO2
    'DgrInorganicH2S
    'DgrInorganicHe
    'DgrInorganicH2
    'DgrInorganicArgon
    'DgrInorganicO2
    'DgrInorganicN2

    Public Function GetGasSummary(ByVal pRepository As DataRepository, ByVal pFilter As String, ByVal pGasType As String) As DataTable
        Dim sql As String
        sql = String.Empty
        If pGasType = "DgrGasSummary" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        ISNULL(Total_Gas, 0) AS Total_Gas,
                        C1,
                        C2,
                        C3,
                        iC4,
                        nC4,
                        (ISNULL(ic5,0) + ISNULL(nC5,0)) AS 'C5',
                        iC5,
                        nC5,
                        (ISNULL(C1,0) + ISNULL(C2,0)) / NULLIF(ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0),0) AS 'BH',
                        (ISNULL(C2,0) + ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0))/NULLIF(ISNULL(C1,0) + ISNULL(C2,0) + ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0),0) * 100 AS 'WH',
                        (ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0))/ NULLIF(ISNULL(C3,0),0) AS 'CH', 
                        (ISNULL(c1,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C1_Percent', 
                        (ISNULL(c2,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C2_Percent', 
                        (ISNULL(c3,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C3_Percent', 
                        ((ISNULL(iC4,0) + ISNULL(nC4,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C4_Percent', 
                        ((ISNULL(iC5,0) + ISNULL(nC5,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C5_Percent', 
                        ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0) AS 'Row_Total', 
                        MinGas,
                        MaxGas,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        (ISNULL(MaxGas,0) / 50) AS 'Percentage', 
                        Total_Gas as Total_Gas_BG,
                        Total_Gas as PK_BG, 
                        b.Mud_Weight,
                        b.ECD_TD,
                        MinC1,
                        MaxC1,
                        MinC2,
                        MaxC2,
                        MinC3,
                        MaxC3, 
                        Min_iC4,
                        Max_iC4,
                        Min_nC4,
                        Max_nC4,
                        Min_iC5,
                        Max_iC5,
                        Min_nC5,
                        Max_nC5,
                        a.Remarks
                    FROM 
                        Gas_Table a 
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                </temp>.Value

        ElseIf pGasType = "DgrGasInorganicSummary" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        CO2,
                        MinCO2,
                        MaxCO2,
                        H2S,
                        MinH2S,
                        MaxH2S,
                        He,
                        H2,
                        Argon,
                        O2,
                        N2,
                        MinHe,
                        MinH2,
                        MinArgon,
                        MinO2,
                        MinN2,
                        MaxHe,
                        MaxH2,
                        MaxArgon,
                        MaxO2,
                        MaxN2,
                        ISNULL(O2,0)/NULLIF(ISNULL(N2,0),0) as O2_N2
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicCO2" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        CO2 as 'Avg',
                        MinCO2 as 'Min',
                        MaxCO2 as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicH2S" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        H2S as 'Avg',
                        MinH2S as 'Min',
                        MaxH2S as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicHe" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        He as 'Avg',
                        MinHe as 'Min',
                        MaxHe as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicH2" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        H2 as 'Avg',
                        MinH2 as 'Min',
                        MaxH2 as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicArgon" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        Argon as 'Avg',
                        MinArgon as 'Min',
                        MaxArgon as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicO2" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                        ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        O2 as 'Avg',
                        MinO2 as 'Min',
                        MaxO2 as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value

        ElseIf pGasType = "DgrInorganicN2" Then
            sql = <temp>
                    SELECT  
                        a.MRAuto AS 'FilterKey',
                        b.Report_Date,
                        a.Gas_Type, 
                        Gas_Description,
                        ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
                       ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
                        'N/A' as FormationName,
                        Gas_Bottom_Depth - Gas_Top_Depth as Thickness,
                        a.Remarks,
                        N2 as 'Avg',
                        MinN2 as 'Min',
                        MaxN2 as 'Max'
                    FROM 
                        Gas_Table  a
                        INNER JOIN Morning_Report_Table b ON a.MRAuto = b.MRAuto 
                        INNER JOIN Gas_Types c ON a.Gas_Type = c.Gas_Type 
                    WHERE 
                        <%= pFilter %> 
                    ORDER BY 
                        a.Gas_Type,
                        a.Gas_Top_Depth
                    </temp>.Value


        End If
        

        Dim dt = pRepository.GetDataTable(sql)

        Return dt
    End Function
    
End Class
