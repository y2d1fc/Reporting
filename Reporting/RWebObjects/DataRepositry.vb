Imports System.Data.Linq.Mapping
Imports System.Collections.ObjectModel

Imports System.Data.SqlTypes
Imports System.Data.SqlClient

Public Class DataRepository

    Public ReadOnly Property CurrentWell As WellObject
        Get
            If Me.CurrentHoleId Is Nothing Then
                Return Nothing
            Else
                Dim wellObject As WellObject = Nothing
                Me.WellObjectCache.TryGetValue(Me.CurrentHoleId, wellObject)
                Return wellObject
            End If
        End Get
    End Property
    Public Property CurrentHoleId As String
    Public TableList As IEnumerable(Of MetaTable)
    Public DataObjectList As New ObservableCollection(Of Object)
    Public storeCollection As New Collection(Of DataStore)
    Public dbConnectionString As String = String.Empty
    Public Convertor As UnitConvertor
    Private _projectList As New ObservableCollection(Of Project)
    Private _currentUser As RWebUser
    Public WellObjectCache As New Dictionary(Of String, WellObject)


    Public Sub New(ByVal dbConnection As String)
        dbConnectionString = dbConnection
    End Sub

    Public Sub InitialiseRepository(ByVal usr As RWebUser)
        CurrentUser = usr
        Convertor = New UnitConvertor()
        LoadDictionaries()
        LoadProjects()


    End Sub


    Public Property CurrentUser() As RWebUser
        Get
            Return _currentUser
        End Get
        Set(ByVal value As RWebUser)
            _currentUser = value
        End Set
    End Property

    Public Property ProjectList() As ObservableCollection(Of Project)
        Get
            Return _projectList
        End Get
        Set(ByVal value As ObservableCollection(Of Project))
            _projectList = value
        End Set
    End Property



    Private Function checkWellObjectCache(ByVal well As WellDefinition) As WellObject
        Dim wellObject As WellObject = Nothing
        Me.WellObjectCache.TryGetValue(well.HoleId, wellObject)
        Return wellObject
    End Function

    Public Sub LoadReportingCategories(ByVal well As WellDefinition, Optional ByVal forceRefresh As Boolean = False)
        Me.CurrentHoleId = well.HoleId
        If forceRefresh OrElse Me.CurrentWell Is Nothing Then
            Me.WellObjectCache(well.HoleId) = New WellObject(well)
            Me.CurrentWell.BuildCategoryList(Me)
        End If

        DataObjectList.Clear()
        For Each cat As ReportCategory In CurrentWell.CategoryList
            For Each bc As BaseClass In cat.DatasetList
                DataObjectList.Add(bc)
                For Each prop As BaseProperty In bc.PropertyList
                    DataObjectList.Add(prop)
                Next
            Next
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
                Convertor.unitConversionLookupDictionary.Add(CStr(row("TableName")).ToLower + CStr(row("FieldName")).ToLower, New TableUnitConversion(row))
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
                Convertor.unitDictionary.Add(CInt(row("LU_Id")), New TableLU_Unit(row))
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
                Convertor.unitCategoryDictionary.Add(CInt(row("Unit_Cat_Id")), New TableLU_Unit_Categories(row))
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
                Convertor.unitConversionDictionary.Add(CInt(row("Unit_Id")), New TablePos_Conv(row))
            Next
        End If
        reader.Close()
        cmd.Dispose()
        conn.Close()


    End Sub



    Public Sub LoadProjects()
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        conn.Open()

        Dim SQL As String

        SQL = " SELECT  W.Project_ID,WP.Project_Name,W.Well,  W.Seq, ST.HoleID, ST.ParentHoleId,ST.WellType,ST.Sidetrack "
        SQL = SQL & "  ,location,Elevation_Code, FormationThicknessTVT, Rig_RT_Above_Datum,project_units_id, ReportPeriod, ko_depth, td_drillermd"
        SQL = SQL & " FROM "
        SQL = SQL & "  tblSideTrack ST "
        SQL = SQL & "  INNER JOIN Well_Table W ON ST.WellID = W.Seq "
        SQL = SQL & "  INNER JOIN Well_Projects WP ON W.Project_ID = WP.Project_ID "
        SQL = SQL & "  INNER JOIN Well_User_Sec "
        SQL = SQL & "  ON W.Seq = Well_User_Sec.Well_ID "
        SQL = SQL & "  left outer join LU_Well_Elevations on w.WEAuto = LU_Well_Elevations.WEAuto, tbladmin "

        SQL = SQL & " WHERE Well_User_Sec.Sec_User = " + BaseClass.SqlGUID(CurrentUser.UserId)
        SQL = SQL & "  GROUP BY WP.Project_Name,W.Well,"
        SQL = SQL & "       W.Seq , ST.HoleId, ST.ParentHoleID, ST.WellType, ST.Sidetrack, W.Project_ID,location,Elevation_Code, FormationThicknessTVT, Rig_RT_Above_Datum,project_units_id,ReportPeriod , ko_depth, td_drillermd"
        SQL = SQL & "  ORDER BY WP.Project_Name,W.Well,ST.HoleID "




        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

        Dim reader As SqlDataReader
        reader = cmd.ExecuteReader()

        Dim dt As New DataTable
        dt.Load(reader)
        If dt.Rows.Count > 0 Then


            Dim currProject As Project = Nothing

            For Each row As DataRow In dt.Rows
                If currProject Is Nothing OrElse currProject.ProjectName <> CStr(row.Item(dt.Columns("Project_Name"))) Then
                    currProject = New Project(row.Item(dt.Columns("Project_ID")).ToString, CStr(row.Item(dt.Columns("Project_Name"))))
                    Me.ProjectList.Add(currProject)
                End If

                'load well defn and any associated sidetracks
                If IsDBNull(row.Item(dt.Columns("ParentHoleID"))) Then
                    Dim wd As WellDefinition = createWellDefn(row, dt)
                    loadSideTracks(wd, dt)
                    currProject.WellDefintionList.Add(wd)
                End If

            Next
        End If

        reader.Close()
        cmd.Dispose()
        conn.Close()
    End Sub




    Private Function loadSideTracks(ByVal wd As WellDefinition, ByVal dt As DataTable) As Integer
        Dim filter As String = " ParentHoleID = " + BaseClass.SqlGUID(wd.HoleId)

        For Each row As DataRow In dt.Select(filter)
            Dim st As SideTrackDefinition = CType(createWellDefn(row, dt), SideTrackDefinition)
            st.loadParentInfo(wd)
            wd.SideTracks.Add(st)
            loadSideTracks(st, dt)
        Next
        Return 0
    End Function

    Private Function createWellDefn(ByVal row As DataRow, ByVal dt As DataTable) As WellDefinition
        'determine if well or sidetrack
        Dim wd As WellDefinition
        If IsDBNull(row.Item(dt.Columns("ParentHoleID"))) Then
            wd = New WellDefinition
        Else
            wd = New SideTrackDefinition
        End If


        If Not IsDBNull(row.Item(dt.Columns("seq"))) Then
            wd.WellId = row.Item(dt.Columns("seq")).ToString
        End If
        If Not IsDBNull(row.Item(dt.Columns("well"))) Then
            wd.WellName = CStr(row.Item(dt.Columns("well")))
        End If
        If Not IsDBNull(row.Item(dt.Columns("location"))) Then
            wd.WellLocation = CStr(row.Item(dt.Columns("location")))
        End If
        If Not IsDBNull(row.Item(dt.Columns("project_units_id"))) Then
            wd.WellUom = CStr(row.Item(dt.Columns("project_units_id")))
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
        End If
        If Not IsDBNull(row.Item(dt.Columns("holeID"))) Then
            wd.HoleId = row.Item(dt.Columns("holeID")).ToString
        End If
        If Not IsDBNull(row.Item(dt.Columns("Elevation_Code"))) Then
            wd.ElevationCode = row.Item(dt.Columns("Elevation_Code")).ToString
        End If
        If Not IsDBNull(row.Item(dt.Columns("FormationThicknessTVT"))) Then
            wd.UseThicknessTvt = CBool(row.Item(dt.Columns("FormationThicknessTVT")))
        End If
        If Not IsDBNull(row.Item(dt.Columns("Rig_RT_Above_Datum"))) Then
            wd.RigRtAboveDatum = CDbl(row.Item(dt.Columns("Rig_RT_Above_Datum")))
        End If
        If Not IsDBNull(row.Item(dt.Columns("ReportPeriod"))) Then
            wd.ReportPeriod = CInt(row.Item(dt.Columns("ReportPeriod")))
        End If

        If Not IsDBNull(row.Item(dt.Columns("WellType"))) Then
            wd.WellType = CStr(row.Item(dt.Columns("WellType")))
        End If

        If Not IsDBNull(row.Item(dt.Columns("ko_depth"))) Then
            wd.KoDepth = CDbl(row.Item(dt.Columns("ko_depth")))
        End If

        If Not IsDBNull(row.Item(dt.Columns("td_drillermd"))) Then
            wd.TdDrillerMd = CDbl(row.Item(dt.Columns("td_drillermd")))
        End If

        Return wd
    End Function




    Public Function GetWellDefintion(ByVal forWellId As String, ByVal forHoleID As String) As WellDefinition
        Dim wellDefnFound As WellDefinition = Nothing
        For Each p As Project In Me.ProjectList
            wellDefnFound = MatchWellDefintion(p.WellDefintionList, forWellId, forHoleID)
            If Not wellDefnFound Is Nothing Then
                Return wellDefnFound
            End If
        Next
        Return wellDefnFound
    End Function

    Public Function MatchWellDefintion(ByVal wdcol As Collection(Of WellDefinition), ByVal forWellId As String, ByVal forHoleID As String) As WellDefinition
        Dim wellDefnFound As WellDefinition

        If forWellId Is Nothing OrElse forHoleID Is Nothing Then Return Nothing

        For Each wd As WellDefinition In wdcol
            If wd.WellId.ToUpper = forWellId.ToUpper AndAlso wd.HoleId.ToUpper = forHoleID.ToUpper Then
                Return wd
            Else
                wellDefnFound = MatchWellDefintion(wd.SideTracks, forWellId, forHoleID)
                If Not wellDefnFound Is Nothing Then
                    Return wellDefnFound
                End If
            End If
        Next

        Return Nothing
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
        WellObjectCache.Clear()

    End Sub




End Class
