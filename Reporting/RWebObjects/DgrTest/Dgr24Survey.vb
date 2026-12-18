Imports System.Data.SqlClient

Public Class Dgr24Survey
    Inherits BaseClass

    Private Function GetBulan(ByVal strBulanString As String) As String
        Dim strBulan As String = String.Empty
        Select Case strBulanString
            Case "Jan"
                strBulanString = "01"
            Case "Feb"
                strBulanString = "02"
            Case "Mar"
                strBulanString = "03"
            Case "Apr"
                strBulanString = "04"
            Case "May"
                strBulanString = "05"
            Case "Jun"
                strBulanString = "06"
            Case "Jul"
                strBulanString = "07"
            Case "Aug"
                strBulanString = "08"
            Case "Sep"
                strBulanString = "09"
            Case "Oct"
                strBulanString = "10"
            Case "Nov"
                strBulanString = "11"
            Case "Dec"
                strBulanString = "12"

        End Select

        strBulan = strBulanString
        Return strBulan
    End Function

    Public Function GetDepth() As Double()
        Try
            'ARS-20120803
            Dim rep As DataRepository = Me.Repository

            If Not rep.CurrentWell.WellDefn.DGRDate Is Nothing Then
                'TODO: ubah cara convert dari string ke date. cara yang sekarang berpotensi error jika windows menggunakan format tanggal yang berbeda
                Dim strDate As String = Left(rep.CurrentWell.WellDefn.DGRDate, 11)
                Dim strBulan As String = Me.GetBulan(Mid(strDate, 4, 3))
                Dim strDGRDate As String = "'" + Right(strDate, 4) + "/" + strBulan + "/" + Left(strDate, 2) + "'"
                Dim strDGRDateBefore As String = "'" + DateAdd("d", -1, CDate(Right(strDate, 4) + "/" + strBulan + "/" + Left(strDate, 2))).ToString("yyyy/MM/dd") + "'"


                Dim dblSixAMDepth As Double = 0
                Dim dblMidnightDepth As Double = 0
                Dim dblDepth() As Double
                ReDim dblDepth(1)


                Dim sqlSixAM = <temp>
                                          Select TOP 1 Six_am_Depth from Morning_Report_Table
                                          WHERE HoleId = <%= SqlGUID(rep.CurrentWell.WellDefn.HoleId) %>
                                            And [Report_Date] = <%= strDGRDate %>
                                          ORDER BY Report_Number 
                                      </temp>.Value
                Dim dtsqlSixAM = Me.Repository.GetDataTable(sqlSixAM)
                If dtsqlSixAM.Rows.Count > 0 Then
                    dblSixAMDepth = CDbl(IIf(dtsqlSixAM.Rows(0)(0).ToString = "", 0, dtsqlSixAM.Rows(0)(0).ToString))
                End If

                Const tanda As String = "<="
                Dim sqlMidnight = <temp>
                                          Select TOP 1 (Midnight_Depth - 30) as Midnight_Depth from Morning_Report_Table
                                          WHERE HoleId = <%= SqlGUID(rep.CurrentWell.WellDefn.HoleId) %>
                                            And [Report_Date] <%= tanda %><%= strDGRDateBefore %>
                                          ORDER BY Report_Number DESC 
                                      </temp>.Value
                Dim dtMidnight = Me.Repository.GetDataTable(sqlMidnight)
                If dtMidnight.Rows.Count > 0 Then
                    dblMidnightDepth = CDbl(IIf(dtMidnight.Rows(0)(0).ToString = "", 0, dtMidnight.Rows(0)(0).ToString))
                End If

                dblDepth(0) = dblSixAMDepth
                dblDepth(1) = dblMidnightDepth

                Return dblDepth
            Else
                Return Nothing
            End If
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try




    End Function

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)


        Try
            ''Ensure to set the filterKey for parameterised datasets

            If Not wellDefn.DGRDate Is Nothing Then
                'Dim strDate As String = Left(wellDefn.DGRDate, 11)
                'Dim strBulan As String = Me.GetBulan(Mid(strDate, 4, 3))
                'Dim strDGRDate As String = "'" + Right(strDate, 4) + "/" + strBulan + "/" + Left(strDate, 2) + "'"
                'Dim dblDepth As Double = 0

                'Dim sqlDepth = <temp>
                '        SELECT TOP 1
                '         Case When (SELECT ReportPeriod FROM tblAdmin) = 0 Then Midnight_Depth Else Six_am_Depth End as Midnight_Depth 
                '        FROM Morning_Report_Table  
                '        WHERE HoleId = <%= SqlGUID(wellDefn.HoleId) %>
                '         And [Report_Date] = <%= strDGRDate %>
                '        ORDER BY Report_Number
                '      </temp>.Value

                'Dim dtDepth = Me.Repository.GetDataTable(sqlDepth)

                'dblDepth = CDbl(dtDepth.Rows(0)(0).ToString)

                Dim dblDepth() As Double
                dblDepth = GetDepth()
                Dim wellObject As WellObject = rep.CurrentWell  'ARS-20120803
                Dim plist As List(Of DatasetParameter)
                'plist = wellObject.getDepthForSurvey(rep, wellDefn.HoleId, dblDepth)
                plist = wellObject.getDepthForSurvey(dblDepth(0), dblDepth(1))
                RecordParameterList(plist)

                'YFC 20120823

                Dim sql = <temp>
                        SELECT 
                         A.Station_ID AS 'FilterKey'
                         , A.Survey_Depth 
                         , A.Inclination
                         , A.Azimuth
                         , A.TVDRT
                         , A.TVDSS
                         , A.Local_X
                         , A.Local_Y
                         , A.DLS
                         , A.Vert_Section 
                        FROM Dir_Survey_Station A 
                         Inner Join Dir_Survey_Hdr B On A.Dir_Survey_ID = B.Dir_Survey_ID 
                        WHERE B.Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
                         and B.Definitive_Survey = 1 
                         And <%= createSQLFilter("A.Station_ID") %>
                        ORDER BY A.Survey_Depth Asc
                      </temp>.Value

                Dim dt = Me.Repository.GetDataTable(sql)

                If createSQLFilter("A.Station_ID") <> "1 = 1" Then
                    'Generate default properties based on the data table schema
                    GenerateDefaultProperties(dt)

                    'loop thru and populate data for the default properties
                    LoadData(dt)

                    SetReportFormat("Survey_Depth", "0.00")
                    SetKeyOverride("Survey_Depth", "Dir_Survey_StationSurvey_Depth")
                    SetReportFormat("Inclination", "0.00")
                    SetKeyOverride("Inclination", "Dir_Survey_StationInclination")
                    SetReportFormat("Azimuth", "0.00")
                    SetKeyOverride("Azimuth", "Dir_Survey_StationAzimuth")
                    SetReportFormat("TVDRT", "0.00")
                    SetKeyOverride("TVDRT", "Dir_Survey_StationTVDRT")
                    SetReportFormat("TVDSS", "0.00")
                    SetKeyOverride("TVDSS", "Dir_Survey_StationTVDSS")
                    SetReportFormat("Local_X", "0.00")
                    SetKeyOverride("Local_X", "Dir_Survey_StationLocal_X")
                    SetReportFormat("Local_Y", "0.00")
                    SetKeyOverride("Local_Y", "Dir_Survey_StationLocal_Y")
                    SetReportFormat("DLS", "0.00")
                    SetKeyOverride("DLS", "Dir_Survey_StationDLS")
                    SetReportFormat("Vert_Section", "0.00")
                    SetKeyOverride("Vert_Section", "Dir_Survey_StationVert_Section")


                    'store the parent class name in the property
                    For Each bp As BaseProperty In PropertyList
                        bp.ParentName = InternalName
                    Next
                End If







            End If


        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)


        Try
            Dim sql = <temp>
                        SELECT Top 5 
                         A.Station_ID AS 'FilterKey'
                         , A.Survey_Depth 
                         , A.Inclination
                         , A.Azimuth
                         , A.TVDRT
                         , A.TVDSS
                         , A.Local_X
                         , A.Local_Y
                         , A.DLS
                         , A.Vert_Section 
                        FROM Dir_Survey_Station A 
                         Inner Join Dir_Survey_Hdr B On A.Dir_Survey_ID = B.Dir_Survey_ID 
                        WHERE B.Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
                         and B.Definitive_Survey = 1 
                         And <%= createSQLFilter("A.Station_ID") %>
                        ORDER BY A.Survey_Depth Asc
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)




            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Survey_Depth", "0.00")
            SetKeyOverride("Survey_Depth", "Dir_Survey_StationSurvey_Depth")
            SetReportFormat("Inclination", "0.00")
            SetKeyOverride("Inclination", "Dir_Survey_StationInclination")
            SetReportFormat("Azimuth", "0.00")
            SetKeyOverride("Azimuth", "Dir_Survey_StationAzimuth")
            SetReportFormat("TVDRT", "0.00")
            SetKeyOverride("TVDRT", "Dir_Survey_StationTVDRT")
            SetReportFormat("TVDSS", "0.00")
            SetKeyOverride("TVDSS", "Dir_Survey_StationTVDSS")
            SetReportFormat("Local_X", "0.00")
            SetKeyOverride("Local_X", "Dir_Survey_StationLocal_X")
            SetReportFormat("Local_Y", "0.00")
            SetKeyOverride("Local_Y", "Dir_Survey_StationLocal_Y")
            SetReportFormat("DLS", "0.00")
            SetKeyOverride("DLS", "Dir_Survey_StationDLS")
            SetReportFormat("Vert_Section", "0.00")
            SetKeyOverride("Vert_Section", "Dir_Survey_StationVert_Section")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next


        Catch ex As Exception
            'Throw New Exception("database error", ex)
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR Last 24 Survey"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRLast24Survey"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "DGRLast24Survey"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "View Data Last 24 Survey"
        End Get
    End Property
End Class
