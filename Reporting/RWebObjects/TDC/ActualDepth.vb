Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class ActualDepth
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Dim sql As String
        Dim isBatchDrilling As Boolean = False
        Try
            Dim sqlWell = <temp>
                            SELECT IsBatchDrilling from Well_Table  
                            WHERE Seq  = <%= SqlGUID(wellDefn.WellId) %>
                          </temp>.Value
            Dim dtWell = Me.Repository.GetDataTable(sqlWell)
            If dtWell.Rows.Count > 0 Then
                If Not IsDBNull(dtWell.Rows(0)("IsBatchDrilling")) Then
                    isBatchDrilling = Convert.ToBoolean(dtWell.Rows(0)("IsBatchDrilling"))
                End If
            End If

            If Not isBatchDrilling Then
                'Non Batch Drilling
                sql = <temp>
                        SELECT a.FromDate, a.ToDate, a.Depth, a.Duration, a.Comment FROM
                        (SELECT HoleId, FromDate, ToDate, Depth, Duration, Comment FROM Well_Planning
                        WHERE IsActual = 1 
                        UNION
                        SELECT HoleId, DATEADD(D, 1, DATEADD(hh, 6, Report_Date)) AS FromDate, DATEADD(D, 1, DATEADD(hh, 6, Report_Date)) AS ToDate, Six_am_Depth AS Depth, 18 AS Duration, '6 AM data' AS Comment FROM  Morning_Report_Table Where Actual_6AM = 1
                        UNION
                        SELECT HoleId, DATEADD(D, 1, DATEADD(hh, 0, Report_Date)) AS FromDate, DATEADD(D, 1, DATEADD(hh, 0, Report_Date)) AS ToDate, Midnight_Depth AS Depth, 6 AS Duration, 'Midnight data' AS Comment  FROM Morning_Report_Table Where Actual_Midnite = 1
                        UNION
                        SELECT HoleId, a.Spud_Date AS FromDate, a.Spud_Date AS ToDate, 0 AS Depth, 0 AS Duration, 'Spud Date' AS Comment  FROM well_table a inner join tblsidetrack b on a.seq = b.wellid 
                        UNION
                        SELECT HoleId, a.Date_TD_Reached AS FromDate, a.Date_TD_Reached AS ToDate, Post_Drill_TD AS Depth, 0 AS Duration, 'TD Reached' AS Comment  FROM well_table a inner join tblsidetrack b on a.seq = b.wellid
                        UNION 
                        SELECT HoleId, a.Date_Finished AS FromDate, a.Date_Finished AS ToDate, Post_Drill_TD AS Depth, 0 AS Duration, 'Rig Released' AS Comment  FROM well_table a inner join tblsidetrack b on a.seq = b.wellid) a
                        WHERE a.HoleID = <%= SqlGUID(wellDefn.HoleId) %> and not a.FromDate is null 
                        ORDER BY a.FromDate, a.ToDate, a.Duration
                      </temp>.Value
            Else
                'Batch Drilling
                sql = <temp>
                        SELECT a.FromDate, a.ToDate, a.Depth, a.Duration, a.Comment FROM
                        (SELECT HoleId, FromDate, ToDate, Depth, Duration, Comment FROM Well_Planning WHERE IsActual = 1 
                        UNION
                        SELECT HoleId, DATEADD(D, 1, DATEADD(hh, 6, Report_Date)) AS FromDate, DATEADD(D, 1, DATEADD(hh, 6, Report_Date)) AS ToDate, Six_am_Depth AS Depth, 18 AS Duration, '6 AM data' AS Comment FROM  Morning_Report_Table Where Actual_6AM = 1
                        UNION
                        SELECT HoleId, DATEADD(D, 1, DATEADD(hh, 0, Report_Date)) AS FromDate, DATEADD(D, 1, DATEADD(hh, 0, Report_Date)) AS ToDate, Midnight_Depth AS Depth, 6 AS Duration, 'Midnight data' AS Comment  FROM Morning_Report_Table  Where Actual_Midnite = 1
                        UNION
                        (SELECT Top 1 a.HoleId, a.Start_Section_Date AS FromDate, a.Start_Section_Date AS ToDate, 0 AS Depth, 0 AS Duration, 'Spud Date' AS Comment  FROM Drilling_Phase a WHERE a.HoleId = <%= SqlGUID(wellDefn.HoleId) %> AND a.IsSpud = 1 ORDER BY Start_Section_Date DESC) 
                        UNION
                        (SELECT Top 1 a.HoleId, a.Start_Section_Date AS FromDate, a.Start_Section_Date AS ToDate, 0 AS Depth, 0 AS Duration, 'TD Reached' AS Comment  FROM Drilling_Phase a WHERE a.HoleId = <%= SqlGUID(wellDefn.HoleId) %> AND a.IsTdReached = 1 ORDER BY Start_Section_Date DESC)
                        UNION 
                        SELECT Top 1 a.HoleId, a.Date_Time_Rig_Released AS FromDate, a.Date_Time_Rig_Released AS ToDate, 0 AS Depth, 0 AS Duration, 'Rig Released' AS Comment  FROM Drilling_Rig a WHERE a.HoleId = <%= SqlGUID(wellDefn.HoleId) %> AND not a.Date_Time_Rig_Released is null ORDER BY Phase DESC,  Date_Time_Rig_Released DESC) a
                        WHERE a.HoleID = <%= SqlGUID(wellDefn.HoleId) %> and not a.FromDate is null 
                        ORDER BY a.FromDate, a.ToDate, a.Duration
                      </temp>.Value
            End If
            
            


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Depth", "0.0")
            SetReportFormat("Duration", "0.0")

            Dim depthPointer As BaseProperty = GetProperty("Duration")
            Dim cummDurationPropList As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                Dim cummDuration As Double = 0
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not depthPointer.BaseValues(i).ValueIsNull Then
                        cummDuration += CDbl(depthPointer.BaseValues(i).BaseValue)
                    End If

                    cummDurationPropList.Add(New BaseProperty.ValueObject(cummDuration, False, depthPointer.BaseValues(i).BaseKey))
                Next
            End If

            PropertyList.Add(New DoubleProperty("CummDuraion", "Cumm Duration", Me, cummDurationPropList))
            SetLookupKey("CummDuraion")
            SetReportFormat("CummDuraion", "0.0")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "Well_Planning"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "TDC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the actual depth"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "Actual Depth"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "ActualDepth"
        End Get
    End Property
End Class


