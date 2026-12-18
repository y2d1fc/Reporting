Imports System.Data.SqlClient
Imports System.ComponentModel
Imports System.Collections.ObjectModel

<CLSCompliant(True)>
Public Class WellDefinition
    Implements INotifyPropertyChanged

    Public Sub New()
    End Sub

    Public Property DGRParameterList As List(Of DatasetParameter)
    Public Property ElevationCode As String
    Public Property HoleId As String
    Public Property KoDepth As Double
    Public Property RigRtAboveDatum As Double
    Public Property ReportPeriod As Integer
    Public Property SideTracks As New Collection(Of WellDefinition)
    Public Property TdDrillerMd As Double
    Public Property UseThicknessTvt As Boolean
    Public Property WellId As String
    Public Property WellLocation As String
    Public Property WellName As String
    Public Property WellType As String
    Public Property WellUom As String
    Public Property WellUomType As UnitConvertor.UnitMeasurmentType
    Public Property DGRDate As String
    Public Property DGRDateKey As String 'Parameter Key Date DGR YFC 20130107
    'Public Property ReportVersion As String 'YFC 20130522
    Public Property DepthFrom As Double 'For Interval In For Cutting Description Property YFC 20201005
    Public Property DepthTo As Double 'For Interval Out For Cutting Description Property YFC 20201005

    Public Property DGRHide As List(Of DGRHideProperty)
    Public Property QueryLessonLearned As String

    Public Property HoleIdMulti As New ObservableCollection(Of String)
    Public Property WellNameMulti As New ObservableCollection(Of String)
    Public Property CategoryTemplate As String
    Public Property MultiWellFromRWEB5 As String

    ''Public Property FirstParameterMultiWell As Boolean 'Add YFC Flag Untuk Parameter Multi Well First

    ''YFC 20150311 -- Add Property Untuk Category Group Untuk Template
    'Public Property CategoryTemplate As String




    Public Sub LoadDailyGeologicalReportParameters(ByVal repository As DataRepository)
        If DGRParameterList IsNot Nothing Then
            'JIka sudah ada isinya maka di clear kemudian diisi ulang lagi dengan parameter baru
            DGRParameterList.Clear()
            'DGRParameterList = New List(Of DatasetParameter)
            'Exit Sub
        Else
            DGRParameterList = New List(Of DatasetParameter)
        End If

        Dim sql = <temp>
                    SELECT 
                        MRAuto AS 'ParameterKey', 
                        Report_Date, 
                        Report_Number, 
                        Midnight_Depth, 
                        Six_am_Depth, 
                        MRAuto
                    FROM 
                        Morning_Report_Table
                    WHERE 
                        HoleId = <%= BaseClass.SqlGUID(Me.HoleId) %>
                    ORDER BY 
                        Report_Number</temp>.Value

        Try
            Using conn = New SqlClient.SqlConnection(repository.dbConnectionString)
                conn.Open()
                Using cmd = New SqlClient.SqlCommand(sql, conn)
                    Using reader = cmd.ExecuteReader()

                        Dim dt = New DataTable()
                        dt.Load(reader)

                        If dt.Rows.Count > 0 Then
                            For Each row As DataRow In dt.Rows
                                Dim desc As String = String.Empty

                                If Not IsDBNull(row.Item("Report_Date")) Then
                                    desc = DirectCast(row.Item("Report_Date"), Date).ToString("dd-MMM-yyyy")
                                End If
                                If Not IsDBNull(row.Item("Report_Number")) Then
                                    desc += " #" & CDbl(row.Item("Report_Number"))
                                End If

                                Dim umType As UnitConvertor.UnitMeasurmentType


                                Select Case Me.WellUom
                                    Case "CustomUnits_Id"
                                        umType = UnitConvertor.UnitMeasurmentType.Custom
                                    Case "ImperialUnits_Id"
                                        umType = UnitConvertor.UnitMeasurmentType.Imperial
                                    Case "MetricUnits_Id"
                                        umType = UnitConvertor.UnitMeasurmentType.Metric
                                    Case "API_Units_Id"
                                        umType = UnitConvertor.UnitMeasurmentType.API
                                End Select

                                If Not IsDBNull(row.Item("Midnight_Depth")) Then
                                    Dim newVal As Double
                                    Dim lbl As String
                                    repository.Convertor.GetValue("Morning_Report_TableMidnight_Depth", CDbl(row.Item("Midnight_Depth")), umType, newVal)
                                    lbl = repository.Convertor.GetLabel("Morning_Report_TableMidnight_Depth", umType)

                                    desc += " @ " + newVal.ToString("0.0") + lbl
                                End If
                                DGRParameterList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, desc))
                            Next
                            'by default select the last DGR Report
                            If DGRParameterList.Count > 0 Then
                                DGRParameterList(DGRParameterList.Count - 1).Include = True
                            End If
                        End If

                    End Using
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("Database error: " & ex.Message, ex)
        End Try
    End Sub

    Public Function SelfAndDescendants() As IEnumerable(Of WellDefinition)
        Dim self = {Me}
        Dim descendants = From sidetrack In Me.SideTracks
                          From descendant In sidetrack.SelfAndDescendants()
                          Select descendant

        Return Enumerable.Concat(self, descendants)
    End Function

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
