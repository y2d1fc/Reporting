Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class ActualCost
    Inherits BaseClass

    Private ReadOnly TwentyFourHours As New TimeSpan(23, 59, 59)
    Private ReadOnly SixHours As New TimeSpan(5, 59, 59)
    Private Const formatDate As String = "yyyy-MM-dd hh:mm:ss"

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim datePredrillFrom As DateTime = Nothing
            Dim datePredrillTo As DateTime = Nothing

            Dim datePosdrillFrom As DateTime = Nothing
            Dim datePosdrillTo As DateTime = Nothing

            Dim b6AM As Boolean
            b6AM = False
            Dim sql6AM = <temp>
                            SELECT ReportPeriod FROM tblAdmin
                         </temp>.Value
            Dim dt6AM = Me.Repository.GetDataTable(sql6AM)
            If dt6AM.Rows.Count > 0 Then
                If Not IsDBNull(dt6AM.Rows(0)("ReportPeriod")) Then
                    If CInt(dt6AM.Rows(0)("ReportPeriod")) = 1 Then
                        b6AM = True
                    End If
                End If
            End If

            Dim sqlPreDrill = <temp>
                            SELECT a.Date_on_Location as FromDate from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
                            WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %>
                              </temp>.Value
            Dim dtPreDrill = Me.Repository.GetDataTable(sqlPreDrill)
            If dtPreDrill.Rows.Count > 0 Then
                If Not IsDBNull(dtPreDrill.Rows(0)("FromDate")) Then
                    'If Not b6AM Then
                    '    datePredrillFrom = CDate(dtPreDrill.Rows(0)("FromDate")) + TwentyFourHours
                    'Else
                    '    datePredrillFrom = CDate(dtPreDrill.Rows(0)("FromDate")) + SixHours
                    'End If

                    datePredrillFrom = CDate(dtPreDrill.Rows(0)("FromDate"))
                    datePredrillTo = datePredrillFrom.AddDays(1)
                End If
            End If

            Dim sqlPosDrill = <temp>
                            SELECT a.Date_off_Location as ToDate from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
                            WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %>
                              </temp>.Value
            Dim dtPosDrill = Me.Repository.GetDataTable(sqlPosDrill)
            If dtPosDrill.Rows.Count > 0 Then
                If Not IsDBNull(dtPosDrill.Rows(0)("ToDate")) Then
                    'If Not b6AM Then
                    '    datePosdrillFrom = CDate(dtPosDrill.Rows(0)("ToDate")) + TwentyFourHours
                    'Else
                    '    datePosdrillFrom = CDate(dtPosDrill.Rows(0)("ToDate")) + SixHours
                    'End If
                    datePosdrillFrom = CDate(dtPosDrill.Rows(0)("ToDate"))
                    datePosdrillTo = datePosdrillFrom.AddDays(1)
                End If
            End If

            Dim sql As String
            If Not b6AM Then
                sql = <temp>
                        SELECT * FROM   
                        ((SELECT CASE '<%= datePredrillFrom.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePredrillFrom.ToString(formatDate) %>') END as FromDate,  CASE '<%= datePredrillTo.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePredrillTo.ToString(formatDate) %>') END  as ToDate, 24 as Duration, PreDrilling_Cost as Cost, 'Pre-Drilling Cost' as Comment from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
                        WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %> )
                        UNION  
                        (SELECT DATEADD(hh, 0, Report_Date) AS FromDate, DATEADD(hh, 24, Report_Date) AS ToDate, 24 AS Duration, Daily_Cost as Cost, '' AS Comment FROM  Morning_Report_Table 
                        WHERE HoleID  = <%= SqlGUID(wellDefn.HoleId) %>)
                        UNION
                        (SELECT CASE '<%= datePosdrillFrom.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePosdrillFrom.ToString(formatDate) %>') END as FromDate,  CASE '<%= datePosdrillTo.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePosdrillTo.ToString(formatDate) %>') END  as ToDate, 24 as Duration, PostDrilling_Cost as Cost, 'Post-Drilling Cost' as Comment from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
                        WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %> )) A
                        WHERE NOT A.FromDate IS NULL                          
                        ORDER BY A.FromDate  
                      </temp>.Value
            Else
                sql = <temp>
                        SELECT * FROM   
                        ((SELECT CASE '<%= datePredrillFrom.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePredrillFrom.ToString(formatDate) %>') END as FromDate,  CASE '<%= datePredrillTo.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePredrillTo.ToString(formatDate) %>') END  as ToDate, 24 as Duration, PreDrilling_Cost as Cost, 'Pre-Drilling Cost' as Comment from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
                        WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %> )
                        UNION  
                        (SELECT DATEADD(hh, 6, Report_Date) AS FromDate, DATEADD(hh, 12, Report_Date) AS ToDate, 24 AS Duration, Daily_Cost as Cost, '' AS Comment FROM  Morning_Report_Table 
                        WHERE HoleID  = <%= SqlGUID(wellDefn.HoleId) %>)
                        UNION
                        (SELECT CASE '<%= datePosdrillFrom.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePosdrillFrom.ToString(formatDate) %>') END as FromDate,  CASE '<%= datePosdrillTo.ToString(formatDate) %>' WHEN '0001-01-01 12:00:00' THEN NULL ELSE CONVERT(DATETIME, '<%= datePosdrillTo.ToString(formatDate) %>') END  as ToDate, 24 as Duration, PostDrilling_Cost as Cost, 'Post-Drilling Cost' as Comment from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
                        WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %> )) A
                        WHERE NOT A.FromDate IS NULL                          
                        ORDER BY A.FromDate  
                      </temp>.Value
            End If
            

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '
            SetReportFormat("Duration", "0.0")
            SetReportFormat("Cost", "C")

            Dim durrPointer As BaseProperty = GetProperty("Duration")
            Dim cummDurationPropList As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                Dim cummDuration As Double = 0
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not durrPointer.BaseValues(i).ValueIsNull Then
                        cummDuration += CDbl(durrPointer.BaseValues(i).BaseValue)
                    End If

                    cummDurationPropList.Add(New BaseProperty.ValueObject(cummDuration, False, durrPointer.BaseValues(i).BaseKey))
                Next
            End If

            PropertyList.Add(New DoubleProperty("CummDuraion", "Cumm Duration", Me, cummDurationPropList))
            SetLookupKey("CummDuraion")
            SetReportFormat("CummDuraion", "0.0")

            Dim costPointer As BaseProperty = GetProperty("Cost")
            Dim cummCostPropList As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                Dim cummCost As Double = 0
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not costPointer.BaseValues(i).ValueIsNull Then
                        cummCost += CDbl(costPointer.BaseValues(i).BaseValue)
                    End If

                    cummCostPropList.Add(New BaseProperty.ValueObject(cummCost, False, costPointer.BaseValues(i).BaseKey))
                Next
            End If

            PropertyList.Add(New DoubleProperty("CummCost", "Cumm Cost", Me, cummCostPropList))
            SetLookupKey("CummCost")
            SetReportFormat("CummCost", "C")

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
            Return "Well_Planning_Cost"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "TDC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the actual cost"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "Actual Cost"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "ActualCost"
        End Get
    End Property
End Class
