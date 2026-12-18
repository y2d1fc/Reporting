Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class BatchDrillingPhase
    Inherits BaseClass

    Private Const formatPembandingDate As String = "yyyy-MM-dd hh:mm"

    Private Function Get6AmDepthDate(ByVal reportPeriod As Integer, ByVal reportDate As DateTime) As DateTime
        Dim result As DateTime
        If reportPeriod = 0 Then
            result = New DateTime(reportDate.Year, reportDate.Month, reportDate.Day, 23, 59, 59)
        Else
            result = New DateTime(reportDate.Year, reportDate.Month, reportDate.Day, 5, 59, 59)
        End If

        Return result
    End Function

    Private ReadOnly TwentyFourHours As New TimeSpan(23, 59, 59)
    Private ReadOnly SixHours As New TimeSpan(5, 59, 59)

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            'Dim sqlDrillingPhase = <temp>
            '                            select 
            '                                DPAuto 
            '                            from Drilling_Phase 
            '                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> 
            '                                and not end_section_date is null 
            '                            order by Phase, start_section_date
            '                       </temp>.Value

            'Dim dtDrillingPhase = Me.Repository.GetDataTable(sqlDrillingPhase)



            Dim sql = <temp>
                        select c.HoleID As 'FilterKey', Phase, Well_Section, Start_Section_Date, End_Section_Date, Comments, IsSpud, IsTdReached 
                            from Well_Table a 
                                inner join tblSideTrack b on a.seq = b.wellID 
                                inner join Drilling_Phase c on b.holeid = c.holeid 
                        where c.HoleID = <%= SqlGUID(wellDefn.HoleId) %> and IsBatchDrilling = 1
                        order by c.Phase, c.Start_Section_Date
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Get Predrilling dan Postdrilling
            'Dim sqlPostPre = <temp>
            '            select c.HoleID As 'FilterKey', a.PreDrilling_Cost, a.PostDrilling_Cost
            '                from Well_Table a 
            '                    inner join tblSideTrack b on a.seq = b.wellID 
            '                    inner join Drilling_Phase c on b.holeid = c.holeid 
            '            where c.HoleID = <%= SqlGUID(wellDefn.HoleId) %> and IsBatchDrilling = 1
            '            order by c.Phase, c.Start_Section_Date, c.End_Section_Date
            '          </temp>.Value

            Dim sqlPostPre = <temp>
                        select b.HoleID As 'FilterKey', a.PreDrilling_Cost, a.PostDrilling_Cost
                            from Well_Table a 
                                inner join tblSideTrack b on a.seq = b.wellID 
                        where b.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                             </temp>.Value


            Dim dblPostDrilling As Double
            Dim dblPreDrilling As Double

            dblPostDrilling = 0
            dblPreDrilling = 0

            Dim dtPostPre = Me.Repository.GetDataTable(sqlPostPre)
            If dtPostPre.Rows.Count > 0 Then
                If Not IsDBNull(dtPostPre.Rows(0).Item(dtPostPre.Columns("PreDrilling_Cost"))) Then
                    dblPreDrilling = CDbl(dtPostPre.Rows(0).Item(dtPostPre.Columns("PreDrilling_Cost")))
                End If

                If Not IsDBNull(dtPostPre.Rows(0).Item(dtPostPre.Columns("PostDrilling_Cost"))) Then
                    dblPostDrilling = CDbl(dtPostPre.Rows(0).Item(dtPostPre.Columns("PostDrilling_Cost")))
                End If
            End If

            Dim b6AM As Boolean
            Dim dateReport As DateTime
            Dim endDateTemp As DateTime
            Dim phase As BaseProperty = GetProperty("Phase")
            Dim dblTotalCost As Double = 0
            Dim dblTotalTime As Double = 0
            Dim dblTotalCummulativeTime As Double = 0
            Dim dblMinute As Double = 0
            Dim dblHours As Double = 0
            Dim dblDays As Double = 0
            Dim i As Integer = 0

            Dim dtStartDate As DateTime
            Dim dtStartDateTemp As DateTime
            Dim dtEndDate As DateTime

            Dim dtEndDateTemp As String = ""
            Dim sPembandingStartDate As String = ""
            Dim sPembangingEndDate As String = ""


            Dim totalCostPropList As New List(Of BaseProperty.ValueObject)
            Dim totalTimeList As New List(Of BaseProperty.ValueObject)
            Dim totalCumulativeTimeList As New List(Of BaseProperty.ValueObject)
            endDateTemp = CDate("01/01/1800")
            For Each bv As BaseProperty.ValueObject In phase.BaseValues
                If Not bv.BaseValue Is Nothing Then
                    dblTotalTime = 0
                    dblTotalCost = 0
                    Dim startDate As BaseProperty = GetProperty("Start_Section_Date")
                    Dim startDateForDays As BaseProperty = GetProperty("Start_Section_Date")
                    Dim endDate As BaseProperty = GetProperty("End_Section_Date")
                    Dim isSpud As BaseProperty = GetProperty("IsSpud")
                    Dim isTdReached As BaseProperty = GetProperty("IsTdReached")
                    If endDate.BaseValues(i).BaseValue IsNot Nothing Then
                        If isSpud.BaseValues(i).BaseValue Is Nothing And isTdReached.BaseValues(i).BaseValue Is Nothing Then
                            If Not (IsDBNull(startDate.BaseValues(i).BaseValue) And IsDBNull(endDate.BaseValues(i).BaseValue)) Then
                                dtStartDate = CDate(startDate.BaseValues(i).BaseValue) '   GetValue(bv.BaseKey))
                                dtStartDateTemp = CDate(startDate.BaseValues(i).BaseValue)
                                dtEndDate = CDate(endDate.BaseValues(i).BaseValue) '.GetValue(bv.BaseKey))

                                sPembandingStartDate = Format(CDate(startDate.BaseValues(i).BaseValue), formatPembandingDate)
                                sPembangingEndDate = (Format(CDate(endDate.BaseValues(i).BaseValue), formatPembandingDate))

                                If dtEndDateTemp <> "" Then
                                    If CDate(dtEndDateTemp) = CDate(sPembandingStartDate) Then
                                        'dtStartDate = dtStartDate.AddDays(1)
                                        dtStartDate = dtStartDateTemp.AddDays(1)
                                    End If
                                End If

                                dblMinute = DateDiff(DateInterval.Second, dtStartDateTemp, dtEndDate)
                                dblHours = dblMinute / 3600
                                dblDays = dblHours / 24

                                dblTotalTime = dblDays
                                'dblTotalTime = DateDiff(DateInterval.Day, dtStartDate, dtEndDate)
                                dblTotalCummulativeTime += dblTotalTime

                                'Dim preDrillingCost As BaseProperty = GetProperty("PreDrilling_Cost")
                                'Dim dtpreDrillingCost As Double = CDbl(preDrillingCost.BaseValues(i).BaseValue)

                                'Dim postDrillingCost As BaseProperty = GetProperty("PostDrilling_Cost")
                                'Dim dtpostDrillingCost As Double = CDbl(postDrillingCost.BaseValues(i).BaseValue)

                                'Dim totalCostSql = <temp>
                                'select 
                                '    sum(Daily_Cost) as Daily_Cost
                                'from Morning_Report_Table 
                                'where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                '    and Report_Date between '<%= dtStartDate.ToString("yyyy-MM-dd") %>' and '<%= dtEndDate.ToString("yyyy-MM-dd") %>' 

                                '</temp>.Value

                                Dim totalCostSql = <temp>
                        select 
                            sum(Daily_Cost) as Daily_Cost
                        from Morning_Report_Table 
                        where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                            and Report_Date between '<%= dtStartDate.ToString("yyyy-MM-dd") %>' and '<%= dtEndDate.ToString("yyyy-MM-dd") %>' 

                        </temp>.Value

                                Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                                If totalCost.Rows.Count > 0 Then
                                    If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                                        dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                                        'dblTotalCost += dblPreDrilling
                                        'dblTotalCost += dblPostDrilling
                                        ''If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost"))) Then
                                        ''    dblTotalCost += dblPreDrilling  'CDbl(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost")))
                                        ''End If
                                        ''If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost"))) Then
                                        ''    dblTotalCost += dblPostDrilling ' CDbl(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost")))
                                        ''End If
                                    End If
                                End If
                            End If

                            dtEndDateTemp = sPembangingEndDate
                        End If
                        

                        'If Not (IsDBNull(startDate.BaseValues(i).BaseValue) Or startDate.BaseValues(i).BaseValue Is Nothing) And Not (IsDBNull(endDate.BaseValues(i).BaseValue) Or endDate.BaseValues(i).BaseValue Is Nothing) Then
                    Else
                        'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA 
                        If i = phase.BaseValues.Count - 1 Then
                            If isSpud.BaseValues(i).BaseValue Is Nothing And isTdReached.BaseValues(i).BaseValue Is Nothing Then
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

                                Dim reportDateSql = <temp>
                                                        Select top 1 
                                                            Report_Date 
                                                        From Morning_Report_Table  
                                                        Where holeid = <%= SqlGUID(wellDefn.HoleId) %> 
                                                        Order By Report_Date Desc
                                                    </temp>.Value

                                Dim reportDate = Me.Repository.GetDataTable(reportDateSql)

                                If reportDate.Rows.Count > 0 Then
                                    If Not b6AM Then
                                        dateReport = CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours
                                    Else
                                        dateReport = CDate(reportDate.Rows(0)("Report_Date")) + SixHours
                                    End If

                                    dtStartDate = CDate(startDate.BaseValues(i).BaseValue)
                                    dtEndDate = dateReport

                                    dblMinute = DateDiff(DateInterval.Second, dtStartDate, dtEndDate)
                                    dblHours = dblMinute / 3600
                                    dblDays = dblHours / 24

                                    dblTotalTime = dblDays
                                    dblTotalCummulativeTime += dblTotalTime

                                    Dim totalCostSql = <temp>
                                                            select 
                                                                sum(Daily_Cost) as Daily_Cost
                                                            from Morning_Report_Table 
                                                            where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                                and Report_Date between '<%= dtStartDate.ToString("yyyy-MM-dd") %>' and '<%= dtEndDate.ToString("yyyy-MM-dd") %>' 
                                                      </temp>.Value

                                    Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                                    If totalCost.Rows.Count > 0 Then
                                        If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                                            dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                                        End If
                                    End If
                                End If


                            End If
                        End If
                        'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
                    End If

                    'If endDate.BaseValues(i).BaseValue IsNot Nothing Then
                    '    endDateTemp = Convert.ToDateTime(endDate.BaseValues(i).BaseValue)
                    'End If

                End If

                totalCostPropList.Add(New BaseProperty.ValueObject(dblTotalCost, False, bv.BaseKey))
                totalTimeList.Add(New BaseProperty.ValueObject(dblTotalTime, False, bv.BaseKey))
                totalCumulativeTimeList.Add(New BaseProperty.ValueObject(dblTotalCummulativeTime, False, bv.BaseKey))
                i += 1
            Next


            PropertyList.Add(New DoubleProperty("TotalCost", "Total Cost", Me, totalCostPropList))
            SetKeyOverride("TotalCost", "Morning_Report_Table")
            SetReportFormat("TotalCost", "0")

            PropertyList.Add(New DoubleProperty("TotalTime", "Total Time", Me, totalTimeList))
            SetKeyOverride("TotalTime", "Morning_Report_Table")
            SetReportFormat("TotalTime", "0.00")

            PropertyList.Add(New DoubleProperty("TotalCummulativeTime", "Cummulative Elapsed Time", Me, totalCumulativeTimeList))
            SetKeyOverride("TotalCummulativeTime", "Morning_Report_Table")
            SetReportFormat("TotalCummulativeTime", "0.00")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Batch Drilling Phase"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BatchDrillingPhase"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Drilling_Phase"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "DateAndCost"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the date and cost for batch drilling phase for a well"
        End Get
    End Property

End Class
