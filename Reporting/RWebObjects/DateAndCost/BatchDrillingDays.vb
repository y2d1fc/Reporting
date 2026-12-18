Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class BatchDrillingDays
    Inherits BaseClass

    Private ReadOnly TwentyFourHours As New TimeSpan(23, 59, 59)
    Private ReadOnly SixHours As New TimeSpan(5, 59, 59)


    Private Const formatDate As String = "yyyy-MM-dd hh:mm:ss"
    Private Const formatPembandingDate As String = "yyyy-MM-dd hh:mm"
    Private Const formatDateOnly As String = "yyyy-MM-dd"
    




    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        select 
	                        a.Seq As 'FilterKey', case when  b.WellType = 'Main' then a.Well else b.WellType end as Well 
                        from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID  where a.Seq = <%= SqlGUID(wellDefn.WellId) %> and b.HoleID = <%= SqlGUID(wellDefn.HoleId) %>  and a.IsBatchDrilling = 1 
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Dim costCode As BaseProperty = GetProperty("Well")
            Dim dblMinute As Double = 0
            Dim dblHours As Double = 0
            Dim dblDays As Double = 0
            Dim dblTotalDaysfromSpud As Double = 0
            Dim dblTotalDaysfromWell As Double = 0
            Dim dateFromSpudList As New List(Of BaseProperty.ValueObject)
            Dim totalDaysfromSpudPropList As New List(Of BaseProperty.ValueObject)
            Dim totalDaysfromWellPropList As New List(Of BaseProperty.ValueObject)
            Dim b6AM As Boolean
            Dim dateReport As DateTime
            Dim dateRigRelease As DateTime
            Dim dateAcuan As DateTime
            Dim dateSpudBefore As DateTime
            Dim dateSpud As DateTime
            Dim dateSpudOriginal As DateTime
            Dim dateStartSection As DateTime
            Dim dateStartSectionBefore As DateTime
            Dim dateEndSection As DateTime
            Dim selisihDays As Double
            Dim totalSelisihDays As Double


            b6AM = False
            For Each bv As BaseProperty.ValueObject In costCode.BaseValues
                If Not bv.BaseValue Is Nothing Then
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

                    Dim sqlReportDateLast = <temp>
                                    select top 1 
                                        Report_Date 
                                    from Morning_Report_Table 
                                        Where HoleID = <%= SqlGUID(wellDefn.HoleId) %>  
                                    Order By Report_Date Desc 
                                 </temp>.Value
                    Dim dtReportDateLast = Me.Repository.GetDataTable(sqlReportDateLast)
                    If dtReportDateLast.Rows.Count > 0 Then
                        If Not IsDBNull(dtReportDateLast.Rows(0)("Report_Date")) Then
                            If Not b6AM Then
                                dateReport = CDate(dtReportDateLast.Rows(0)("Report_Date")) + TwentyFourHours
                            Else
                                dateReport = CDate(dtReportDateLast.Rows(0)("Report_Date")) + SixHours
                            End If
                        Else
                            dateReport = CDate("01/01/1800")
                        End If
                    Else
                        dateReport = CDate("01/01/1800")
                    End If

                    Dim sqlRigReleaseLast = <temp>
                                    Select Top 1 
                                        Date_Time_Rig_Released 
                                    From Drilling_Rig 
                                        Where HoleId = <%= SqlGUID(wellDefn.HoleId) %>
                                    Order By Date_Time_Rig_Released Desc 
                                 </temp>.Value
                    Dim dtRigReleaseLast = Me.Repository.GetDataTable(sqlRigReleaseLast)
                    If dtRigReleaseLast.Rows.Count > 0 Then
                        If Not IsDBNull(dtRigReleaseLast.Rows(0)("Date_Time_Rig_Released")) Then
                            dateRigRelease = CDate(dtRigReleaseLast.Rows(0)("Date_Time_Rig_Released"))
                            If dateReport <> CDate("01/01/1800") Then
                                If dateRigRelease > dateReport Then
                                    dateAcuan = dateRigRelease
                                Else
                                    dateAcuan = dateReport
                                End If
                            Else
                                dateAcuan = dateReport
                            End If
                        Else
                            dateRigRelease = CDate("01/01/1800")
                            If dateReport <> CDate("01/01/1800") Then
                                dateAcuan = dateReport
                            Else
                                dateAcuan = CDate("01/01/1800")
                            End If
                        End If
                    Else
                        dateRigRelease = CDate("01/01/1800")
                        If dateReport <> CDate("01/01/1800") Then
                            dateAcuan = dateReport
                        Else
                            dateAcuan = CDate("01/01/1800")
                        End If
                    End If

                    Dim sqlSpudDate = <temp>
                                                select 
                                                    Start_Section_Date 
                                                from drilling_phase 
                                                where IsSpud = 1 
                                                    And HoleId = <%= SqlGUID(wellDefn.HoleId) %>  
                                                order by start_section_date
                                            </temp>.Value
                    Dim dtSpudDate = Me.Repository.GetDataTable(sqlSpudDate)
                    If dtSpudDate.Rows.Count > 0 Then
                        dateSpudBefore = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
                        dateSpud = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
                        dateSpudOriginal = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
                        If dateAcuan < dateSpud Then
                        Else
                            Dim drillingPhaseSpudSql = <temp>
                                SELECT 
                                    * 
                                FROM Drilling_Phase 
                                WHERE HoleId = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                    AND Start_Section_Date > '<%= dateSpud.ToString("yyyy-MM-dd") %>'  
                                    AND IsSpud is null  AND IsTdReached is null
                                order by start_section_date
                                </temp>.Value

                            Dim drillingPhaseSpudTable = Me.Repository.GetDataTable(drillingPhaseSpudSql)
                            If drillingPhaseSpudTable.Rows.Count > 0 Then
                                For i As Integer = 0 To drillingPhaseSpudTable.Rows.Count - 1
                                    'dateStartSectionBefore = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
                                    'dateStartSection = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))

                                    If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
                                        dateEndSection = CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))
                                    Else
                                        dateEndSection = CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date"))
                                    End If

                                    If dateAcuan < dateEndSection Then
                                        If dateAcuan > dateSpud Then
                                            dateSpudBefore = dateSpud
                                        End If
                                        selisihDays = rep.GetDays(dateSpudBefore, dateAcuan) ' Convert.ToDouble(DateDiff(DateInterval.Second, dateSpudBefore, dateAcuan) / 24)
                                        'selisihDays = (dateAcuan - dateSpudBefore).TotalDays
                                        totalSelisihDays = totalSelisihDays + selisihDays
                                        Exit For
                                    Else
                                        If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
                                            selisihDays = rep.GetDays(dateSpud, dateEndSection) ' Convert.ToDouble(Convert.ToDouble(DateDiff(DateInterval.Second, dateSpud, CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))) / 3600) / 24)
                                            'selisihDays = (CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) - dateSpud).TotalDays
                                        Else
                                            selisihDays = (dateAcuan - dateSpud).TotalDays  '(CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date")) - dateSpud).TotalDays
                                            'selisihDays = rep.GetDays(dateStartSection, dateAcuan) 'Convert.ToDouble(Convert.ToDouble(DateDiff(DateInterval.Second, dateSpud, dateAcuan) / 3600) / 24)
                                        End If
                                        totalSelisihDays = totalSelisihDays + selisihDays
                                        If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
                                            dateSpudBefore = CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))
                                        Else
                                            dateSpudBefore = CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date"))
                                        End If

                                    End If

                                    If i < drillingPhaseSpudTable.Rows.Count - 1 Then
                                        dateSpud = CDate(drillingPhaseSpudTable.Rows(i + 1)("Start_Section_Date"))
                                    End If
                                Next
                            Else
                            End If
                        End If

                        dblTotalDaysfromSpud = totalSelisihDays
                        dateFromSpudList.Add(New BaseProperty.ValueObject(dateSpudOriginal, False, bv.BaseKey))
                        totalDaysfromSpudPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromSpud, False, bv.BaseKey))
                    Else
                        dblTotalDaysfromSpud = Nothing
                        dateFromSpudList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        totalDaysfromSpudPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromSpud, False, bv.BaseKey))
                    End If


                    Dim endDateTemp As DateTime?
                    Dim sStartDate As String = ""
                    Dim sStartDateSectionForDays As String = ""
                    Dim sEndDate As String = ""
                    Dim sPembandingStartDate As String = ""
                    Dim sPembangingEndDate As String = ""
                    Dim dtEndDateTemp As String = ""

                    Dim sqlDrillingPhase = <temp>
                                select HoleID As 'FilterKey', Start_Section_Date, End_Section_Date, IsSpud, IsTdReached
                                    from Drilling_Phase  
                                where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                order by Phase, Start_Section_Date
                              </temp>.Value
                    Dim dtDrillingPhase = Me.Repository.GetDataTable(sqlDrillingPhase)

                    

                    If dtDrillingPhase.Rows.Count > 0 Then
                        For intI As Integer = 0 To dtDrillingPhase.Rows.Count - 1
                            dblDays = 0
                            If Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                                If Not IsDBNull(dtDrillingPhase.Rows(intI)("Start_Section_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                                    sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
                                    sStartDateSectionForDays = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
                                    sEndDate = Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatDate)
                                    sPembandingStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatPembandingDate)
                                    sPembangingEndDate = (Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatPembandingDate))

                                    If dtEndDateTemp <> "" Then
                                        If CDate(dtEndDateTemp) = CDate(sPembandingStartDate) Then
                                            sStartDate = Format(DateAdd("d", 1, CDate(sStartDateSectionForDays)), formatDate)
                                        End If
                                    End If


                                    dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))) 'dblDays
                                    dblTotalDaysfromWell += dblDays
                                End If

                                dtEndDateTemp = sPembangingEndDate
                            Else '
                                'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
                                If intI = dtDrillingPhase.Rows.Count - 1 Then
                                    If IsDBNull(dtDrillingPhase.Rows(intI)("IsSpud")) And IsDBNull(dtDrillingPhase.Rows(intI)("IsTdReached")) Then
                                        sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)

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
                                                dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours) 'dblDays
                                                'sEndDate = Format(CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours, formatDate)
                                            Else
                                                dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + SixHours) 'dblDays
                                                'sEndDate = Format(CDate(reportDate.Rows(0)("Report_Date")) + SixHours, formatDate)
                                            End If
                                        Else
                                            dblDays = 0
                                            'sEndDate = sStartDate
                                        End If

                                        'dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(sEndDate)) 'dblDays
                                        dblTotalDaysfromWell += dblDays
                                    End If
                                End If
                                'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
                            End If

                            If Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                                endDateTemp = Convert.ToDateTime(dtDrillingPhase.Rows(intI)("End_Section_Date"))
                            End If
                        Next

                        totalDaysfromWellPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromWell, False, bv.BaseKey))
                    Else
                        dblTotalDaysfromWell = Nothing

                        totalDaysfromWellPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromWell, False, bv.BaseKey))
                    End If



                    'For intI As Integer = 0 To dtDrillingPhase.Rows.Count - 1
                    '    If Not IsDBNull(dtDrillingPhase.Rows(intI)("Start_Section_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                    '        Dim dtStartDate3 As DateTime = CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date"))
                    '        Dim dtEndDate3 As DateTime = CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))

                    '        dblMinute = DateDiff(DateInterval.Minute, dtStartDate3, dtEndDate3)
                    '        dblHours = dblMinute / 60
                    '        dblDays = dblHours / 24
                    '        dblTotalDaysfromWell += dblDays
                    '    End If

                    '    If intI = 0 Then
                    '        If Not IsDBNull(dt.Rows(0)("Spud_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                    '            Dim dtStartDate1 As DateTime = CDate(dt.Rows(0)("Spud_Date"))
                    '            Dim dtEndDate1 As DateTime = CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))

                    '            dblMinute = DateDiff(DateInterval.Minute, dtStartDate1, dtEndDate1)
                    '            dblHours = dblMinute / 60
                    '            dblDays = dblHours / 24
                    '            dblTotalDaysfromSpud += dblDays
                    '        Else
                    '            Dim sqlDrillingPhaseLast1 = <temp>
                    '                select top 1 
                    '                    Start_Section_Date 
                    '                from Drilling_Phase   
                    '                where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                    '                order by Phase Desc, Start_Section_Date Desc
                    '              </temp>.Value
                    '            Dim dtDrillingPhaseLast1 = Me.Repository.GetDataTable(sqlDrillingPhaseLast1)


                    '            Dim sqlDrillingRigLast1 = <temp>
                    '                select top 1 
                    '                    Date_Time_Rig_Released 
                    '                from Drilling_Rig    
                    '                where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                    '                order by Date_Time_On_Contract Desc
                    '              </temp>.Value
                    '            Dim dtDrillingRigLast1 = Me.Repository.GetDataTable(sqlDrillingRigLast1)

                    '            If dtDrillingPhaseLast1.Rows.Count > 0 Then
                    '                If IsDBNull(dtDrillingPhaseLast1.Rows(0)("Start_Section_Date")) And IsDBNull(dtDrillingRigLast1.Rows(0)("Date_Time_Rig_Released")) Then
                    '                    Dim dtStartDate11 As DateTime = CDate(dtDrillingPhaseLast1.Rows(0)("Start_Section_Date"))
                    '                    Dim dtEndDate11 As DateTime = CDate(dtDrillingRigLast1.Rows(0)("Date_Time_Rig_Released"))

                    '                    dblMinute = DateDiff(DateInterval.Minute, dtStartDate11, dtEndDate11)
                    '                    dblHours = dblMinute / 60
                    '                    dblDays = dblHours / 24
                    '                    dblTotalDaysfromSpud += dblDays
                    '                End If
                    '            End If
                    '        End If
                    '    Else
                    '        If intI < dtDrillingPhase.Rows.Count - 1 Then
                    '            If Not IsDBNull(dtDrillingPhase.Rows(intI)("Start_Section_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                    '                Dim dtStartDate2 As DateTime = CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date"))
                    '                Dim dtEndDate2 As DateTime = CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))

                    '                dblMinute = DateDiff(DateInterval.Minute, dtStartDate2, dtEndDate2)
                    '                dblHours = dblMinute / 60
                    '                dblDays = dblHours / 24
                    '                dblTotalDaysfromSpud += dblDays
                    '            End If
                    '        Else
                    '            Dim sqlDrillingPhaseLast2 = <temp>
                    '                select top 1 
                    '                    Start_Section_Date 
                    '                from Drilling_Phase   
                    '                where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                    '                order by Phase Desc, Start_Section_Date Desc
                    '              </temp>.Value
                    '            Dim dtDrillingPhaseLast2 = Me.Repository.GetDataTable(sqlDrillingPhaseLast2)


                    '            Dim sqlDrillingRigLast2 = <temp>
                    '                select top 1 
                    '                    Date_Time_Rig_Released 
                    '                from Drilling_Rig    
                    '                where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                    '                order by Date_Time_On_Contract Desc
                    '              </temp>.Value
                    '            Dim dtDrillingRigLast2 = Me.Repository.GetDataTable(sqlDrillingRigLast2)

                    '            If dtDrillingPhaseLast2.Rows.Count > 0 Then
                    '                If IsDBNull(dtDrillingPhaseLast2.Rows(0)("Start_Section_Date")) And IsDBNull(dtDrillingRigLast2.Rows(0)("Date_Time_Rig_Released")) Then
                    '                    Dim dtStartDate12 As DateTime = CDate(dtDrillingPhaseLast2.Rows(0)("Start_Section_Date"))
                    '                    Dim dtEndDate12 As DateTime = CDate(dtDrillingRigLast2.Rows(0)("Date_Time_Rig_Released"))

                    '                    dblMinute = DateDiff(DateInterval.Minute, dtStartDate12, dtEndDate12)
                    '                    dblHours = dblMinute / 60
                    '                    dblDays = dblHours / 24
                    '                    dblTotalDaysfromSpud += dblDays
                    '                End If
                    '            End If
                    '        End If
                    '    End If
                    'Next



                Else
                    dblTotalDaysfromSpud = Nothing
                    dblTotalDaysfromWell = Nothing

                    dateFromSpudList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                    totalDaysfromSpudPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromSpud, False, bv.BaseKey))
                    totalDaysfromWellPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromWell, False, bv.BaseKey))
                End If

                'totalDaysfromSpudPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromSpud, False, bv.BaseKey))
                'totalDaysfromWellPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromWell, False, bv.BaseKey))
            Next

            Me.PropertyList.Add(New DateTimeProperty("Spud_Date", "Date Spud", Me, dateFromSpudList))
            Me.SetLookupKey("Spud_Date")
            Me.SetReportFormat("Spud_Date", "dd-MMM-yyyy HH:mm")

            PropertyList.Add(New DoubleProperty("TotalDaysfromSpud", "Total Days from Spud", Me, totalDaysfromSpudPropList))
            SetKeyOverride("TotalDaysfromSpud", "Morning_Report_Table")
            SetReportFormat("TotalDaysfromSpud", "0.00")

            PropertyList.Add(New DoubleProperty("TotalDaysfromWell", "Total Days from Well", Me, totalDaysfromWellPropList))
            SetKeyOverride("TotalDaysfromWell", "Morning_Report_Table")
            SetReportFormat("TotalDaysfromWell", "0.00")

            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Batch Drilling Days"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BatchDrillingDays"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "DateAndCost"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the date and cost for batch drilling days for a well"
        End Get
    End Property
End Class
