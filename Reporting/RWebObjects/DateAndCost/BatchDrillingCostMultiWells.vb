Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class BatchDrillingCostMultiWells
    Inherits BaseClass

    Private ReadOnly TwentyFourHours As New TimeSpan(23, 59, 59)
    Private ReadOnly SixHours As New TimeSpan(5, 59, 59)

    Private Const formatDate As String = "yyyy-MM-dd hh:mm:ss"
    Private Const formatPembandingDate As String = "yyyy-MM-dd hh:mm"
    Private Const formatDateOnly As String = "yyyy-MM-dd"



    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Dim wellObject As WellObject = rep.CurrentWell
        Dim plist As List(Of DatasetParameter)
        Dim sql As String
        plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
        RecordParameterList(plist)

        Try
            ', a.Cost_Code
            ', a.AFE_Amount
            ', a.PreDrilling_Cost
            ', a.PostDrilling_Cost  

            'sql = <temp>
            '            select distinct 
            '                 b.HoleID As 'FilterKey'
            '                , b.WellType
            '                , Case b.Sidetrack When 0 Then  a.Well Else b.WellType end as WellName 
            '                , a.Cost_Code
            '            from Well_Table a 
            '                inner join tblSideTrack b on a.Seq = b.WellId 
            '            where <%= createSQLFilter("b.HoleID") %> and IsBatchDrilling = 1 
            '          </temp>.Value

            sql = <temp>
                        select b.HoleID As 'FilterKey', 'phase' as BatchType, b.WellType, Case b.Sidetrack When 0 Then  c.Well Else b.WellType end as WellName, a.Phase, null as PhaseRig, a.Well_Section, a.Start_Section_Date, a.End_Section_Date, a.Comments, null as ContractorName,  null as Rig_Name, null as Rig_RT_Above_Datum, null as Date_Time_On_Contract, null as Date_Time_Off_Contract, null as Date_Time_On_Location, null as Date_Time_Off_Location, null as Date_Time_Rig_Released from Drilling_Phase a
	                        inner join tblSideTrack b on a.HoleId = b.HoleID 
	                        inner join Well_Table c on b.WellID = c.Seq 
                        where <%= createSQLFilter("b.HoleID") %> and c.IsBatchDrilling = 1
                        union all
                        select d.HoleID As 'FilterKey', 'rig' as BatchType, d.WellType, Case d.Sidetrack When 0 Then  e.Well Else d.WellType end as WellName, null as Phase, a.Phase as PhaseRig, null as Well_Section, null as Start_Section_Date, null as End_Section_Date, null as Comments, c.ContractorName,  a.Rig_Name, a.Rig_RT_Above_Datum, a.Date_Time_On_Contract, a.Date_Time_Off_Contract, a.Date_Time_On_Location, a.Date_Time_Off_Location, a.Date_Time_Rig_Released from Drilling_Rig a 
	                        inner join LU_ContractorTypeLink b on a.ContractorTypeLinkID = b.ContractorTypeLinkID 
	                        inner join LU_MasterContractors c on b.ContractorID = c.ContractorID  
	                        inner join tblSideTrack d on a.HoleId = d.HoleID 
	                        inner join Well_Table e on d.WellID = e.Seq 
                        where <%= createSQLFilter("d.HoleID") %>  and e.IsBatchDrilling = 1 
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)



            'Dim costCode As BaseProperty = GetProperty("Cost_Code")
            ''Dim filter As BaseProperty = GetProperty("FilterKey")
            'Dim dblTotalCost As Double = 0
            'Dim dblAverageCost As Double = 0
            'Dim i As Integer = 0


            'Dim phasePropList As New List(Of BaseProperty.ValueObject)
            'Dim wellSectionPropList As New List(Of BaseProperty.ValueObject)
            'Dim startSectionPropList As New List(Of BaseProperty.ValueObject)
            'Dim endSectionPropList As New List(Of BaseProperty.ValueObject)
            'Dim commentsPropList As New List(Of BaseProperty.ValueObject)
            'Dim totalCostPropList As New List(Of BaseProperty.ValueObject)
            'Dim totalTimeList As New List(Of BaseProperty.ValueObject)

            'Dim averageCostPropList As New List(Of BaseProperty.ValueObject)
            'Dim dblTotalTime As Double = 0
            'Dim dblTotalCummulativeTime As Double = 0
            'Dim dblTotalCummulativeCost As Double = 0
            'Dim dblMinute As Double = 0
            'Dim dblHours As Double = 0
            'Dim dblDays As Double = 0
            'Dim b6AM As Boolean

            'Dim sStartDate As String = ""
            'Dim sStartDateSectionForDays As String = ""
            'Dim sEndDate As String = ""
            'Dim sPembandingStartDate As String = ""
            'Dim sPembangingEndDate As String = ""
            'Dim dtEndDateTemp As String = ""
            'Dim endDateTemp As DateTime?
            'Dim dateReport As DateTime
            'Dim sql6AM As String
            'Dim sqlDrillingPhase As String
            'Dim dtDrillingPhase As DataTable = Nothing
            'Dim dt6AM As DataTable = Nothing
            'Dim dateRigRelease As DateTime
            'Dim dateAcuan As DateTime
            'Dim dateSpudBefore As DateTime
            'Dim dateSpud As DateTime
            'Dim dateSpudOriginal As DateTime
            'Dim dateEndSection As DateTime
            'Dim selisihDays As Double
            'Dim totalSelisihDays As Double
            'Dim dblTotalDaysfromSpud As Double = 0
            'Dim dblTotalDaysfromWell As Double = 0
            'Dim dateFromSpudList As New List(Of BaseProperty.ValueObject)
            'Dim totalDaysfromSpudPropList As New List(Of BaseProperty.ValueObject)
            'Dim totalDaysfromWellPropList As New List(Of BaseProperty.ValueObject)

            'Dim totalCumulativeTimeList As New List(Of BaseProperty.ValueObject)

            'Dim dblTotalDaysContract As Double = 0
            'Dim dblTotalDaysLocation As Double = 0
            'Dim totalDaysContractPropList As New List(Of BaseProperty.ValueObject)
            'Dim totalDaysLocationPropList As New List(Of BaseProperty.ValueObject)


            'For Each bv As BaseProperty.ValueObject In costCode.BaseValues
            '    If Not bv.BaseValue Is Nothing Then
            '        'For Bath Drilling Phase
            '        sqlDrillingPhase = <temp>
            '                    select  
            '                            c.Phase, c.Well_Section, c.Start_Section_Date, c.End_Section_Date, c.Comments, c.IsSpud, c.IsTdReached
            '                        from Drilling_Phase c
            '                    where  c.HoleID = <%= SqlGUID(bv.BaseKey) %>
            '                    order by c.Phase, c.Start_Section_Date
            '                  </temp>.Value
            '        dtDrillingPhase = Me.Repository.GetDataTable(sqlDrillingPhase)

            '        For intI As Integer = 0 To dtDrillingPhase.Rows.Count - 1
            '            dblTotalTime = 0
            '            phasePropList.Add(New BaseProperty.ValueObject(dtDrillingPhase.Rows(intI)("Phase"), False, bv.BaseKey))
            '            wellSectionPropList.Add(New BaseProperty.ValueObject(dtDrillingPhase.Rows(intI)("Well_Section"), False, bv.BaseKey))
            '            startSectionPropList.Add(New BaseProperty.ValueObject(dtDrillingPhase.Rows(intI)("Start_Section_Date"), False, bv.BaseKey))
            '            If (IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date"))) Then
            '                endSectionPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
            '            Else
            '                endSectionPropList.Add(New BaseProperty.ValueObject(dtDrillingPhase.Rows(intI)("End_Section_Date"), False, bv.BaseKey))
            '            End If

            '            If (IsDBNull(dtDrillingPhase.Rows(intI)("Comments"))) Then
            '                commentsPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
            '            Else
            '                commentsPropList.Add(New BaseProperty.ValueObject(dtDrillingPhase.Rows(intI)("Comments"), False, bv.BaseKey))
            '            End If


            '            If Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
            '                If Not IsDBNull(dtDrillingPhase.Rows(intI)("Start_Section_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
            '                    sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
            '                    sStartDateSectionForDays = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
            '                    sEndDate = Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatDate)
            '                    sPembandingStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatPembandingDate)
            '                    sPembangingEndDate = (Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatPembandingDate))

            '                    If dtEndDateTemp <> "" Then
            '                        If CDate(dtEndDateTemp) = CDate(sPembandingStartDate) Then
            '                            sStartDate = Format(DateAdd("d", 1, CDate(sStartDateSectionForDays)), formatDate)
            '                        End If
            '                    End If

            '                    dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))) 'dblDays

            '                    dblTotalCummulativeTime += dblTotalTime

            '                    Dim totalCostSql = <temp>
            '                                select 
            '                                    sum(Daily_Cost) as Daily_Cost
            '                                from Morning_Report_Table 
            '                                where HoleID = <%= SqlGUID(bv.BaseKey) %> 
            '                                    and Report_Date between '<%= Format(CDate(sStartDate), formatDateOnly) %>' and '<%= Format(CDate(sEndDate), formatDateOnly) %>' 
            '                                </temp>.Value

            '                    Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
            '                    If totalCost.Rows.Count > 0 Then
            '                        If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
            '                            dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
            '                        End If
            '                    End If

            '                    dblTotalCummulativeCost += dblTotalCost
            '                End If

            '                dtEndDateTemp = sPembangingEndDate
            '            Else
            '                If intI = dtDrillingPhase.Rows.Count - 1 Then
            '                    If IsDBNull(dtDrillingPhase.Rows(intI)("IsSpud")) And IsDBNull(dtDrillingPhase.Rows(intI)("IsTdReached")) Then
            '                        sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)

            '                        b6AM = False
            '                        sql6AM = <temp>
            '                                    SELECT ReportPeriod FROM tblAdmin
            '                                 </temp>.Value
            '                        dt6AM = Me.Repository.GetDataTable(sql6AM)
            '                        If dt6AM.Rows.Count > 0 Then
            '                            If Not IsDBNull(dt6AM.Rows(0)("ReportPeriod")) Then
            '                                If CInt(dt6AM.Rows(0)("ReportPeriod")) = 1 Then
            '                                    b6AM = True
            '                                End If
            '                            End If
            '                        End If

            '                        Dim reportDateSql = <temp>
            '                                            Select top 1 
            '                                                Report_Date 
            '                                            From Morning_Report_Table  
            '                                            Where holeid = <%= SqlGUID(bv.BaseKey) %> 
            '                                            Order By Report_Date Desc
            '                                        </temp>.Value

            '                        Dim reportDate = Me.Repository.GetDataTable(reportDateSql)

            '                        If reportDate.Rows.Count > 0 Then
            '                            If Not b6AM Then
            '                                dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours) 'dblDays
            '                            Else
            '                                dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + SixHours) 'dblDays
            '                            End If
            '                        Else
            '                            dblTotalTime = 0
            '                        End If

            '                        dblTotalCummulativeTime += dblTotalTime

            '                        Dim totalCostSql = <temp>
            '                                select 
            '                                    sum(Daily_Cost) as Daily_Cost
            '                                from Morning_Report_Table 
            '                                where HoleID = <%= SqlGUID(bv.BaseKey) %> 
            '                                    and Report_Date between '<%= Format(CDate(sStartDate), formatDateOnly) %>' and '<%= Format(CDate(sEndDate), formatDateOnly) %>' 
            '                                </temp>.Value

            '                        Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
            '                        If totalCost.Rows.Count > 0 Then
            '                            If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
            '                                dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
            '                            End If
            '                        End If

            '                        dblTotalCummulativeCost += dblTotalCost
            '                    End If
            '                End If
            '            End If

            '            totalTimeList.Add(New BaseProperty.ValueObject(dblTotalTime, False, bv.BaseKey))
            '            totalCostPropList.Add(New BaseProperty.ValueObject(dblTotalCost, False, bv.BaseKey))

            '        Next

            '        'If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost"))) Then
            '        '    dblTotalCummulativeCost += CDbl(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost")))
            '        'End If
            '        'If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost"))) Then
            '        '    dblTotalCummulativeCost += CDbl(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost")))
            '        'End If

            '        'dblAverageCost = dblTotalCummulativeCost / dblTotalCummulativeTime



            '        ''For Batch Drilling Days
            '        'sql6AM = <temp>
            '        '                SELECT ReportPeriod FROM tblAdmin
            '        '             </temp>.Value
            '        'dt6AM = Me.Repository.GetDataTable(sql6AM)
            '        'If dt6AM.Rows.Count > 0 Then
            '        '    If Not IsDBNull(dt6AM.Rows(0)("ReportPeriod")) Then
            '        '        If CInt(dt6AM.Rows(0)("ReportPeriod")) = 1 Then
            '        '            b6AM = True
            '        '        End If
            '        '    End If
            '        'End If

            '        'Dim sqlReportDateLast = <temp>
            '        '                select top 1 
            '        '                    Report_Date 
            '        '                from Morning_Report_Table 
            '        '                    Where HoleID = <%= SqlGUID(bv.BaseKey) %>  
            '        '                Order By Report_Date Desc 
            '        '             </temp>.Value
            '        'Dim dtReportDateLast = Me.Repository.GetDataTable(sqlReportDateLast)
            '        'If dtReportDateLast.Rows.Count > 0 Then
            '        '    If Not IsDBNull(dtReportDateLast.Rows(0)("Report_Date")) Then
            '        '        If Not b6AM Then
            '        '            dateReport = CDate(dtReportDateLast.Rows(0)("Report_Date")) + TwentyFourHours
            '        '        Else
            '        '            dateReport = CDate(dtReportDateLast.Rows(0)("Report_Date")) + SixHours
            '        '        End If
            '        '    Else
            '        '        dateReport = CDate("01/01/1800")
            '        '    End If
            '        'Else
            '        '    dateReport = CDate("01/01/1800")
            '        'End If

            '        'Dim sqlRigReleaseLast = <temp>
            '        '                Select Top 1 
            '        '                    Date_Time_Rig_Released 
            '        '                From Drilling_Rig 
            '        '                    Where HoleId = <%= SqlGUID(bv.BaseKey) %>
            '        '                Order By Date_Time_Rig_Released Desc 
            '        '             </temp>.Value
            '        'Dim dtRigReleaseLast = Me.Repository.GetDataTable(sqlRigReleaseLast)
            '        'If dtRigReleaseLast.Rows.Count > 0 Then
            '        '    If Not IsDBNull(dtRigReleaseLast.Rows(0)("Date_Time_Rig_Released")) Then
            '        '        dateRigRelease = CDate(dtRigReleaseLast.Rows(0)("Date_Time_Rig_Released"))
            '        '        If dateReport <> CDate("01/01/1800") Then
            '        '            If dateRigRelease > dateReport Then
            '        '                dateAcuan = dateRigRelease
            '        '            Else
            '        '                dateAcuan = dateReport
            '        '            End If
            '        '        Else
            '        '            dateAcuan = dateReport
            '        '        End If
            '        '    Else
            '        '        dateRigRelease = CDate("01/01/1800")
            '        '        If dateReport <> CDate("01/01/1800") Then
            '        '            dateAcuan = dateReport
            '        '        Else
            '        '            dateAcuan = CDate("01/01/1800")
            '        '        End If
            '        '    End If
            '        'Else
            '        '    dateRigRelease = CDate("01/01/1800")
            '        '    If dateReport <> CDate("01/01/1800") Then
            '        '        dateAcuan = dateReport
            '        '    Else
            '        '        dateAcuan = CDate("01/01/1800")
            '        '    End If
            '        'End If

            '        'Dim sqlSpudDate = <temp>
            '        '                            select 
            '        '                                Start_Section_Date 
            '        '                            from drilling_phase 
            '        '                            where IsSpud = 1 
            '        '                                And HoleId = <%= SqlGUID(bv.BaseKey) %>  
            '        '                            order by start_section_date
            '        '                        </temp>.Value
            '        'Dim dtSpudDate = Me.Repository.GetDataTable(sqlSpudDate)
            '        'If dtSpudDate.Rows.Count > 0 Then
            '        '    dateSpudBefore = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
            '        '    dateSpud = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
            '        '    dateSpudOriginal = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
            '        '    If dateAcuan < dateSpud Then
            '        '    Else
            '        '        Dim drillingPhaseSpudSql = <temp>
            '        '            SELECT 
            '        '                * 
            '        '            FROM Drilling_Phase 
            '        '            WHERE HoleId = <%= BaseClass.SqlGUID(bv.BaseKey) %> 
            '        '                AND Start_Section_Date > '<%= dateSpud.ToString("yyyy-MM-dd") %>'  
            '        '                AND IsSpud is null  AND IsTdReached is null
            '        '            order by start_section_date
            '        '            </temp>.Value

            '        '        Dim drillingPhaseSpudTable = Me.Repository.GetDataTable(drillingPhaseSpudSql)
            '        '        If drillingPhaseSpudTable.Rows.Count > 0 Then
            '        '            For i = 0 To drillingPhaseSpudTable.Rows.Count - 1
            '        '                'dateStartSectionBefore = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))
            '        '                'dateStartSection = CDate(dtSpudDate.Rows(0)("Start_Section_Date"))

            '        '                If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
            '        '                    dateEndSection = CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))
            '        '                Else
            '        '                    dateEndSection = CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date"))
            '        '                End If

            '        '                If dateAcuan < dateEndSection Then
            '        '                    If dateAcuan > dateSpud Then
            '        '                        dateSpudBefore = dateSpud
            '        '                    End If
            '        '                    selisihDays = rep.GetDays(dateSpudBefore, dateAcuan) ' Convert.ToDouble(DateDiff(DateInterval.Second, dateSpudBefore, dateAcuan) / 24)
            '        '                    'selisihDays = (dateAcuan - dateSpudBefore).TotalDays
            '        '                    totalSelisihDays = totalSelisihDays + selisihDays
            '        '                    Exit For
            '        '                Else
            '        '                    If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
            '        '                        selisihDays = rep.GetDays(dateSpud, dateEndSection) ' Convert.ToDouble(Convert.ToDouble(DateDiff(DateInterval.Second, dateSpud, CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))) / 3600) / 24)
            '        '                        'selisihDays = (CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) - dateSpud).TotalDays
            '        '                    Else
            '        '                        selisihDays = (dateAcuan - dateSpud).TotalDays  '(CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date")) - dateSpud).TotalDays
            '        '                        'selisihDays = rep.GetDays(dateStartSection, dateAcuan) 'Convert.ToDouble(Convert.ToDouble(DateDiff(DateInterval.Second, dateSpud, dateAcuan) / 3600) / 24)
            '        '                    End If
            '        '                    totalSelisihDays = totalSelisihDays + selisihDays
            '        '                    If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
            '        '                        dateSpudBefore = CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))
            '        '                    Else
            '        '                        dateSpudBefore = CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date"))
            '        '                    End If

            '        '                End If

            '        '                If i < drillingPhaseSpudTable.Rows.Count - 1 Then
            '        '                    dateSpud = CDate(drillingPhaseSpudTable.Rows(i + 1)("Start_Section_Date"))
            '        '                End If
            '        '            Next
            '        '        Else
            '        '        End If
            '        '    End If

            '        '    dblTotalDaysfromSpud = totalSelisihDays
            '        '    dateFromSpudList.Add(New BaseProperty.ValueObject(dateSpudOriginal, False, bv.BaseKey))
            '        '    totalDaysfromSpudPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromSpud, False, bv.BaseKey))
            '        'Else
            '        '    dblTotalDaysfromSpud = Nothing
            '        '    dateFromSpudList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
            '        '    totalDaysfromSpudPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromSpud, False, bv.BaseKey))
            '        'End If





            '        'sqlDrillingPhase = <temp>
            '        '            select Start_Section_Date, End_Section_Date, IsSpud, IsTdReached
            '        '                from Drilling_Phase  
            '        '            where HoleID = <%= SqlGUID(bv.BaseKey) %> 
            '        '            order by Phase, Start_Section_Date
            '        '          </temp>.Value
            '        'dtDrillingPhase = Me.Repository.GetDataTable(sqlDrillingPhase)



            '        'If dtDrillingPhase.Rows.Count > 0 Then
            '        '    For intI As Integer = 0 To dtDrillingPhase.Rows.Count - 1
            '        '        dblDays = 0
            '        '        If Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
            '        '            If Not IsDBNull(dtDrillingPhase.Rows(intI)("Start_Section_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
            '        '                sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
            '        '                sStartDateSectionForDays = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
            '        '                sEndDate = Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatDate)
            '        '                sPembandingStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatPembandingDate)
            '        '                sPembangingEndDate = (Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatPembandingDate))

            '        '                If dtEndDateTemp <> "" Then
            '        '                    If CDate(dtEndDateTemp) = CDate(sPembandingStartDate) Then
            '        '                        sStartDate = Format(DateAdd("d", 1, CDate(sStartDateSectionForDays)), formatDate)
            '        '                    End If
            '        '                End If


            '        '                dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))) 'dblDays
            '        '                dblTotalDaysfromWell += dblDays
            '        '            End If

            '        '            dtEndDateTemp = sPembangingEndDate
            '        '        Else '
            '        '            'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
            '        '            If intI = dtDrillingPhase.Rows.Count - 1 Then
            '        '                If IsDBNull(dtDrillingPhase.Rows(intI)("IsSpud")) And IsDBNull(dtDrillingPhase.Rows(intI)("IsTdReached")) Then
            '        '                    sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)

            '        '                    Dim reportDateSql = <temp>
            '        '                                    Select top 1 
            '        '                                        Report_Date 
            '        '                                    From Morning_Report_Table  
            '        '                                    Where holeid = <%= SqlGUID(bv.BaseKey) %> 
            '        '                                    Order By Report_Date Desc
            '        '                                </temp>.Value

            '        '                    Dim reportDate = Me.Repository.GetDataTable(reportDateSql)

            '        '                    If reportDate.Rows.Count > 0 Then
            '        '                        If Not b6AM Then
            '        '                            dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours) 'dblDays
            '        '                            'sEndDate = Format(CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours, formatDate)
            '        '                        Else
            '        '                            dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + SixHours) 'dblDays
            '        '                            'sEndDate = Format(CDate(reportDate.Rows(0)("Report_Date")) + SixHours, formatDate)
            '        '                        End If
            '        '                    Else
            '        '                        dblDays = 0
            '        '                        'sEndDate = sStartDate
            '        '                    End If

            '        '                    'dblDays = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(sEndDate)) 'dblDays
            '        '                    dblTotalDaysfromWell += dblDays
            '        '                End If
            '        '            End If
            '        '            'YFC 20260106 === REMARK KARENA TIDAK PERLU DIKURANGI DENGAN REPORT DATE UNTUK DATA TERAKHIR JIKA END SECTIONNYA NULL JADI DI SKIP SAJA
            '        '        End If

            '        '        If Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
            '        '            endDateTemp = Convert.ToDateTime(dtDrillingPhase.Rows(intI)("End_Section_Date"))
            '        '        End If
            '        '    Next

            '        '    totalDaysfromWellPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromWell, False, bv.BaseKey))
            '        'Else
            '        '    dblTotalDaysfromWell = Nothing

            '        '    totalDaysfromWellPropList.Add(New BaseProperty.ValueObject(dblTotalDaysfromWell, False, bv.BaseKey))
            '        'End If

            '        ''For Batch Drilling Rig 
            '        'sql = <temp>
            '        '    select c.Phase, e.ContractorName, c.Rig_Name, c.Rig_RT_Above_Datum
            '        '            , c.Rig_KB_Above_Datum, c.Date_Time_On_Contract, c.Date_Time_Off_Contract, c.Date_Time_On_Location, c.Date_Time_Off_Location
            '        '            , c.Date_Time_Rig_Released 
            '        '    from Well_Table a 
            '        '            inner join tblSideTrack b on a.seq = b.wellID 
            '        '            inner join Drilling_Rig c on b.holeid = c.holeid  
            '        '            inner join LU_ContractorTypeLink d on c.ContractorTypeLinkID = d.ContractorTypeLinkID
            '        '            inner join LU_MasterContractors e on d.ContractorID  = e.ContractorID
            '        '    where c.HoleID = <%= SqlGUID(bv.BaseKey) %> and IsBatchDrilling = 1
            '        '    order by Phase, Rig_RT_Above_Datum
            '        '  </temp>.Value
            '        'Dim dtRig = Me.Repository.GetDataTable(sql)

            '        'If dtRig.Rows.Count > 0 Then
            '        '    dblTotalDaysContract = 0
            '        '    dblTotalDaysLocation = 0

            '        '    For intI As Integer = 0 To dtRig.Rows.Count - 1

            '        '        If Not (IsDBNull(dtRig.Rows(intI)("Date_Time_On_Contract")) Or dtRig.Rows(intI)("Date_Time_On_Contract") Is Nothing) And Not (IsDBNull(dtRig.Rows(intI)("Date_Time_Off_Contract")) Or dtRig.Rows(intI)("Date_Time_Off_Contract") Is Nothing) Then
            '        '            dblTotalDaysContract += rep.GetDays(CDate(dtRig.Rows(intI)("Date_Time_On_Contract")), CDate(dtRig.Rows(intI)("Date_Time_Off_Contract"))) 'dblDays
            '        '        End If


            '        '        If Not (IsDBNull(dtRig.Rows(intI)("Date_Time_On_Location")) Or dtRig.Rows(intI)("Date_Time_On_Location") Is Nothing) And Not (IsDBNull(dtRig.Rows(intI)("Date_Time_Off_Location")) Or dtRig.Rows(intI)("Date_Time_Off_Location") Is Nothing) Then
            '        '            dblTotalDaysLocation += rep.GetDays(CDate(dtRig.Rows(intI)("Date_Time_On_Location")), CDate(dtRig.Rows(intI)("Date_Time_Off_Location"))) 'dblDays
            '        '        End If
            '        '    Next
            '        'End If


            '        'Else
            '        '    dblTotalCost = Nothing
            '        '    dblAverageCost = Nothing

            '        '    dblTotalDaysfromSpud = Nothing
            '        '    dblTotalDaysfromWell = Nothing


            '    End If

            '    'totalTimeList.Add(New BaseProperty.ValueObject(dblTotalTime, False, bv.BaseKey))
            '    'totalCumulativeTimeList.Add(New BaseProperty.ValueObject(dblTotalCummulativeTime, False, bv.BaseKey))

            '    'totalCostPropList.Add(New BaseProperty.ValueObject(dblTotalCummulativeCost, False, bv.BaseKey))
            '    'averageCostPropList.Add(New BaseProperty.ValueObject(dblAverageCost, False, bv.BaseKey))

            '    'totalDaysContractPropList.Add(New BaseProperty.ValueObject(dblTotalDaysContract, False, bv.BaseKey))
            '    'totalDaysLocationPropList.Add(New BaseProperty.ValueObject(dblTotalDaysLocation, False, bv.BaseKey))

            '    i += 1
            'Next

            'PropertyList.Add(New StringProperty("Phase", "Phase", Me, phasePropList))
            'PropertyList.Add(New StringProperty("Well_Section", "Well Section", Me, wellSectionPropList))

            'PropertyList.Add(New DateTimeProperty("Start_Section_Date", "Start Section Date", Me, startSectionPropList))
            'SetLookupKey("Start_Section_Date")
            'SetReportFormat("Start_Section_Date", "dd-MMM-yyyy HH:mm")

            'PropertyList.Add(New DateTimeProperty("End_Section_Date", "End Section Date", Me, endSectionPropList))
            'SetLookupKey("End_Section_Date")
            'SetReportFormat("End_Section_Date", "dd-MMM-yyyy HH:mm")

            'PropertyList.Add(New StringProperty("Comments", "Comments", Me, commentsPropList))

            'Me.PropertyList.Add(New DateTimeProperty("Spud_Date", "Date Spud", Me, dateFromSpudList))
            'Me.SetLookupKey("Spud_Date")
            'Me.SetReportFormat("Spud_Date", "dd-MMM-yyyy HH:mm")

            'PropertyList.Add(New DoubleProperty("TotalDaysfromSpud", "Total Days from Spud", Me, totalDaysfromSpudPropList))
            'SetKeyOverride("TotalDaysfromSpud", "Morning_Report_Table")
            'SetReportFormat("TotalDaysfromSpud", "0.00")

            'PropertyList.Add(New DoubleProperty("TotalDaysfromWell", "Total Days from Well", Me, totalDaysfromWellPropList))
            'SetKeyOverride("TotalDaysfromWell", "Morning_Report_Table")
            'SetReportFormat("TotalDaysfromWell", "0.00")

            'PropertyList.Add(New DoubleProperty("TotalCost", "Total Cost", Me, totalCostPropList))
            'SetKeyOverride("TotalCost", "Morning_Report_Table")
            'SetReportFormat("TotalCost", "0.00")

            'PropertyList.Add(New DoubleProperty("AverageCost", "Average Cost", Me, averageCostPropList))
            'SetKeyOverride("AverageCost", "Morning_Report_Table")
            'SetReportFormat("AverageCost", "0.00")

            'PropertyList.Add(New DoubleProperty("TotalTime", "Total Time", Me, totalTimeList))
            'SetKeyOverride("TotalTime", "Morning_Report_Table")
            'SetReportFormat("TotalTime", "0.00")

            'PropertyList.Add(New DoubleProperty("TotalCummulativeTime", "Cummulative Elapsed Time", Me, totalCumulativeTimeList))
            'SetKeyOverride("TotalCummulativeTime", "Morning_Report_Table")
            'SetReportFormat("TotalCummulativeTime", "0.00")

            'PropertyList.Add(New DoubleProperty("Total_Days_on_Contract", "Total Days on Contract", Me, totalDaysContractPropList))
            'SetKeyOverride("Total_Days_on_Contract", "Drilling_Rig")
            'SetReportFormat("Total_Days_on_Contract", "0.00")

            'PropertyList.Add(New DoubleProperty("Total_Days_on_Location", "Total Days on Location", Me, totalDaysLocationPropList))
            'SetKeyOverride("Total_Days_on_Location", "Drilling_Rig")
            'SetReportFormat("Total_Days_on_Location", "0.00")

            SetReportFormat("Start_Section_Date", "dd-MMM-yyyy HH:mm")
            SetReportFormat("End_Section_Date", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_On_Contract", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_Off_Contract", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_On_Location", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_Off_Location", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_Rig_Released", "dd-MMM-yyyy HH:mm")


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
            Return "Batch Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BatchDrilling"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "MultiWells"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the date and cost for batch drilling for a well"
        End Get
    End Property
End Class
