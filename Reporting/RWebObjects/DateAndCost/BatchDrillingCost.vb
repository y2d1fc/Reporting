Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class BatchDrillingCost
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
	                        Seq As 'FilterKey', Cost_Code, AFE_Amount, PreDrilling_Cost, PostDrilling_Cost 
                        from Well_Table where Seq = <%= SqlGUID(wellDefn.WellId) %> and IsBatchDrilling = 1 
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)



            Dim costCode As BaseProperty = GetProperty("Cost_Code")
            Dim dblTotalCost As Double = 0
            Dim dblAverageCost As Double = 0
            Dim i As Integer = 0
            Dim totalCostPropList As New List(Of BaseProperty.ValueObject)
            Dim averageCostPropList As New List(Of BaseProperty.ValueObject)
            Dim dblTotalTime As Double = 0
            Dim dblTotalCummulativeTime As Double = 0
            Dim dblTotalCummulativeCost As Double = 0
            Dim dblMinute As Double = 0
            Dim dblHours As Double = 0
            Dim dblDays As Double = 0
            Dim b6AM As Boolean
            
            Dim sStartDate As String = ""
            Dim sStartDateSectionForDays As String = ""
            Dim sEndDate As String = ""
            Dim sPembandingStartDate As String = ""
            Dim sPembangingEndDate As String = ""
            Dim dtEndDateTemp As String = ""


            For Each bv As BaseProperty.ValueObject In costCode.BaseValues
                If Not bv.BaseValue Is Nothing Then
                    Dim sqlDrillingPhase = <temp>
                                select HoleID As 'FilterKey', Start_Section_Date, End_Section_Date, IsSpud, IsTdReached
                                    from Drilling_Phase c 
                                where c.HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                order by c.Phase, c.Start_Section_Date
                              </temp>.Value
                    Dim dtDrillingPhase = Me.Repository.GetDataTable(sqlDrillingPhase)

                    For intI As Integer = 0 To dtDrillingPhase.Rows.Count - 1
                        dblTotalTime = 0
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

                                dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))) 'dblDays

                                dblTotalCummulativeTime += dblTotalTime

                                Dim totalCostSql = <temp>
                                            select 
                                                sum(Daily_Cost) as Daily_Cost
                                            from Morning_Report_Table 
                                            where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                and Report_Date between '<%= Format(CDate(sStartDate), formatDateOnly) %>' and '<%= Format(CDate(sEndDate), formatDateOnly) %>' 
                                            </temp>.Value

                                Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                                If totalCost.Rows.Count > 0 Then
                                    If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                                        dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                                    End If
                                End If

                                dblTotalCummulativeCost += dblTotalCost
                            End If

                            dtEndDateTemp = sPembangingEndDate
                        Else
                            If intI = dtDrillingPhase.Rows.Count - 1 Then
                                If IsDBNull(dtDrillingPhase.Rows(intI)("IsSpud")) And IsDBNull(dtDrillingPhase.Rows(intI)("IsTdReached")) Then
                                    sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
                                    sPembandingStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatPembandingDate)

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
                                            dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours) 'dblDays
                                        Else
                                            dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + SixHours) 'dblDays
                                        End If
                                    Else
                                        dblTotalTime = 0
                                    End If

                                    dblTotalCummulativeTime += dblTotalTime

                                    If dtEndDateTemp <> "" Then
                                        If CDate(dtEndDateTemp) = CDate(sPembandingStartDate) Then
                                            sStartDate = Format(DateAdd("d", 1, CDate(sStartDate)), formatDate)
                                        End If
                                    End If

                                    If IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                                        sEndDate = Format(CDate(reportDate.Rows(0)("Report_Date")), formatDate)
                                    Else
                                        sEndDate = Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatDate)
                                    End If

                                    Dim totalCostSql = <temp>
                                            select 
                                                sum(Daily_Cost) as Daily_Cost
                                            from Morning_Report_Table 
                                            where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                and Report_Date between '<%= Format(CDate(sStartDate), formatDateOnly) %>' and '<%= Format(CDate(sEndDate), formatDateOnly) %>' 
                                            </temp>.Value

                                    Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                                    If totalCost.Rows.Count > 0 Then
                                        If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                                            dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                                        End If
                                    End If

                                    dblTotalCummulativeCost += dblTotalCost
                                End If
                            End If
                        End If
                    Next

                    If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost"))) Then
                        dblTotalCummulativeCost += CDbl(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost")))
                    End If
                    If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost"))) Then
                        dblTotalCummulativeCost += CDbl(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost")))
                    End If

                    dblAverageCost = dblTotalCummulativeCost / dblTotalCummulativeTime
                Else
                    dblTotalCost = Nothing
                    dblAverageCost = Nothing
                End If

                totalCostPropList.Add(New BaseProperty.ValueObject(dblTotalCummulativeCost, False, bv.BaseKey))
                averageCostPropList.Add(New BaseProperty.ValueObject(dblAverageCost, False, bv.BaseKey))
                i += 1
            Next

            

            PropertyList.Add(New DoubleProperty("TotalCost", "Total Cost", Me, totalCostPropList))
            SetKeyOverride("TotalCost", "Morning_Report_Table")
            SetReportFormat("TotalCost", "0.00")

            PropertyList.Add(New DoubleProperty("AverageCost", "Average Cost", Me, averageCostPropList))
            SetKeyOverride("AverageCost", "Morning_Report_Table")
            SetReportFormat("AverageCost", "0.00")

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
            Return "Batch Drilling Cost"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BatchDrillingCost"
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
            Return "Contains the date and cost for batch drilling cost for a well"
        End Get
    End Property
End Class
