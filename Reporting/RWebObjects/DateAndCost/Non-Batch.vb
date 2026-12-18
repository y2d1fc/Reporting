Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty


Public Class Non_Batch
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        select 
	                        a.Seq As 'FilterKey', a.Spud_Date, a.Date_TD_Reached, a.Cost_Code, a.AFE_Amount, a.PreDrilling_Cost
	                        , a.PostDrilling_Cost, c.ContractorName, a.Rig_Name, a.Rig_RT_above_Datum, a.Rig_KB_above_Datum
	                        , a.DateOnContract, a.Date_on_Location, a.Date_TD_Reached as Date_off_Location, a.DateOffContract, a.Date_Finished 
                        from Well_Table a 
                            left join LU_ContractorTypeLink b on a.ContractorTypeLinkID = b.ContractorTypeLinkID 
                            left join LU_MasterContractors c on b.ContractorID = c.ContractorID
                        where Seq = <%= SqlGUID(wellDefn.WellId) %> and (IsBatchDrilling = 0 or IsBatchDrilling is null)
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Dim costCode As BaseProperty = GetProperty("Cost_Code")
            Dim dblTotalCost As Double = 0
            Dim dblAverageCost As Double = 0
            Dim dblDaysOnContract As Double = 0
            Dim dblDaysOnLocation As Double = 0
            Dim dblDaysFromSpud As Double = 0
            Dim i As Integer = 0
            Dim totalCostPropList As New List(Of BaseProperty.ValueObject)
            Dim averageCostPropList As New List(Of BaseProperty.ValueObject)
            Dim daysOnContractPropList As New List(Of BaseProperty.ValueObject)
            Dim daysOnLocationPropList As New List(Of BaseProperty.ValueObject)
            Dim daysFromSpudPropList As New List(Of BaseProperty.ValueObject)
            Dim dblMinute As Double = 0
            Dim dblHours As Double = 0
            Dim dblDays As Double = 0
            For Each bv As BaseProperty.ValueObject In costCode.BaseValues
                If Not bv.BaseValue Is Nothing Then
                    Dim startDate1 As BaseProperty = GetProperty("DateOnContract")
                    Dim endDate1 As BaseProperty = GetProperty("DateOffContract")
                    'If Not IsDBNull(startDate1.BaseValues(i).BaseValue) And Not IsDBNull(endDate1.BaseValues(i).BaseValue) Then
                    If startDate1.BaseValues(i).BaseValue IsNot Nothing And endDate1.BaseValues(i).BaseValue IsNot Nothing Then
                        Dim dtStartDate1 As DateTime = CDate(startDate1.BaseValues(i).BaseValue)
                        Dim dtEndDate1 As DateTime = CDate(endDate1.BaseValues(i).BaseValue)

                        dblMinute = DateDiff(DateInterval.Second, dtStartDate1, dtEndDate1)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                        dblDaysOnContract = dblDays
                        'dblDaysOnContract = DateDiff(DateInterval.Day, dtStartDate1, dtEndDate1)
                    Else
                        Dim dtStartDate11 As DateTime = CDate(startDate1.BaseValues(i).BaseValue)
                        Dim dtEndDate11 As DateTime = Date.Now

                        dblMinute = DateDiff(DateInterval.Second, dtStartDate11, dtEndDate11)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                        dblDaysOnContract = dblDays

                        'dblDaysOnContract = Nothing
                    End If

                    Dim startDate2 As BaseProperty = GetProperty("Date_on_Location")
                    Dim endDate2 As BaseProperty = GetProperty("Date_Finished")

                    'If Not IsDBNull(startDate2.BaseValues(i).BaseValue) And Not IsDBNull(endDate2.BaseValues(i).BaseValue) Then
                    If startDate2.BaseValues(i).BaseValue IsNot Nothing And endDate2.BaseValues(i).BaseValue IsNot Nothing Then
                        Dim dtStartDate2 As DateTime = CDate(startDate2.BaseValues(i).BaseValue)
                        Dim dtEndDate2 As DateTime = CDate(endDate2.BaseValues(i).BaseValue)

                        dblMinute = DateDiff(DateInterval.Second, dtStartDate2, dtEndDate2)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                        dblDaysOnLocation = dblDays
                        'dblDaysOnLocation = DateDiff(DateInterval.Day, dtStartDate2, dtEndDate2)
                    Else
                        Dim dtStartDate21 As DateTime = CDate(startDate2.BaseValues(i).BaseValue)
                        Dim dtEndDate21 As DateTime = Date.Now

                        dblMinute = DateDiff(DateInterval.Second, dtStartDate21, dtEndDate21)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                        dblDaysOnLocation = dblDays

                        'dblDaysOnLocation = Nothing
                    End If



                    Dim startDate3 As BaseProperty = GetProperty("Spud_Date")
                    Dim endDate3 As BaseProperty = GetProperty("Date_Finished")

                    'If Not IsDBNull(startDate3.BaseValues(i).BaseValue) And Not IsDBNull(endDate3.BaseValues(i).BaseValue) Then
                    If startDate3.BaseValues(i).BaseValue IsNot Nothing And endDate3.BaseValues(i).BaseValue IsNot Nothing Then
                        Dim dtStartDate3 As DateTime = CDate(startDate3.BaseValues(i).BaseValue)
                        Dim dtEndDate3 As DateTime = CDate(endDate3.BaseValues(i).BaseValue)

                        dblMinute = DateDiff(DateInterval.Second, dtStartDate3, dtEndDate3)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                        dblDaysFromSpud = dblDays
                        'dblDaysFromSpud = DateDiff(DateInterval.Day, dtStartDate3, dtEndDate3)
                    Else
                        Dim dtStartDate31 As DateTime = CDate(startDate3.BaseValues(i).BaseValue)
                        Dim dtEndDate31 As DateTime = Date.Now

                        dblMinute = DateDiff(DateInterval.Second, dtStartDate31, dtEndDate31)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                        dblDaysFromSpud = dblDays

                        'dblDaysFromSpud = Nothing
                    End If



                    Dim totalCostSql = <temp>
                                        select 
                                            sum(Daily_Cost) as Daily_Cost
                                        from Morning_Report_Table a 
                                            inner join tblSideTrack b on a.HoleID = b.HoleID
                                        where a.HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                            and b.WellID = <%= SqlGUID(wellDefn.WellId) %>
                                       </temp>.Value

                    Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                    If totalCost.Rows.Count > 0 Then
                        If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                            dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                            If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost"))) Then
                                dblTotalCost += CDbl(dt.Rows(0).Item(dt.Columns("PreDrilling_Cost")))
                            End If
                            If Not IsDBNull(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost"))) Then
                                dblTotalCost += CDbl(dt.Rows(0).Item(dt.Columns("PostDrilling_Cost")))
                            End If

                        Else
                            dblTotalCost = Nothing
                        End If
                    Else
                        dblTotalCost = Nothing
                    End If

                    Dim averageCostSql = <temp>
                                        select 
                                            avg(Daily_Cost) as Daily_Cost
                                        from Morning_Report_Table a 
                                            inner join tblSideTrack b on a.HoleID = b.HoleID
                                        where a.HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                            and b.WellID = <%= SqlGUID(wellDefn.WellId) %>
                                         </temp>.Value

                    Dim averageCost = Me.Repository.GetDataTable(averageCostSql)
                    If averageCost.Rows.Count > 0 Then
                        If Not IsDBNull(averageCost.Rows(0).Item(averageCost.Columns("Daily_Cost"))) Then
                            dblAverageCost = CDbl(averageCost.Rows(0).Item(averageCost.Columns("Daily_Cost")))
                        Else
                            dblAverageCost = Nothing
                        End If
                    Else
                        dblAverageCost = Nothing
                    End If
                Else
                    dblTotalCost = Nothing
                    dblAverageCost = Nothing
                End If



                totalCostPropList.Add(New BaseProperty.ValueObject(dblTotalCost, False, bv.BaseKey))
                averageCostPropList.Add(New BaseProperty.ValueObject(dblAverageCost, False, bv.BaseKey))
                daysOnContractPropList.Add(New BaseProperty.ValueObject(dblDaysOnContract, False, bv.BaseKey))
                daysOnLocationPropList.Add(New BaseProperty.ValueObject(dblDaysOnLocation, False, bv.BaseKey))
                daysFromSpudPropList.Add(New BaseProperty.ValueObject(dblDaysFromSpud, False, bv.BaseKey))
                i += 1
            Next

            SetReportFormat("Rig_RT_above_Datum", "0.00")
            SetReportFormat("Rig_KB_above_Datum", "0.00")

            PropertyList.Add(New DoubleProperty("TotalCost", "Total Cost", Me, totalCostPropList))
            SetKeyOverride("TotalCost", "Morning_Report_Table")
            SetReportFormat("TotalCost", "0")

            PropertyList.Add(New DoubleProperty("AverageCost", "Average Cost", Me, averageCostPropList))
            SetKeyOverride("AverageCost", "Morning_Report_Table")
            SetReportFormat("AverageCost", "0")

            PropertyList.Add(New DoubleProperty("DaysOnContract", "Days On Contract", Me, daysOnContractPropList))
            SetKeyOverride("DaysOnContract", "Well_Table")
            SetReportFormat("DaysOnContract", "0.00")

            PropertyList.Add(New DoubleProperty("DaysOnLocation", "Days On Location", Me, daysOnLocationPropList))
            SetKeyOverride("DaysOnLocation", "Well_Table")
            SetReportFormat("DaysOnLocation", "0.00")

            PropertyList.Add(New DoubleProperty("DaysFromSpud", "Days From Spud", Me, daysFromSpudPropList))
            SetKeyOverride("DaysFromSpud", "Well_Table")
            SetReportFormat("DaysFromSpud", "0.00")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

            'PropertyList.Sort()
            'PropertyList.OrderBy()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Non Batch Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "Non_Batch"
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
            Return "Contains the date and cost for non-batch drilling for a well"
        End Get
    End Property

End Class
