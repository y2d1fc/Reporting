Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class BatchDrillingRig
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        select c.HoleID As 'FilterKey', c.Phase, e.ContractorName, c.Rig_Name, c.Rig_RT_Above_Datum
                                , c.Rig_KB_Above_Datum, c.Date_Time_On_Contract, c.Date_Time_Off_Contract, c.Date_Time_On_Location, c.Date_Time_Off_Location
                                , c.Date_Time_Rig_Released 
                        from Well_Table a 
                                inner join tblSideTrack b on a.seq = b.wellID 
                                inner join Drilling_Rig c on b.holeid = c.holeid  
                                inner join LU_ContractorTypeLink d on c.ContractorTypeLinkID = d.ContractorTypeLinkID
                                inner join LU_MasterContractors e on d.ContractorID  = e.ContractorID
                        where c.HoleID = <%= SqlGUID(wellDefn.HoleId) %> and IsBatchDrilling = 1
                        order by Phase, Rig_RT_Above_Datum
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Dim phase As BaseProperty = GetProperty("Phase")
            Dim dblTotalDaysContract As Double = 0
            Dim dblTotalDaysLocation As Double = 0
            Dim totalDaysContractPropList As New List(Of BaseProperty.ValueObject)
            Dim totalDaysLocationPropList As New List(Of BaseProperty.ValueObject)
            Dim dblMinute As Double = 0
            Dim dblHours As Double = 0
            Dim dblDays As Double = 0

            Dim i As Integer = 0
            For Each bv As BaseProperty.ValueObject In phase.BaseValues
                If Not bv.BaseValue Is Nothing Then
                    Dim startDateContract As BaseProperty = GetProperty("Date_Time_On_Contract")
                    Dim endDateContract As BaseProperty = GetProperty("Date_Time_Off_Contract")

                    dblDays = 0

                    If Not (IsDBNull(startDateContract.BaseValues(i).BaseValue) Or startDateContract.BaseValues(i).BaseValue Is Nothing) And Not (IsDBNull(endDateContract.BaseValues(i).BaseValue) Or endDateContract.BaseValues(i).BaseValue Is Nothing) Then
                        'If (Not IsDBNull(startDateContract.BaseValues(i).BaseValue) Or startDateContract.BaseValues(i).BaseValue IsNot Nothing) And (endDateContract.BaseValues(i).BaseValue IsNot Nothing Or endDateContract.BaseValues(i).BaseValue IsNot Nothing) Then
                        Dim dtStartDateContract As DateTime = CDate(startDateContract.BaseValues(i).BaseValue) '   GetValue(bv.BaseKey))
                        Dim dtEndDateContract As DateTime = CDate(endDateContract.BaseValues(i).BaseValue) '   GetValue(bv.BaseKey))

                        dblMinute = DateDiff(DateInterval.Second, dtStartDateContract, dtEndDateContract)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                    End If
                    dblTotalDaysContract = dblDays


                    'dblTotalDaysContract = DateDiff(DateInterval.Day, dtStartDateContract, dtEndDateContract)

                    Dim startDateLocation As BaseProperty = GetProperty("Date_Time_On_Location")
                    Dim endDateLocation As BaseProperty = GetProperty("Date_Time_Off_Location")

                    dblDays = 0
                    If Not (IsDBNull(startDateLocation.BaseValues(i).BaseValue) Or startDateLocation.BaseValues(i).BaseValue Is Nothing) And Not (IsDBNull(endDateLocation.BaseValues(i).BaseValue) Or endDateLocation.BaseValues(i).BaseValue Is Nothing) Then
                        'If (startDateLocation.BaseValues(i).BaseValue IsNot Nothing Or startDateLocation.BaseValues(i).BaseValue IsNot Nothing) And (endDateLocation.BaseValues(i).BaseValue IsNot Nothing Or endDateLocation.BaseValues(i).BaseValue IsNot Nothing) Then
                        Dim dtStartDateLocation As DateTime = CDate(startDateLocation.BaseValues(i).BaseValue) '   GetValue(bv.BaseKey))
                        Dim dtEndDateLocation As DateTime = CDate(endDateLocation.BaseValues(i).BaseValue) '   GetValue(bv.BaseKey))

                        dblMinute = DateDiff(DateInterval.Second, dtStartDateLocation, dtEndDateLocation)
                        dblHours = dblMinute / 3600
                        dblDays = dblHours / 24
                    End If
                    dblTotalDaysLocation = dblDays


                    'dblTotalDaysLocation = DateDiff(DateInterval.Day, dtStartDateLocation, dtEndDateLocation)

                Else
                    dblTotalDaysContract = Nothing
                    dblTotalDaysLocation = Nothing
                End If

                totalDaysContractPropList.Add(New BaseProperty.ValueObject(dblTotalDaysContract, False, bv.BaseKey))
                totalDaysLocationPropList.Add(New BaseProperty.ValueObject(dblTotalDaysLocation, False, bv.BaseKey))

                i += 1
            Next

            SetReportFormat("Rig_RT_Above_Datum", "0.00")
            SetReportFormat("Rig_KB_Above_Datum", "0.00")

            PropertyList.Add(New DoubleProperty("Total_Days_on_Contract", "Total Days on Contract", Me, totalDaysContractPropList))
            SetKeyOverride("Total_Days_on_Contract", "Drilling_Rig")
            SetReportFormat("Total_Days_on_Contract", "0.00")

            PropertyList.Add(New DoubleProperty("Total_Days_on_Location", "Total Days on Location", Me, totalDaysLocationPropList))
            SetKeyOverride("Total_Days_on_Location", "Drilling_Rig")
            SetReportFormat("Total_Days_on_Location", "0.00")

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
            Return "Batch Drilling Rig"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BatchDrillingRig"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Drilling_Rig"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "DateAndCost"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the date and cost for batch drilling rig for a well"
        End Get
    End Property

End Class
