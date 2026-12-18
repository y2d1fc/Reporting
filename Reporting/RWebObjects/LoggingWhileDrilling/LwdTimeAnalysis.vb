Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdTimeAnalysis
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql =
                <temp>
                    SELECT 
                        header.LWDHeader_ID AS 'FilterKey',
                        header.RunNo, 
                        DateTimeIn,
                        DateTimeOut,
                        TotDrillingTime,
                        TotWipingTime,
                        TotTrippingTime,
                        TotPumpTime,
                        TotDownTime,
                        TotLostTime,
                        TotInvisibleLostTime
                    FROM 
                        LWD_TIME_DATA 
                        INNER JOIN lwd_header AS header ON LWD_TIME_DATA.LWDHeader_ID = header.LWDHeader_ID 
                    WHERE 
                        <%= createSQLFilter("header.LWDHeader_ID") %>
                    ORDER BY 
                        header.RunNo
                </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("DateTimeIn", "dd-MMM-yyyy HH:mm")
            SetReportFormat("DateTimeOut", "dd-MMM-yyyy HH:mm")

            SetReportFormat("TotDrillingTime", "0.00")
            SetReportFormat("TotWipingTime", "0.00")
            SetReportFormat("TotTrippingTime", "0.00")
            SetReportFormat("TotPumpTime", "0.00")
            SetReportFormat("TotDownTime", "0.00")
            SetReportFormat("TotLostTime", "0.00")
            SetReportFormat("TotInvisibleLostTime", "0.00")



            'Custom properties
            Dim dateTimeIn As BaseProperty = GetProperty("DateTimeIn")
            Dim dateTimeOut As BaseProperty = GetProperty("DateTimeOut")

            Dim holeTimePropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim holeTime As Double = 0
                    If Not dateTimeIn.BaseValues(i).ValueIsNull AndAlso Not dateTimeOut.BaseValues(i).ValueIsNull Then
                        holeTime = DateDiff("n", DirectCast(dateTimeIn.BaseValues(i).BaseValue, DateTime), DirectCast(dateTimeOut.BaseValues(i).BaseValue, DateTime)) / 60
                        holeTimePropList.Add(New BaseProperty.ValueObject(holeTime, False, dateTimeIn.BaseValues(i).BaseKey))
                    Else
                        holeTimePropList.Add(New BaseProperty.ValueObject(holeTime, True, dateTimeIn.BaseValues(i).BaseKey))
                    End If




                Next

                PropertyList.Add(New DoubleProperty("HoleTime", "Hole Time", Me, holeTimePropList))


            End If

            SetReportFormat("HoleTime", "0.00")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "DateTimeIn"
                        bp.DisplayName = "Date In"

                    Case "DateTimeOut"
                        bp.DisplayName = "Date Out"

                    Case "TotDrillingTime"
                        bp.DisplayName = "Total Drilling Time"

                    Case "TotWipingTime"
                        bp.DisplayName = "Total Wiping Time"
                    Case "TotTrippingTime"
                        bp.DisplayName = "Total Tripping Time"
                    Case "TotPumpTime"
                        bp.DisplayName = "Total Pump Time"
                    Case "TotDownTime"
                        bp.DisplayName = "Total Down Time"
                    Case "TotLostTime"
                        bp.DisplayName = "Total Lost Time"
                    Case "TotInvisibleLostTime"
                        bp.DisplayName = "Total Invisible Lost Time"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Time Analysis"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDTimeAnalysis"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_TIME_DATA"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD Time Analysis data for a well"
        End Get
    End Property
End Class
