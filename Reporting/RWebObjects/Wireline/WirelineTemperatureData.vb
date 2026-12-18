Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WirelineTemperatureData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim sql = <temp>
                        SELECT 
                            Wireline_Run_Table.WHAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite, 
                            Wireline_Run_Table.Run_Number, 
                            Wireline_Run_Table.Run_Date, 
                            Wireline_Run_Table.Tool_String,
                            Wireline_Run_Table.Date_Time_On_Bottom, 
                            Wireline_Run_Table.Max_BHT, 
                            Wireline_Run_Table.MaxBHTDepth,
                            Wireline_Mud_Table.Date_Mud_Check, 
                            Wireline_Mud_Table.Date_Time_Circ_Stopped, 
                            Wireline_Mud_Table.Circ_Time,
                            Wireline_Mud_Table.WMAuto 
                        FROM 
                            Wireline_Run_Table 
                            INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN Wireline_Mud_Table ON Wireline_Run_Table.WMAuto = Wireline_Mud_Table.WMAuto
                        WHERE 
                            <%= createSQLFilter("Wireline_Run_Table.WHAuto") %> AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Wireline_Run_Table.WHAuto, 
                            Date_Mud_Check,
                            Date_Time_On_Bottom
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            '//ARS-20120112
            'adding Ellapsed field (= interval between DateTimeStart and DateTimeEnd)
            'its value in hh:mm format
            Dim bpStart As BaseProperty = GetProperty("Date_Time_Circ_Stopped")
            Dim bpEnd As BaseProperty = GetProperty("Date_Time_On_Bottom")
            Dim bpEllapsed As New List(Of BaseProperty.ValueObject)

            '//ARS-20120224
            'adding Elapsed_Per_Circ
            Dim bpCircTime As BaseProperty = GetProperty("Circ_Time")       'saved value in db is in second
            Dim bpT_tx_t As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim dtStart As DateTime
                    Dim dtEnd As DateTime
                    Dim dtEllapsed As TimeSpan
                    Dim strEllapsed As String = String.Empty
                    Dim dblEllapsed As Double = 0.0

                    '//ARS-20120224
                    Dim dblCircTime As Double = 0.0
                    Dim dblT_tx_t As Double = 0.0

                    If Not bpStart.BaseValues(i).ValueIsNull Then
                        dtStart = CType(bpStart.BaseValues(i).BaseValue, DateTime)
                        If Not bpEnd.BaseValues(i).ValueIsNull Then
                            dtEnd = CType(bpEnd.BaseValues(i).BaseValue, DateTime)
                            dtEllapsed = dtEnd.Subtract(dtStart)

                            'strEllapsed = String.Format("0.00", dtEllapsed.TotalMinutes / 60)
                            dblEllapsed = dtEllapsed.TotalMinutes / 60
                        End If
                    End If

                    '//ARS-20120224
                    dblCircTime = CType(bpCircTime.BaseValues(i).BaseValue, Double) / 3600      'convert dblCircTime in hour
                    dblT_tx_t = dblEllapsed / (dblEllapsed + dblCircTime)

                    bpEllapsed.Add(New BaseProperty.ValueObject(dblEllapsed, False, bpStart.BaseValues(i).BaseKey))
                    bpT_tx_t.Add(New BaseProperty.ValueObject(dblT_tx_t, False, bpStart.BaseValues(i).BaseKey)) '//ARS-20120224

                Next
                PropertyList.Add(New DoubleProperty("Time_Since_Circ_Stop", "Time_Since_Circ_Stop", Me, bpEllapsed))
                PropertyList.Add(New DoubleProperty("T_Tx_t", "t / (tx + t)", Me, bpT_tx_t))    '//ARS-20120224

            End If

            SetReportFormat("Time_Since_Circ_Stop", "hh:mm")

            '//end of ARS-20120112


            SetReportFormat("Date_Time_Circ_Stopped", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_On_Bottom", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Max_BHT", "0.00")
            SetReportFormat("MaxBHTDepth", "0.0")

            SetReportFormat("Circ_Time", "0.00")
            SetLookupKeyFull("Circ_Time", "Wireline_Mud_Table")

            SetReportFormat("Time_Since_Circ_Stop", "0.00")
            SetReportFormat("T_Tx_t", "0.0000") '//ARS-20120224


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
            Return "Wireline Temperature Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineTemperatureData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline temperature data for a well"
        End Get
    End Property
End Class
