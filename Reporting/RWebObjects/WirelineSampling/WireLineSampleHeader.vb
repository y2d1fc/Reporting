Imports System.Data.SqlClient

Public Class WirelineSampleHeader
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim rt As Double = wellDefn.RigRtAboveDatum

            Dim sql = <temp>
                SELECT 
                    R.WRAuto AS 'FilterKey', 
                    Wireline_Header_Table.Suite,
                    R.Run_number,
                    Pretest_Number,
                    Pretest_Depth_MD,
                    Pretest_Depth_TVDSS, 
                    Pretest_Depth_TVDSS - <%= rt.ToString %> AS 'Pretest_Depth_TVD_elevationCode', 
                    SampleNumber, 
                    FSIP_psia,
                    Gauge_Temperature,Mobility, 
                    Volume_Pumped, 
                    OFA_Colour, 
                    OFA_Fluid_Type, 
                    Resistivity_Initial, 
                    Resistivity_End, 
                    Start_Pumpout_Time, 
                    End_Pumpout_Time, 
                    Open_To_Chamber_Time, 
                    Seal_Chamber_Time, 
                    SampleDate, 
                    ChamberSize, 
                    ChamberNumber, 
                    ChamberPressurepsig, 
                    WST.Comments AS 'Sample_Comments', 
                    WST.SampleType
                FROM
                    Wireline_Pressure_Data_Table AS WPD 
                    INNER JOIN Wireline_Run_Table AS R ON WPD.WRAuto = R.WRAuto 
                    INNER JOIN Wireline_Sample_Table AS WST ON WST.WPDAuto = WPD.WPDAuto 
                    INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto 
                    INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                WHERE 
                    <%= createSQLFilter("R.WRAuto") %> AND 
                    WST.WSAuto IN (
                        SELECT 
                            WSAuto
                        FROM 
                            Wireline_Pressure_Data_Table AS WPD, 
                            Wireline_Run_Table AS R2, 
                            Wireline_Sample_Table AS WST  
                        WHERE 
                            R2.WRAuto = R.WRAuto AND 
                            WPD.WRAuto = R2.WRAuto AND 
                            WST.WPDAuto = WPD.WPDAuto  
                    ) AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                ORDER BY 
                    R.WRAuto, 
                    WPD.Pretest_Number, 
                    samplenumber
              </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("Pretest_Depth_MD", "0.0")
            SetReportFormat("Pretest_Depth_TVDSS", "0.0")

            SetReportFormat("Pretest_Depth_TVD_elevationCode", "0.0")
            SetColumnHeader("Pretest_Depth_TVD_elevationCode", "Pretest Depth TVD" & wellDefn.ElevationCode)
            SetKeyOverride("Pretest_Depth_TVD_elevationCode", BaseTableName + "Pretest_Depth_TVDSS")

            SetReportFormat("FSIP_psia", "0.0")
            SetReportFormat("Gauge_Temperature", "0.00")
            SetReportFormat("Mobility", "0.00")

            SetReportFormat("Resistivity_Initial", "0.00")
            SetReportFormat("Volume_Pumped", "0.00")
            SetReportFormat("Resistivity_End", "0.00")

            SetReportFormat("SampleDate", "dd-MMM-yyyy HH:mm:ss")
            SetReportFormat("ChamberSize", "0.00")
            SetReportFormat("ChamberPressurepsig", "0.00")

            SetKeyOverride("ChamberSize", "Wireline_Sample_TableChamberSize")
            SetKeyOverride("ChamberPressurepsig", "Wireline_Sample_TableChamberPressurepsig")

            'Generate custom properties if required
            '
            Dim startPumpOutTime As BaseProperty = GetProperty("Start_Pumpout_Time")
            Dim endPumpOutTime As BaseProperty = GetProperty("End_Pumpout_Time")

            Dim openToChamberTime As BaseProperty = GetProperty("Open_To_Chamber_Time")
            Dim sealChamberTime As BaseProperty = GetProperty("Seal_Chamber_Time")

            Dim pumpingTimePropList As New List(Of BaseProperty.ValueObject)
            Dim samplingTimePropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim pumpTime As String = String.Empty
                    If Not startPumpOutTime.BaseValues(i).ValueIsNull AndAlso Not endPumpOutTime.BaseValues(i).ValueIsNull Then
                        pumpTime = (DateDiff("s", DirectCast(startPumpOutTime.BaseValues(i).BaseValue, DateTime), DirectCast(endPumpOutTime.BaseValues(i).BaseValue, DateTime)) / 60).ToString("0.00") & " Mins"
                        pumpingTimePropList.Add(New BaseProperty.ValueObject(pumpTime, False, startPumpOutTime.BaseValues(i).BaseKey))
                    Else
                        pumpingTimePropList.Add(New BaseProperty.ValueObject(pumpTime, True, startPumpOutTime.BaseValues(i).BaseKey))
                    End If

                    Dim sampleTime As String = String.Empty
                    If Not openToChamberTime.BaseValues(i).ValueIsNull AndAlso Not sealChamberTime.BaseValues(i).ValueIsNull Then
                        sampleTime = (DateDiff("s", DirectCast(openToChamberTime.BaseValues(i).BaseValue, DateTime), DirectCast(sealChamberTime.BaseValues(i).BaseValue, DateTime)) / 60).ToString("0.00") & " Mins"
                        samplingTimePropList.Add(New BaseProperty.ValueObject(sampleTime, False, openToChamberTime.BaseValues(i).BaseKey))
                    Else
                        samplingTimePropList.Add(New BaseProperty.ValueObject(sampleTime, True, openToChamberTime.BaseValues(i).BaseKey))
                    End If




                Next

                PropertyList.Add(New StringProperty("PumpTime", "Pump Time", Me, pumpingTimePropList))
                PropertyList.Add(New StringProperty("SampleTime", "Sample Time", Me, samplingTimePropList))


            End If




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
            Return "Wireline Sample Header"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineSampleHeader"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Pressure_Data_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Sampling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line sampling header data for a well"
        End Get
    End Property
End Class
