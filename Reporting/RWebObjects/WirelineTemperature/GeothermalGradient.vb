Imports System.Data.SqlClient
Imports System.Data
Imports PDSIHornerPlot



'Geothermal hanya bisa ditampilkan hanya dari insert field karena saat dipilih ada perhitungan lagi di dalamnya
'Sehingga untuk tampil ditampilkan dalam bentuk table karena table sifatnya hanya menampilkan saja


Public Class GeothermalGradient
    Inherits BaseClass


    Public Shared Function getNewValue(ByVal pstrColoumName As String, ByVal hornerTemp As Double, Optional ByVal waterDepth As Double = 0, Optional ByVal loggersDepth As Double = 0, Optional ByVal temperature As Double = 0, Optional ByVal hornerTempMod As Double = 0) As Double
        Dim objGradHornerMod As New clsHornerPlot
        Dim newValue As Double

        Const cHornerModTemp As String = "HornerModTemp"
        Const cGradHorderMod As String = "GradHorderMod"

        getNewValue = newValue

        If pstrColoumName = cHornerModTemp Then
            newValue = hornerTemp * 1.09
        End If

        If pstrColoumName = cGradHorderMod Then
            newValue = objGradHornerMod.getGradientHornerMod(waterDepth, loggersDepth, temperature, hornerTempMod)
        End If

        getNewValue = newValue

        Return getNewValue
    End Function


    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try

            'Dim sql = <temp>
            '    SELECT 
            '        R.WRAuto AS 'FilterKey', 
            '        Wireline_Header_Table.Suite,
            '        Pretest_Result 
            '    FROM 
            '        Wireline_Pressure_Data_Table AS WPD 
            '        INNER JOIN Wireline_Run_Table AS R ON WPD.WRAuto = R.WRAuto
            '        INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto
            '    WHERE 
            '        <%= Me.createSQLFilter("R.WRAuto") %>
            '    ORDER BY 
            '        WPD.Pretest_Number
            '  </temp>.Value

            'Dim dt = Me.Repository.GetDataTable(sql)

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            '//YFC 20120402
            Dim objHornerPlot As New clsHornerPlot

            With objHornerPlot
                .ConnectionString = "Provider=SQLOLEDB.1;Persist Security Info=False;" + rep.dbConnectionString
                .HoleID = wellDefn.HoleId
                .WellID = wellDefn.WellId

                .DisplayUnits = "MetricUnits_Id" ' "ImperialUnits_Id" ' "MetricUnits_Id" ' "InternalUnits_Id" 'UnitId ' "MetricUnits_Id"
                .DisplayOption = DisplayOptionEnum.doGeothermalData
                .TemperatureOption = TemperatureOptionEnum.toUseSeabed
                .ReturnedDataOption = ReturnedDataOptionEnum.rdHorner
                .ApplicationOption = ApplicationOptionEnum.apRWEBReporting
                .GeothermalGradientOption = GeothermalGradientOptionEnum.ggNormalTemperature
                .Calculate()

                'Dim hornerTempArray As Double() = TryCast(.HornerTemperatureArray, Double())
                'Dim hornerModTempArray As Double() = TryCast(.HornerModTemperatureArray, Double())
                'Dim shellTempArray As Double() = TryCast(.ShellTemperatureArray, Double())
                'Dim averageBHTArray As Double() = TryCast(.AverageBHTArray, Double())
                'Dim gradHornerArray As Double() = TryCast(.GradHornerArray, Double())
                'Dim gradHorderModArray As Double() = TryCast(.GradHornerModArray, Double())
                'Dim gradShellArray As Double() = TryCast(.GradShellArray, Double())
                'Dim averageGradListArray As Double() = TryCast(.AverageGradArray, Double())

                Dim hornerTempArray As Object() = TryCast(.HornerTemperatureArray, Object())
                Dim hornerModTempArray As Object() = TryCast(.HornerModTemperatureArray, Object())
                Dim shellTempArray As Object() = TryCast(.ShellTemperatureArray, Object())
                Dim averageBHTArray As Object() = TryCast(.AverageBHTArray, Object())
                Dim gradHornerArray As Object() = TryCast(.GradHornerArray, Object())
                Dim gradHorderModArray As Object() = TryCast(.GradHornerModArray, Object())
                Dim gradShellArray As Object() = TryCast(.GradShellArray, Object())
                Dim averageGradListArray As Object() = TryCast(.AverageGradArray, Object())

                Dim waterDepthArray As Object() = TryCast(.WaterDepthArray, Object())
                Dim loggersDepthArray As Object() = TryCast(.LoggersDepthArray, Object())
                Dim temperatureArray As Object() = TryCast(.TemperatureArray, Object())
                Dim whAutoArray As String() = TryCast(.WHAutoArray, String())
                Dim wmAutoArray As String() = TryCast(.WMAutoArray, String())
                Dim suiteArray As Object() = TryCast(.SuiteArray, Object())
                Dim mudDateArray As Object() = TryCast(.MudDateArray, Object())

                'Dim hornerTempList As New List(Of BaseProperty.ValueObject)
                'Dim hornerModTempList As New List(Of BaseProperty.ValueObject)
                'Dim shellTempList As New List(Of BaseProperty.ValueObject)
                'Dim averageBHTList As New List(Of BaseProperty.ValueObject)
                'Dim waterDepthList As New List(Of BaseProperty.ValueObject)
                'Dim loggersDepthList As New List(Of BaseProperty.ValueObject)
                'Dim temperatureList As New List(Of BaseProperty.ValueObject)
                'Dim gradHornerList As New List(Of BaseProperty.ValueObject)
                'Dim gradHorderModList As New List(Of BaseProperty.ValueObject)
                'Dim gradShellList As New List(Of BaseProperty.ValueObject)
                'Dim averageGradList As New List(Of BaseProperty.ValueObject)
                'Dim whAutoList As New List(Of BaseProperty.ValueObject)
                'Dim wmAutoList As New List(Of BaseProperty.ValueObject)
                'Dim suiteList As New List(Of BaseProperty.ValueObject)
                'Dim mudDateList As New List(Of BaseProperty.ValueObject)

                Const cHornerTemp As String = "HornerTemp"
                Const cHornerModTemp As String = "HornerModTemp"
                Const cShellTemp As String = "ShellTemp"
                Const cAverageBHT As String = "AverageBHT"
                Const cWaterDepth As String = "WaterDepth"
                Const cLoggersDepth As String = "LoggersDepth"
                Const cTemperature As String = "Temperature"
                Const cGradHorner As String = "GradHorner"
                Const cGradHorderMod As String = "GradHorderMod"
                Const cGradShell As String = "GradShell"
                Const cAverageGrad As String = "AverageGrad"
                Const cWmAuto As String = "FilterKey"



                Dim dt As DataTable = New DataTable()
                'dt.Columns.Add(cHornerTemp, System.Type.GetType("System.Double"))
                'dt.Columns.Add(cHornerModTemp, System.Type.GetType("System.Double"))
                'dt.Columns.Add(cShellTemp, System.Type.GetType("System.Double"))
                'dt.Columns.Add(cAverageBHT, System.Type.GetType("System.Double"))

                dt.Columns.Add(cWmAuto, System.Type.GetType("System.Guid"))
                dt.Columns.Add(cHornerTemp, System.Type.GetType("System.Double"))
                dt.Columns.Add(cHornerModTemp, System.Type.GetType("System.Double"))
                dt.Columns.Add(cShellTemp, System.Type.GetType("System.Double"))
                dt.Columns.Add(cAverageBHT, System.Type.GetType("System.Double"))

                dt.Columns.Add(cWaterDepth, System.Type.GetType("System.Double"))
                dt.Columns.Add(cLoggersDepth, System.Type.GetType("System.Double"))
                dt.Columns.Add(cTemperature, System.Type.GetType("System.Double"))

                'dt.Columns.Add(cGradHorner, System.Type.GetType("System.Double"))
                'dt.Columns.Add(cGradHorderMod, System.Type.GetType("System.Double"))
                'dt.Columns.Add(cGradShell, System.Type.GetType("System.Double"))
                'dt.Columns.Add(cAverageGrad, System.Type.GetType("System.Double"))

                dt.Columns.Add(cGradHorner, System.Type.GetType("System.Double"))
                dt.Columns.Add(cGradHorderMod, System.Type.GetType("System.Double"))
                dt.Columns.Add(cGradShell, System.Type.GetType("System.Double"))
                dt.Columns.Add(cAverageGrad, System.Type.GetType("System.Double"))



                If .CountBaris >= 0 Then
                    For intCount As Integer = 0 To .CountBaris
                        Dim dr As DataRow = dt.Rows.Add()
                        Dim strWMAuto As Guid
                        If hornerTempArray(intCount) Is System.DBNull.Value Then
                            dr(cHornerTemp) = DBNull.Value
                        Else
                            dr(cHornerTemp) = CDbl(hornerTempArray(intCount))
                        End If

                        If hornerModTempArray(intCount) Is System.DBNull.Value Then
                            dr(cHornerModTemp) = DBNull.Value
                        Else
                            dr(cHornerModTemp) = CDbl(hornerModTempArray(intCount))
                        End If

                        If shellTempArray(intCount) Is System.DBNull.Value Then
                            dr(cShellTemp) = DBNull.Value
                        Else
                            dr(cShellTemp) = CDbl(shellTempArray(intCount))
                        End If

                        If averageBHTArray(intCount) Is System.DBNull.Value Then
                            dr(cAverageBHT) = DBNull.Value
                        Else
                            dr(cAverageBHT) = CDbl(averageBHTArray(intCount))
                        End If

                        'dr(cHornerTemp) = hornerTempArray(intCount)
                        'dr(cHornerModTemp) = hornerModTempArray(intCount)
                        'dr(cShellTemp) = shellTempArray(intCount)
                        'dr(cAverageBHT) = averageBHTArray(intCount)

                        If waterDepthArray(intCount) Is System.DBNull.Value Then
                            dr(cWaterDepth) = DBNull.Value
                        Else
                            dr(cWaterDepth) = waterDepthArray(intCount)
                        End If

                        If loggersDepthArray(intCount) Is System.DBNull.Value Then
                            dr(cLoggersDepth) = DBNull.Value
                        Else
                            dr(cLoggersDepth) = loggersDepthArray(intCount)
                        End If

                        If temperatureArray(intCount) Is System.DBNull.Value Then
                            dr(cTemperature) = DBNull.Value
                        Else
                            dr(cTemperature) = CDbl(temperatureArray(intCount))
                        End If

                        'dr(cGradHorner) = gradHornerArray(intCount)
                        'dr(cGradHorderMod) = gradHorderModArray(intCount)
                        'dr(cGradShell) = gradShellArray(intCount)
                        'dr(cAverageGrad) = averageGradListArray(intCount)


                        If gradHornerArray(intCount) Is System.DBNull.Value Then
                            dr(cGradHorner) = DBNull.Value
                        Else
                            dr(cGradHorner) = CDbl(gradHornerArray(intCount))
                        End If

                        If gradHorderModArray(intCount) Is System.DBNull.Value Then
                            dr(cGradHorderMod) = DBNull.Value
                        Else
                            dr(cGradHorderMod) = CDbl(gradHorderModArray(intCount))
                        End If

                        If gradShellArray(intCount) Is System.DBNull.Value Then
                            dr(cGradShell) = DBNull.Value
                        Else
                            dr(cGradShell) = CDbl(gradShellArray(intCount))
                        End If

                        If averageGradListArray(intCount) Is System.DBNull.Value Then
                            dr(cAverageGrad) = DBNull.Value
                        Else
                            dr(cAverageGrad) = CDbl(averageGradListArray(intCount))
                        End If


                        'strWMAuto = New Guid(wmAutoArray(intCount).ToString()).Replace("'", "")
                        'strWMAuto = strWMAuto.Replace("{", "")
                        'strWMAuto = strWMAuto.Replace("}", "")
                        'strWMAuto = strWMAuto.ToLower()
                        strWMAuto = New Guid(wmAutoArray(intCount).ToString())
                        dr(cWmAuto) = strWMAuto
                    Next
                End If
                
                dt.AcceptChanges()

                'Dim strFilter = <temp>
                '                    <%= Me.createSQLFilter(cWmAuto) %>
                '                </temp>.Value

                'Dim filterBaris As DataRow() = dt.Select(strFilter)
                'dt.AcceptChanges()

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)

                SetReportFormat(cHornerTemp, "0.00")
                SetKeyOverride(cHornerTemp, "Wireline_Header_TableSea_Bed_Temp")

                SetReportFormat(cHornerModTemp, "0.00")
                SetKeyOverride(cHornerModTemp, "Wireline_Header_TableSea_Bed_Temp")

                SetReportFormat(cShellTemp, "0.00")
                SetKeyOverride(cShellTemp, "Wireline_Header_TableSea_Bed_Temp")

                SetReportFormat(cAverageBHT, "0.00")
                SetKeyOverride(cAverageBHT, "Wireline_Header_TableSea_Bed_Temp")

                SetReportFormat(cWaterDepth, "0.00")
                SetKeyOverride(cWaterDepth, "Well_TableWater_Depth")

                SetReportFormat(cLoggersDepth, "0.00")
                SetKeyOverride(cLoggersDepth, "Wireline_Header_TableLoggers_Depth")

                SetReportFormat(cTemperature, "0.00")
                SetKeyOverride(cTemperature, "Wireline_Header_TableSea_Bed_Temp")

                SetReportFormat(cGradHorner, "0.00")
                SetKeyOverride(cGradHorner, "Wireline_Header_TableGeoGradient")

                SetReportFormat(cGradHorderMod, "0.00")
                SetKeyOverride(cGradHorderMod, "Wireline_Header_TableGeoGradient")

                SetReportFormat(cGradShell, "0.00")
                SetKeyOverride(cGradShell, "Wireline_Header_TableGeoGradient")

                SetReportFormat(cAverageGrad, "0.00")
                SetKeyOverride(cAverageGrad, "Wireline_Header_TableGeoGradient")



                'For intI As Integer = 0 To .CountBaris
                '    hornerTempList.Add(New BaseProperty.ValueObject(hornerTempArray(intI), False))
                '    hornerModTempList.Add(New BaseProperty.ValueObject(hornerModTempArray(intI), False))
                '    shellTempList.Add(New BaseProperty.ValueObject(shellTempArray(intI), False))
                '    averageBHTList.Add(New BaseProperty.ValueObject(averageBHTArray(intI), False))
                '    waterDepthList.Add(New BaseProperty.ValueObject(waterDepthArray(intI), False))
                '    loggersDepthList.Add(New BaseProperty.ValueObject(loggersDepthArray(intI), False))
                '    temperatureList.Add(New BaseProperty.ValueObject(temperatureArray(intI), False))
                '    gradHornerList.Add(New BaseProperty.ValueObject(gradHornerArray(intI), False))
                '    gradHorderModList.Add(New BaseProperty.ValueObject(gradHorderModArray(intI), False))
                '    gradShellList.Add(New BaseProperty.ValueObject(gradShellArray(intI), False))
                '    averageGradList.Add(New BaseProperty.ValueObject(averageGradListArray(intI), False))
                '    whAutoList.Add(New BaseProperty.ValueObject(whAutoArray(intI), False))
                '    wmAutoList.Add(New BaseProperty.ValueObject(wmAutoArray(intI), False))
                '    suiteList.Add(New BaseProperty.ValueObject(suiteArray(intI), False))
                '    mudDateList.Add(New BaseProperty.ValueObject(mudDateArray(intI), False))
                'Next

                'Me.PropertyList.Add(New DoubleProperty("HornerTemperature", "Horner Temperature", Me, hornerTempList))
                'SetReportFormat("HornerTemperature", "0.00")
                'SetKeyOverride("HornerTemperature", "Wireline_Pressure_Data_TableGauge_Temperature")

                'Me.PropertyList.Add(New DoubleProperty("HornerModTemperature", "Horner Mod Temperature", Me, hornerModTempList))
                'SetReportFormat("HornerModTemperature", "0.00")
                'SetKeyOverride("HornerModTemperature", "Wireline_Pressure_Data_TableGauge_Temperature")

                'Me.PropertyList.Add(New DoubleProperty("ShellTemperature", "Shell Temperature", Me, shellTempList))
                'SetReportFormat("ShellTemperature", "0.00")
                'SetKeyOverride("ShellTemperature", "Wireline_Header_TableSea_Bed_Temp")

                'Me.PropertyList.Add(New DoubleProperty("AverageBHT", "AverageBHT", Me, averageBHTList))
                'SetReportFormat("AverageBHT", "0.00")
                'SetKeyOverride("AverageBHT", "Wireline_Header_TableSea_Bed_Temp")

                'Me.PropertyList.Add(New DoubleProperty("WaterDepth", "Water Depth", Me, waterDepthList))
                'SetReportFormat("WaterDepth", "0.00")
                'SetKeyOverride("WaterDepth", "Well_TableWater_Depth")

                'Me.PropertyList.Add(New DoubleProperty("LoggersDepth", "Loggers Depth", Me, loggersDepthList))
                'SetReportFormat("LoggersDepth", "0.00")
                'SetKeyOverride("LoggersDepth", "Wireline_Header_TableLoggers_Depth")

                'Me.PropertyList.Add(New DoubleProperty("Temperature", "Temperature", Me, temperatureList))
                'SetReportFormat("Temperature", "0.00")
                'SetKeyOverride("Temperature", "Wireline_Header_TableSea_Bed_Temp")

                'Me.PropertyList.Add(New DoubleProperty("GradHorner", "Gradient Horner", Me, gradHornerList))
                'SetReportFormat("GradHorner", "0.00")
                'SetKeyOverride("GradHorner", "Wireline_Header_TableGeoGradient")

                'Me.PropertyList.Add(New DoubleProperty("GradHornerMod", "Gradient Horner Mod", Me, gradHorderModList))
                'SetReportFormat("GradHornerMod", "0.00")
                'SetKeyOverride("GradHornerMod", "Wireline_Header_TableGeoGradient")

                'Me.PropertyList.Add(New DoubleProperty("GradShell", "Gradient Shell", Me, gradShellList))
                'SetReportFormat("GradShell", "0.00")
                'SetKeyOverride("GradShell", "Wireline_Header_TableGeoGradient")

                'Me.PropertyList.Add(New DoubleProperty("AverageGrad", "Average Gradient", Me, averageGradList))
                'SetReportFormat("AverageGrad", "0.00")
                'SetKeyOverride("AverageGrad", "Wireline_Header_TableGeoGradient")

                'Me.PropertyList.Add(New StringProperty("MHAuto", "MH Auto", Me, whAutoList))

                'Me.PropertyList.Add(New StringProperty("WMAuto", "FilterKey", Me, wmAutoList))

                'Me.PropertyList.Add(New StringProperty("Suite", "Suite", Me, suiteList))

                'Me.PropertyList.Add(GenerateCustomDateProperty("MudDate", "Mud Date", wmAutoList, mudDateList))
                'SetLookupKey("MudDate")
                'SetReportFormat("MudDate", "dd MMM yyyy")
            End With


            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "Wireline_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "WirelineTemperature"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains Geothermal Gradient"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "GeothermalGradient"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Geothermal Gradient"
        End Get
    End Property
End Class
