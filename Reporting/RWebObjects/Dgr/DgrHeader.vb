Imports RWebObjects.Conversion
Imports System.Data.SqlClient

Public Class DgrHeader
    Inherits BaseClass

    Private _surveySummaryCache As SurveySummary

    Private Shared ReadOnly TwentyFourHours As New TimeSpan(24, 0, 0)
    Private Shared ReadOnly SixHours As New TimeSpan(6, 0, 0)
    Private Shared ReadOnly TimeOfMM As New TimeSpan(23, 59, 59)
    Private Shared ReadOnly TimeOf6AM As New TimeSpan(5, 59, 59)

    Private Function getCummulativeSpud(ByVal wellDefn As WellDefinition) As Double
        Dim result As Double = 0
        Dim wStartSection As DateTime
        Dim wEndSection As DateTime
        Dim totalDay As Double
        Dim totalCummulativeDays As Double = 0

        Dim sql = <temp>
                        SELECT 
                            Start_Section_Date
                            , End_Section_Date
                            , IsSpud  
                        FROM Drilling_Phase 
                        WHERE HoleId = <%= SqlGUID(wellDefn.HoleId) %> 
                        ORDER BY Start_Section_Date, End_Section_Date 
                      </temp>.Value

        Dim dt = Me.Repository.GetDataTable(sql)
        If dt.Rows.Count > 0 Then
            For i As Integer = 0 To dt.Rows.Count - 1
                If Not IsDBNull(dt.Rows(i)("IsSpud")) Then
                    If Convert.ToBoolean(dt.Rows(i)("IsSpud")) Then
                        result = totalCummulativeDays
                        Exit For
                    End If
                End If
                If Not IsDBNull(dt.Rows(i)("End_Section_Date")) Then
                    wStartSection = Convert.ToDateTime(dt.Rows(i)("Start_Section_Date"))
                    wEndSection = Convert.ToDateTime(dt.Rows(i)("End_Section_Date"))

                    totalDay = wEndSection.Subtract(wStartSection).TotalDays
                    totalCummulativeDays += totalDay
                End If
            Next
        End If

        Return result
    End Function

    Private Sub getBitInformation(ByVal wellDefn As WellDefinition, ByVal sixAMDepth As Double, ByRef bitName As String, ByRef bitType As String, ByRef bitSize As Double)
        Const tanda As String = "<="
        Dim sql = <temp>
                        SELECT TOP 1
                            BitName
                            , BitType
                            , BitSize
                        FROM 
                            BitRunData 
                        WHERE 
                            DepthIn <%= tanda %><%= sixAMDepth %>
                            AND  Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            DateIn DESC
                      </temp>.Value

        Dim dt = Me.Repository.GetDataTable(sql)

        If dt.Rows.Count > 0 Then
            bitName = CStr(dt.Rows(0).Item("BitName"))
            bitType = CStr(dt.Rows(0).Item("BitType"))
            bitSize = CDbl(dt.Rows(0).Item("BitSize"))
        Else
            bitName = String.Empty
            bitType = String.Empty
            bitSize = Nothing
        End If
    End Sub

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter), ByVal surveySummaryCache As SurveySummary)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)
        _surveySummaryCache = surveySummaryCache

        Dim b6am = (wellDefn.ReportPeriod = 1)

        Try

            Dim cummulativeSpudDays As Double = getCummulativeSpud(wellDefn)

            'load wellDataSource info
            Dim wellSourceSql = <temp>
                                    SELECT 
                                        Spud_Date,
                                        Date_on_Location,
                                        OffShore,
                                        Water_Depth,
                                        GL_Elevation,
                                        Rig_RT_above_Datum,
                                        LU_Well_Elevations.Elevation_Code,
                                        Rig_Name,
                                        Cost_Code,
                                        AFE_Amount,
                                        IsBatchDrilling 
                                    FROM 
                                        Well_Table 
                                        LEFT OUTER JOIN LU_Well_Elevations ON Well_Table.WEAuto = LU_Well_Elevations.WEAuto
                                    WHERE 
                                        Seq = <%= BaseClass.SqlGUID(wellDefn.WellId) %>
                                </temp>.Value


            Dim wellSourceTable = Me.Repository.GetDataTable(wellSourceSql)

            Dim spudDate As DateTime?
            Dim dateRigOnLocation As DateTime?
            Dim waterDepth As Double
            Dim rigRtAboveDatum As Double
            Dim costCode As String = String.Empty
            Dim afeAmount As Double
            Dim rigName As String = String.Empty
            Dim elevationCode As String = String.Empty
            Dim isBatchDrilling As Boolean = False

            If wellSourceTable.Rows.Cast(Of DataRow).Any() Then
                Dim firstRow = wellSourceTable.Rows.OfType(Of DataRow).First()

                Dim batchDrilling As Boolean = GetBatchDrilling(rep, wellDefn.WellId)
                If Not batchDrilling Then
                    spudDate = CNDate(firstRow("Spud_Date"))
                    dateRigOnLocation = CNDate(firstRow("Date_on_Location"))
                Else
                    spudDate = CNDate(GetDateOnSpud(rep, wellDefn.HoleId))
                    dateRigOnLocation = CNDate(GetDateOnLocation(rep, wellDefn.HoleId))
                End If


                If CBool(wellSourceTable.Rows(0).Item("OffShore")) Then
                    If Not IsDBNull(wellSourceTable.Rows(0).Item("Water_Depth")) Then
                        waterDepth = CDbl(wellSourceTable.Rows(0).Item("Water_Depth"))
                    End If
                Else
                    If Not IsDBNull(wellSourceTable.Rows(0).Item("GL_Elevation")) Then
                        waterDepth = CDbl(wellSourceTable.Rows(0).Item("GL_Elevation"))
                    End If
                End If

                If Not IsDBNull(wellSourceTable.Rows(0).Item("Rig_RT_above_Datum")) Then
                    rigRtAboveDatum = CDbl(wellSourceTable.Rows(0).Item("Rig_RT_above_Datum"))
                End If

                If Not IsDBNull(wellSourceTable.Rows(0).Item("Cost_Code")) Then
                    costCode = CStr(wellSourceTable.Rows(0).Item("Cost_Code"))
                End If

                If Not IsDBNull(wellSourceTable.Rows(0).Item("AFE_Amount")) Then
                    afeAmount = CDbl(wellSourceTable.Rows(0).Item("AFE_Amount"))
                End If

                If Not IsDBNull(wellSourceTable.Rows(0).Item("Rig_Name")) Then
                    rigName = CStr(wellSourceTable.Rows(0).Item("Rig_Name"))
                End If

                If Not IsDBNull(wellSourceTable.Rows(0).Item("Elevation_Code")) Then
                    elevationCode = CStr(wellSourceTable.Rows(0).Item("Elevation_Code"))
                End If

                If Not IsDBNull(wellSourceTable.Rows(0).Item("IsBatchDrilling")) Then
                    isBatchDrilling = CBool(wellSourceTable.Rows(0).Item("IsBatchDrilling"))
                End If
            End If


            'Ensure to set the filterKey for parameterised datasets

            Const tandaBegin As String = "<="
            Const tanda As String = "<"
            'Const tandaLebihKecilAtauSamaDengan As String = "<="
            Dim morningReportSql = <temp>
                                    SELECT 
                                        MRAuto AS 'FilterKey', 
                                        Current_TVD - <%= rigRtAboveDatum.ToString() %> AS 'Current_TVD_ElevationCode', 
                                        Midnight_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Midnight_TVD_ElevationCode',

                                        'HYDROCARBON FLUORESCENCE' as Fluorescence_Label,
                                        'MUDLOGGING EQUIPMENT/PERSONNEL' as Mudloging_Label,
                                        'SAMPLE QUALITY' as Sampling_Label,
                                        'GAS SUMMARY' as Gas_Label,
                                        'LITHOLOGY' as Lithology_Label,
                                        'WIRELINE' as Wireline_Label,
                                        'FORMATION PRESSURE' as Fm_Pressure_Label,
                                        'FORMATION TOPS' as Formation_Tops_Label,
                                        'REMARKS' as Remarks_Label,
                                        'MWD' as MWD_Label,
                                        'CALCIMETRY' as Calcimetry_Label,
                                        'SURVEY DATA' as Survey_Label,
                                        'WATER BASED MUD DATA' as WaterBasedMudData_Label,
                                        'OIL BASED MUD DATA' as OilBasedMudData_Label,
                                        'RUN SUMMARY' as RunSummary_Label,
                                        'TEMPERATURE SUMMARY' as TemperatureSummary_Label,
                                        'LESSON LEARNED' as LessonLearned_Label,
                                        *,
                                        DATEADD(d,1,Report_Date) as Date_After, 
                                        (SELECT TOP 1 Six_am_Depth FROM Morning_Report_Table X Where X.Seq  <%= tanda %> ZZ.Seq  AND X.HoleId = ZZ.HoleId ORDER BY X.Seq DESC) As Prev_Six_am_Depth,
                                        (SELECT TOP 1 Midnight_Depth FROM Morning_Report_Table X Where X.Seq <%= tanda %> ZZ.Seq AND X.HoleId =  ZZ.HoleId ORDER BY X.Seq DESC) As Prev_Midnight_Depth,
                                        (SELECT CASE WHEN b.WellType = 'Main' Then 0 Else DateDiff (Day,(Select Top 1 XX.Report_Date From Morning_Report_Table XX Where XX.HoleID  = a.HoleID Order By Report_Date Asc), a.Report_Date) END FROM Morning_Report_Table a INNER JOIN tblSideTrack b on a.HoleID = b.HoleID WHERE a.MRAuto = ZZ.MRAuto) As DaysFromST 
                                    FROM 
                                        Morning_Report_Table ZZ
                                    WHERE 
                                        <%= createSQLFilter("MRAuto") %> 
                                    ORDER BY 
                                        Report_Number
                                   </temp>.Value

            'Dim morningReportSql = <temp>
            '                        SELECT 
            '                            MRAuto AS 'FilterKey', 
            '                            Current_TVD - <%= rigRtAboveDatum.ToString() %> AS 'Current_TVD_ElevationCode', 
            '                            Midnight_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Midnight_TVD_ElevationCode',

            '                            'HYDROCARBON FLUORESCENCE' as Fluorescence_Label,
            '                            'MUDLOGGING EQUIPMENT/PERSONNEL' as Mudloging_Label,
            '                            'SAMPLE QUALITY' as Sampling_Label,
            '                            'GAS SUMMARY' as Gas_Label,
            '                            'LITHOLOGY' as Lithology_Label,
            '                            'WIRELINE' as Wireline_Label,
            '                            'FORMATION PRESSURE' as Fm_Pressure_Label,
            '                            'FORMATION TOPS' as Formation_Tops_Label,
            '                            'REMARKS' as Remarks_Label,
            '                            'MWD' as MWD_Label,
            '                            'CALCIMETRY' as Calcimetry_Label,
            '                            'SURVEY DATA' as Survey_Label,
            '                            'WATER BASED MUD DATA' as WaterBasedMudData_Label,
            '                            'OIL BASED MUD DATA' as OilBasedMudData_Label,
            '                            'RUN SUMMARY' as RunSummary_Label,
            '                            'TEMPERATURE SUMMARY' as TemperatureSummary_Label,
            '                            'LESSON LEARNED' as LessonLearned_Label,
            '                            *,
            '                            DATEADD(d,1,Report_Date) as Date_After, 
            '                            (SELECT TOP 1 Six_am_Depth FROM Morning_Report_Table X Where X.Report_Date <%= tandaBegin %> DATEADD(d,-1,ZZ.Report_Date) AND <%= createSQLFilter("MRAuto") %> ORDER BY X.Report_Date DESC) As Prev_Six_am_Depth,
            '                            (SELECT TOP 1 Midnight_Depth FROM Morning_Report_Table X Where X.Report_Date <%= tandaBegin %> DATEADD(d,-1,ZZ.Report_Date) AND <%= createSQLFilter("MRAuto") %> ORDER BY X.Report_Date DESC) As Prev_Midnight_Depth,
            '                            (SELECT CASE WHEN b.WellType = 'Main' Then 0 Else DateDiff (Day,(Select Top 1 XX.Report_Date From Morning_Report_Table XX Where XX.HoleID  = a.HoleID Order By Report_Date Asc), a.Report_Date) END FROM Morning_Report_Table a INNER JOIN tblSideTrack b on a.HoleID = b.HoleID WHERE a.MRAuto = ZZ.MRAuto) As DaysFromST 


            '                        FROM 
            '                            Morning_Report_Table ZZ
            '                        WHERE 
            '                            <%= createSQLFilter("MRAuto") %> 
            '                        ORDER BY 
            '                            Report_Number
            '                       </temp>.Value
            'Dim morningReportSql = <temp>
            '                        SELECT 
            '                            MRAuto AS 'FilterKey', 
            '                            Current_TVD - <%= rigRtAboveDatum.ToString() %> AS 'Current_TVD_ElevationCode', 
            '                            Midnight_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Midnight_TVD_ElevationCode',

            '                            'HYDROCARBON FLUORESCENCE' as Fluorescence_Label,
            '                            'MUDLOGGING EQUIPMENT/PERSONNEL' as Mudloging_Label,
            '                            'SAMPLE QUALITY' as Sampling_Label,
            '                            'GAS SUMMARY' as Gas_Label,
            '                            'LITHOLOGY' as Lithology_Label,
            '                            'WIRELINE' as Wireline_Label,
            '                            'FORMATION PRESSURE' as Fm_Pressure_Label,
            '                            'FORMATION TOPS' as Formation_Tops_Label,
            '                            'REMARKS' as Remarks_Label,
            '                            'MWD' as MWD_Label,
            '                            'CALCIMETRY' as Calcimetry_Label,
            '                            'SURVEY DATA' as Survey_Label,
            '                            'WATER BASED MUD DATA' as WaterBasedMudData_Label,
            '                            'OIL BASED MUD DATA' as OilBasedMudData_Label,
            '                            'RUN SUMMARY' as RunSummary_Label,
            '                            'TEMPERATURE SUMMARY' as TemperatureSummary_Label,
            '                            'LESSON LEARNED' as LessonLearned_Label,
            '                            *,
            '                            DATEADD(d,1,Report_Date) as Date_After 
            '                        FROM 
            '                            Morning_Report_Table 
            '                        WHERE 
            '                            <%= createSQLFilter("MRAuto") %> 
            '                        ORDER BY 
            '                            Report_Number
            '                       </temp>.Value

            'load morning report data
            Dim morningRptTable = Me.Repository.GetDataTable(morningReportSql)

            'Generate custom properties with keys if required
            '

            PropertyList.Add(GenerateCustomStringProperty("Fluorescence_Label", "Fluorescence Label", morningRptTable))
            SetLookupKey("Fluorescence_Label")
            PropertyList.Add(GenerateCustomStringProperty("Mudloging_Label", "Mudloging Label", morningRptTable))
            SetLookupKey("Mudloging_Label")
            PropertyList.Add(GenerateCustomStringProperty("Sampling_Label", "Sampling Label", morningRptTable))
            SetLookupKey("Sampling_Label")
            PropertyList.Add(GenerateCustomStringProperty("Gas_Label", "Gas Label", morningRptTable))
            SetLookupKey("Gas_Label")
            PropertyList.Add(GenerateCustomStringProperty("Lithology_Label", "Lithology Label", morningRptTable))
            SetLookupKey("Lithology_Label")
            PropertyList.Add(GenerateCustomStringProperty("Wireline_Label", "Wireline Label", morningRptTable))
            SetLookupKey("Wireline_Label")
            PropertyList.Add(GenerateCustomStringProperty("Fm_Pressure_Label", "Fm Pressure Label", morningRptTable))
            SetLookupKey("Fm_Pressure_Label")
            PropertyList.Add(GenerateCustomStringProperty("Formation_Tops_Label", "Formation Tops Label", morningRptTable))
            SetLookupKey("Formation_Tops_Label")
            PropertyList.Add(GenerateCustomStringProperty("Remarks_Label", "Remarks Label", morningRptTable))
            SetLookupKey("Remarks_Label")
            PropertyList.Add(GenerateCustomStringProperty("MWD_Label", "MWD Label", morningRptTable))
            SetLookupKey("MWD_Label")
            PropertyList.Add(GenerateCustomStringProperty("Calcimetry_Label", "Calcimetry Label", morningRptTable))
            SetLookupKey("Calcimetry_Label")
            PropertyList.Add(GenerateCustomStringProperty("Survey_Label", "Survey Label", morningRptTable))
            SetLookupKey("Survey_Label")
            PropertyList.Add(GenerateCustomStringProperty("WaterBasedMudData_Label", "Water Based Mud Data Label", morningRptTable))
            SetLookupKey("WaterBasedMudData_Label")
            PropertyList.Add(GenerateCustomStringProperty("OilBasedMudData_Label", "Oil Based Mud Data Label", morningRptTable))
            SetLookupKey("OilBasedMudData_Label")
            PropertyList.Add(GenerateCustomStringProperty("RunSummary_Label", "Run Summary Label", morningRptTable))
            SetLookupKey("RunSummary_Label")
            PropertyList.Add(GenerateCustomStringProperty("TemperatureSummary_Label", "Temperature Summary Label", morningRptTable))
            SetLookupKey("TemperatureSummary_Label")
            PropertyList.Add(GenerateCustomStringProperty("LessonLearned_Label", "Lesson Learned Label", morningRptTable))
            SetLookupKey("LessonLearned_Label")


            PropertyList.Add(GenerateCustomDoubleProperty("Midnight_Depth", "Midnight Depth", morningRptTable))
            SetLookupKey("Midnight_Depth")
            SetReportFormat("Midnight_Depth", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Six_am_Depth", "6am Depth", morningRptTable))
            SetLookupKey("Six_am_Depth")
            SetReportFormat("Six_am_Depth", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Prev_Six_am_Depth", "Prev 6am Depth", morningRptTable))
            SetKeyOverride("Prev_Six_am_Depth", "Morning_Report_TableSix_am_Depth")
            SetReportFormat("Prev_Six_am_Depth", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Prev_Midnight_Depth", "Prev Midnight Depth", morningRptTable))
            SetKeyOverride("Prev_Midnight_Depth", "Morning_Report_TableMidnight_Depth")
            SetReportFormat("Prev_Midnight_Depth", "0.00")



            PropertyList.Add(GenerateCustomDoubleProperty("Bit_Size", "Bit_Size", morningRptTable))
            SetLookupKey("Bit_Size")
            SetReportFormat("Bit_Size", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Daily_Total_Cost", "Daily Total Cost", morningRptTable))
            SetLookupKey("Daily_Total_Cost")
            SetReportFormat("Daily_Total_Cost", "0.0")



            Dim sixAMDepthPointer As BaseProperty = GetProperty("Six_am_Depth")
            Dim bitNamePropList As New List(Of BaseProperty.ValueObject)
            Dim bitTypePropList As New List(Of BaseProperty.ValueObject)
            Dim bitSizePropList As New List(Of BaseProperty.ValueObject)
            If morningRptTable.Rows.Count > 0 Then
                For i As Integer = 0 To morningRptTable.Rows.Count - 1
                    Dim sd As Double = 0
                    If Not sixAMDepthPointer.BaseValues(i).ValueIsNull Then
                        sd = CDbl(sixAMDepthPointer.BaseValues(i).BaseValue)
                    End If

                    Dim bitName As String = String.Empty
                    Dim bitType As String = String.Empty
                    Dim bitSize As Double = Nothing
                    getBitInformation(wellDefn, sd, bitName, bitType, bitSize)

                    bitNamePropList.Add(New BaseProperty.ValueObject(bitName, False, sixAMDepthPointer.BaseValues(i).BaseKey))
                    bitTypePropList.Add(New BaseProperty.ValueObject(bitType, False, sixAMDepthPointer.BaseValues(i).BaseKey))
                    bitSizePropList.Add(New BaseProperty.ValueObject(bitSize, False, sixAMDepthPointer.BaseValues(i).BaseKey))
                Next

                PropertyList.Add(New DoubleProperty("BitSizeRef", "Bit Size Ref", Me, bitSizePropList))
                SetKeyOverride("BitSizeRef", "BitRunDataBitSize")
                SetReportFormat("BitSizeRef", "0.0")

                PropertyList.Add(New StringProperty("BitName", "Bit Name", Me, bitNamePropList))
                PropertyList.Add(New StringProperty("BitType", "Bit Type", Me, bitTypePropList))
            End If

            Dim sixDepthPointer As BaseProperty = GetProperty("Six_am_Depth")
            Dim tempInList As New List(Of BaseProperty.ValueObject)
            Dim tempOutList As New List(Of BaseProperty.ValueObject)
            Dim drillHrsList As New List(Of BaseProperty.ValueObject)
            Dim depthMDList As New List(Of BaseProperty.ValueObject)
            Dim dblTempIn As Double
            Dim dblTempOut As Double
            Dim dblDrillHrs As Double
            Dim dblDepthMD As Double
            Dim sQuery As String
            Const tandaLebihKecilAtauSamaDengan As String = "<="

            For Each vo As BaseProperty.ValueObject In sixDepthPointer.BaseValues
                If Not vo.BaseValue Is Nothing Then
                    sQuery = <temp>
                                SELECT TOP 1 
                                    TempIn
                                    , TempOut
                                    , DrillHrs
                                    , DepthMD
                                FROM tblMLData 
                                WHERE DepthMD <%= tandaLebihKecilAtauSamaDengan %><%= vo.BaseValue %>
                                    AND HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                ORDER BY DepthMD DESC
                             </temp>.Value

                    Dim Temp = Me.Repository.GetDataTable(sQuery)
                    If Temp.Rows.Count > 0 Then
                        'dblTempIn = CDbl(Temp.Rows(0).Item(Temp.Columns("TempIn")))
                        'dblTempOut = CDbl(Temp.Rows(0).Item(Temp.Columns("TempOut")))

                        If Not IsDBNull(Temp.Rows(0).Item(Temp.Columns("TempIn"))) Then
                            dblTempIn = CDbl(Temp.Rows(0).Item(Temp.Columns("TempIn")))
                        Else
                            dblTempIn = Nothing
                        End If

                        If Not IsDBNull(Temp.Rows(0).Item(Temp.Columns("TempOut"))) Then
                            dblTempOut = CDbl(Temp.Rows(0).Item(Temp.Columns("TempOut")))
                        Else
                            dblTempOut = Nothing
                        End If

                        dblDepthMD = CDbl(Temp.Rows(0).Item(Temp.Columns("DepthMD")))

                        If Not IsDBNull(Temp.Rows(0).Item(Temp.Columns("DrillHrs"))) Then
                            dblDrillHrs = CDbl(Temp.Rows(0).Item(Temp.Columns("DrillHrs")))
                        Else
                            dblDrillHrs = Nothing
                        End If
                    Else
                        dblTempIn = Nothing
                        dblTempOut = Nothing
                        dblDrillHrs = Nothing
                        dblDepthMD = Nothing

                    End If
                Else
                    dblTempIn = Nothing
                    dblTempOut = Nothing
                    dblDrillHrs = Nothing
                    dblDepthMD = Nothing
                End If

                tempInList.Add(New BaseProperty.ValueObject(dblTempIn, False, vo.BaseKey))
                tempOutList.Add(New BaseProperty.ValueObject(dblTempOut, False, vo.BaseKey))
                drillHrsList.Add(New BaseProperty.ValueObject(dblDrillHrs, False, vo.BaseKey))
                depthMDList.Add(New BaseProperty.ValueObject(dblDepthMD, False, vo.BaseKey))
            Next

            'PropertyList.Add(New DoubleProperty("TempIn", "Temp In", Me, tempInList))
            'SetKeyOverride("TempIn", "tblMLDataTempIn")
            'SetReportFormat("TempIn", "0.0")

            'PropertyList.Add(New DoubleProperty("TempOut", "Temp Out", Me, tempOutList))
            'SetKeyOverride("TempOut", "tblMLDataTempOut")
            'SetReportFormat("TempOut", "0.0")

            'PropertyList.Add(New DoubleProperty("DrillHrs", "Drill Hours", Me, drillHrsList))
            'SetKeyOverride("DrillHrs", "tblMLDataDrillHrs")
            'SetReportFormat("DrillHrs", "0.0")


            Dim sixPrevDepthPointer As BaseProperty = GetProperty("Prev_Six_am_Depth")
            Dim prevTempInList As New List(Of BaseProperty.ValueObject)
            Dim prevTempOutList As New List(Of BaseProperty.ValueObject)
            Dim prevDrillHrsList As New List(Of BaseProperty.ValueObject)
            Dim prevDepthMDList As New List(Of BaseProperty.ValueObject)

            For Each vo As BaseProperty.ValueObject In sixPrevDepthPointer.BaseValues
                If Not vo.BaseValue Is Nothing Then
                    sQuery = <temp>
                                SELECT TOP 1 
                                    TempIn
                                    , TempOut 
                                    , DrillHrs
                                    , DepthMD
                                FROM tblMLData 
                                WHERE DepthMD <%= tandaLebihKecilAtauSamaDengan %><%= vo.BaseValue %> 
                                    AND HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                ORDER BY DepthMD DESC
                             </temp>.Value

                    Dim Temp = Me.Repository.GetDataTable(sQuery)
                    If Temp.Rows.Count > 0 Then
                        If Not IsDBNull(Temp.Rows(0).Item(Temp.Columns("TempIn"))) Then
                            dblTempIn = CDbl(Temp.Rows(0).Item(Temp.Columns("TempIn")))
                        Else
                            dblTempIn = Nothing
                        End If

                        If Not IsDBNull(Temp.Rows(0).Item(Temp.Columns("TempOut"))) Then
                            dblTempOut = CDbl(Temp.Rows(0).Item(Temp.Columns("TempOut")))
                        Else
                            dblTempOut = Nothing
                        End If

                        'dblTempIn = CDbl(Temp.Rows(0).Item(Temp.Columns("TempIn")))
                        'dblTempOut = CDbl(Temp.Rows(0).Item(Temp.Columns("TempOut")))
                        dblDepthMD = CDbl(Temp.Rows(0).Item(Temp.Columns("DepthMD")))

                        If Not IsDBNull(Temp.Rows(0).Item(Temp.Columns("DrillHrs"))) Then
                            dblDrillHrs = CDbl(Temp.Rows(0).Item(Temp.Columns("DrillHrs")))
                        Else
                            dblDrillHrs = Nothing
                        End If
                    Else
                        dblTempIn = Nothing
                        dblTempOut = Nothing
                        dblDrillHrs = Nothing
                        dblDepthMD = Nothing
                    End If
                Else
                    dblTempIn = Nothing
                    dblTempOut = Nothing
                    dblDrillHrs = Nothing
                    dblDepthMD = Nothing
                End If

                prevTempInList.Add(New BaseProperty.ValueObject(dblTempIn, False, vo.BaseKey))
                prevTempOutList.Add(New BaseProperty.ValueObject(dblTempOut, False, vo.BaseKey))
                prevDrillHrsList.Add(New BaseProperty.ValueObject(dblDrillHrs, False, vo.BaseKey))
                prevDepthMDList.Add(New BaseProperty.ValueObject(dblDepthMD, False, vo.BaseKey))
            Next

            'PropertyList.Add(New DoubleProperty("PrevTempIn", "Prev Temp In", Me, prevTempInList))
            'SetKeyOverride("PrevTempIn", "tblMLDataTempIn")
            'SetReportFormat("PrevTempIn", "0.0")

            'PropertyList.Add(New DoubleProperty("PrevTempOut", "Prev Temp Out", Me, prevTempOutList))
            'SetKeyOverride("PrevTempOut", "tblMLDataTempOut")
            'SetReportFormat("PrevTempOut", "0.0")

            'PropertyList.Add(New DoubleProperty("PrevDrillHrs", "Prev Drill Hours", Me, prevDrillHrsList))
            'SetKeyOverride("PrevDrillHrs", "tblMLDataDrillHrs")
            'SetReportFormat("PrevDrillHrs", "0.0")


            PropertyList.Add(GenerateCustomDoubleProperty("Mud_Weight", "Mud_Weight", morningRptTable))
            SetLookupKey("Mud_Weight")
            SetReportFormat("Mud_Weight", "0.00")

            PropertyList.Add(GenerateCustomStringProperty("Mud_Type", "Mud_Type", morningRptTable))
            SetLookupKey("Mud_Type")

            PropertyList.Add(GenerateCustomStringProperty("Dxc", "Dxc", morningRptTable))
            SetLookupKey("Dxc")


            PropertyList.Add(GenerateCustomDoubleProperty("ECD_TD", "ECD_TD", morningRptTable))
            SetLookupKey("ECD_TD")
            SetReportFormat("ECD_TD", "0.00")

            'PropertyList.Add(GenerateCustomDoubleProperty("Chlorides", "Chlorides", morningRptTable))
            'SetLookupKey("Chlorides")
            'SetReportFormat("Chlorides", "0")

            PropertyList.Add(GenerateCustomDoubleProperty("Pore_Pressure", "Pore_Pressure", morningRptTable))
            SetLookupKey("Pore_Pressure")
            SetReportFormat("Pore_Pressure", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("LastSurveyDepth", "LastSurveyDepth", morningRptTable))
            SetLookupKey("LastSurveyDepth")
            SetReportFormat("LastSurveyDepth", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("LastSurveyIncLination", "LastSurveyInclination", morningRptTable))
            SetLookupKey("LastSurveyIncLination")
            SetReportFormat("LastSurveyIncLination", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("LastSurveyAzimuth", "LastSurveyAzimuth", morningRptTable))
            SetLookupKey("LastSurveyAzimuth")
            SetReportFormat("LastSurveyAzimuth", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Midnight_TVDRT", "Midnight TVDRT", morningRptTable))
            SetLookupKey("Midnight_TVDRT")
            SetReportFormat("Midnight_TVDRT", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Midnight_TVD_ElevationCode", "Midnight TVD" + elevationCode, morningRptTable))
            SetKeyOverride("Midnight_TVD_ElevationCode", BaseTableName + "Midnight_TVDRT")
            SetReportFormat("Midnight_TVD_ElevationCode", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Lag_Depth", "Lag Depth", morningRptTable))
            SetLookupKey("Lag_Depth")
            SetReportFormat("Lag_Depth", "0.0")



            PropertyList.Add(GenerateCustomDoubleProperty("Current_TVD", "Current TVD", morningRptTable))
            SetLookupKey("Current_TVD")
            SetReportFormat("Current_TVD", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Current_TVD_ElevationCode", "Current TVD" + elevationCode, morningRptTable))
            SetKeyOverride("Current_TVD_ElevationCode", BaseTableName + "Current_TVD")
            SetReportFormat("Current_TVD_ElevationCode", "0.0")

            PropertyList.Add(GenerateCustomDateProperty("Report_Date", "Report Date", morningRptTable))
            SetLookupKey("Report_Date")
            SetReportFormat("Report_Date", "dd MMM yyyy")

            PropertyList.Add(GenerateCustomDateProperty("Date_After", "Date After", morningRptTable))
            SetLookupKey("Report_Date")
            SetReportFormat("Date_After", "dd MMM yyyy")

            PropertyList.Add(GenerateCustomIntegerProperty("Report_Number", "Report Number", morningRptTable))
            SetLookupKey("Report_Number")

            '--------------------------------------------------------------------------------------------------
            'Add YFC 20130617
            '--------------------------------------------------------------------------------------------------
            PropertyList.Add(GenerateCustomDoubleProperty("solids_pc", "% Solids", morningRptTable))
            SetLookupKey("solids_pc")
            SetReportFormat("solids_pc", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("HGS_pc_or_ppb", "HGS", morningRptTable))
            SetLookupKey("HGS_pc_or_ppb")
            SetReportFormat("HGS_pc_or_ppb", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Fluid_Loss", "Fluid Loss", morningRptTable))
            SetLookupKey("Fluid_Loss")
            SetReportFormat("Fluid_Loss", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Viscosity", "Fluid Viscosity", morningRptTable))
            SetLookupKey("Viscosity")
            SetReportFormat("Viscosity", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("PV", "Plastic Viscosity", morningRptTable))
            SetLookupKey("PV")
            SetReportFormat("PV", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("YP", "Yield Point", morningRptTable))
            SetLookupKey("YP")
            SetReportFormat("YP", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("pH", "pH", morningRptTable))
            SetLookupKey("pH")
            SetReportFormat("pH", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Chlorides", "Chlorides", morningRptTable))
            SetLookupKey("Chlorides")
            SetReportFormat("Chlorides", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("KCL_pc", "KCL", morningRptTable))
            SetLookupKey("KCL_pc")
            SetReportFormat("KCL_pc", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Oil_pc", "Oil", morningRptTable))
            SetLookupKey("Oil_pc")
            SetReportFormat("Oil_pc", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Water_pc", "Water", morningRptTable))
            SetLookupKey("Water_pc")
            SetReportFormat("Water_pc", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Electrical_Stability", "Electrical Stability", morningRptTable))
            SetLookupKey("Electrical_Stability")
            SetReportFormat("Electrical_Stability", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Water_Phase_Sal", "WP Salinity", morningRptTable))
            SetLookupKey("Water_Phase_Sal")
            SetReportFormat("Water_Phase_Sal", "0.0")

            PropertyList.Add(GenerateCustomStringProperty("Ester_Water_Ratio", "Water Ratio", morningRptTable))
            SetLookupKey("Ester_Water_Ratio")
            'SetReportFormat("Ester_Water_Ratio", "0.0")

            'PropertyList.Add(GenerateCustomDoubleProperty("Ester_Water_Ratio", "Water Ratio", morningRptTable))
            'SetLookupKey("Ester_Water_Ratio")
            'SetReportFormat("Ester_Water_Ratio", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("WP_CaCl2", "CaCl2", morningRptTable))
            SetLookupKey("WP_CaCl2")
            SetReportFormat("WP_CaCl2", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Hot_Mud_Weight", "Hot Mud Weight", morningRptTable))
            SetLookupKey("Hot_Mud_Weight")
            SetReportFormat("Hot_Mud_Weight", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Fluid_Loss_API", "Fluid Loss API", morningRptTable))
            SetLookupKey("Fluid_Loss_API")
            SetReportFormat("Fluid_Loss_API", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("LCM", "LCM", morningRptTable))
            SetLookupKey("LCM")
            SetReportFormat("LCM", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Alkalinity", "Alkalinity", morningRptTable))
            SetLookupKey("Alkalinity")
            SetReportFormat("Alkalinity", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Lime", "Lime", morningRptTable))
            SetLookupKey("Lime")
            SetReportFormat("Lime", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("NaCl", "NaCl", morningRptTable))
            SetLookupKey("NaCl")
            SetReportFormat("NaCl", "0.0")


            PropertyList.Add(GenerateCustomDoubleProperty("Rmf", "Rmf", morningRptTable))
            SetLookupKey("Rmf")
            SetReportFormat("Rmf", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Rmf_Temp", "Rmf Temp", morningRptTable))
            SetLookupKey("Rmf_Temp")
            SetReportFormat("Rmf_Temp", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Rm", "Rm", morningRptTable))
            SetLookupKey("Rm")
            SetReportFormat("Rm", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Rm_Temp", "Rm Temp", morningRptTable))
            SetLookupKey("Rm_Temp")
            SetReportFormat("Rm_Temp", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Rmc", "Rmc", morningRptTable))
            SetLookupKey("Rmc")
            SetReportFormat("Rmc", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Rmc_Temp", "Rmc Temp", morningRptTable))
            SetLookupKey("Rmc_Temp")
            SetReportFormat("Rmc_Temp", "0.0")


            'Dim periodPropList As BaseProperty = GetProperty("Report_Date")
            'Dim daysFromSpud As New List(Of BaseProperty.ValueObject)
            'Dim dblDaysFromSpud As Double = 0
            'For Each vo As BaseProperty.ValueObject In PeriodPropList.BaseValues
            '    If b6am Then
            '        dblDaysFromSpud = (spudDate + TimeOf6AM) - vo.BaseValue
            '    Else
            '        dblDaysFromSpud = (spudDate + TimeOfMM) - vo.BaseValue
            '    End If

            '    daysFromSpud.Add(New BaseProperty.ValueObject(dblDaysFromSpud, False, vo.BaseKey))
            'Next

            'PropertyList.Add(New DoubleProperty("Days_From_Spud", "Days From Spud", Me, daysFromSpud))
            'SetKeyOverride("Last_Depth", BaseTableName + "Lag_Depth")
            'SetReportFormat("Last_Depth", "0.0")

            'PropertyList.Add(GenerateCustomDoubleProperty("Days_From_Spud", "Days From Spud", daysFromSpud))
            'SetLookupKey("Hot_Mud_Weight")
            'SetReportFormat("Hot_Mud_Weight", "0.0")
            '--------------------------------------------------------------------------------------------------

            'som custom properties
            Dim lsiPropList As New List(Of BaseProperty.ValueObject)
            Dim lsaPropList As New List(Of BaseProperty.ValueObject)
            Dim filterPropertyList As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = GetProperty("LastSurveyInclination")
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                Dim lsiStr As String = String.Empty

                If Not vo.ValueIsNull Then
                    Dim lbl As String = rep.Convertor.GetLabel("Morning_Report_TableLastSurveyIncLination", wellDefn.WellUomType)
                    Dim lsiDbl As Double = CDbl(vo.BaseValue)

                    If lbl.Equals(Chr(176)) Then
                        lsiStr = String.Format("Incl. {0}{1}", lsiDbl.ToString("0.00"), lbl)
                    Else
                        lsiStr = String.Format("Incl. {0}{1}", lsiDbl.ToString("0.00"), lbl)
                    End If


                    lsiPropList.Add(New BaseProperty.ValueObject(lsiStr, False, vo.BaseKey))
                Else
                    lsiPropList.Add(New BaseProperty.ValueObject(lsiStr, True, vo.BaseKey))
                End If

                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next

            Next
            PropertyList.Add(New StringProperty("LastSurvey", "LastSurvey", Me, lsiPropList))
            SetLookupKey("LastSurvey")
            PropertyList.Add(New StringProperty("DGRHeaderFilter", "DGRHeaderFilter", Me, filterPropertyList))

            'New feature
            'lookup the survey data and report on
            'tvdrt

            'add in the parameter value
            'Find last depth
            Dim prevDepthSql = <temp>
                                SELECT 
                                    MRAuto as 'FilterKey',
                                    Midnight_Depth,
                                    Midnight_TVDRT,
                                    Midnight_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Midnight_TVD_ElevationCode',
                                    Six_am_Depth,
                                    Current_TVD,
                                    Current_TVD - <%= rigRtAboveDatum.ToString() %> AS 'Six_am_TVD_ElevationCode' 
                                FROM
                                    Morning_Report_Table
                                WHERE 
                                    HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                ORDER BY 
                                    Report_Number
                               </temp>.Value

            Dim prevDepthTable = Me.Repository.GetDataTable(prevDepthSql)

            Dim propList As New List(Of BaseProperty.ValueObject)

            'Add YFC 20140210
            Dim propListTVDRT As New List(Of BaseProperty.ValueObject)
            Dim propListTVDElevationCode As New List(Of BaseProperty.ValueObject)
            Dim propListFootageDepth As New List(Of BaseProperty.ValueObject)
            Dim propListFootageDepthTVDRT As New List(Of BaseProperty.ValueObject)
            Dim propListFootageDepthTVDElevationCode As New List(Of BaseProperty.ValueObject)



            If prevDepthTable.Rows.Count > 0 Then
                Dim firstRec As Boolean = True
                Dim prevDepthValue As Double

                'Add YFC 20140210
                Dim prevDepthTVDRTValue As Double
                Dim prevDepthTVDElevationCodeValue As Double

                Dim prevMidnightDepth As Double
                Dim prev6AmDepth As Double

                Dim prevMidnightTVDRTDepth As Double
                Dim prev6AmTVDRTDepth As Double

                Dim prevMidnightTVDElevationCodeDepth As Double
                Dim prev6AmTVDElevationCodeDepth As Double

                Dim footageDepth As Double
                Dim footageDepthTVDRT As Double
                Dim footageDepthTVDElevationCode As Double
                Dim curr6AmDepth As Double
                Dim curr6AmDepthTVDRT As Double
                Dim curr6AmDepthTVDElevationCode As Double


                'Dim prevMidnight
                For Each r As DataRow In prevDepthTable.Rows
                    Dim key As String = String.Empty
                    If Not prevDepthTable.Columns("FilterKey") Is Nothing Then
                        key = r.Item("FilterKey").ToString
                    End If


                    If firstRec Then
                        firstRec = False
                        prevDepthValue = 0
                        prevDepthTVDRTValue = 0
                        prevDepthTVDElevationCodeValue = 0
                        propList.Add(New BaseProperty.ValueObject(prevDepthValue, False, key))

                        'Add YFC 20140210
                        propListTVDRT.Add(New BaseProperty.ValueObject(prevDepthTVDRTValue, False, key))
                        propListTVDElevationCode.Add(New BaseProperty.ValueObject(prevDepthTVDElevationCodeValue, False, key))
                    Else
                        If Not b6am Then
                            prevDepthValue = prevMidnightDepth
                            prevDepthTVDRTValue = prevMidnightTVDRTDepth
                            prevDepthTVDElevationCodeValue = prevMidnightTVDElevationCodeDepth
                        Else
                            prevDepthValue = prev6AmDepth
                            prevDepthTVDRTValue = prev6AmTVDRTDepth
                            prevDepthTVDElevationCodeValue = prev6AmTVDElevationCodeDepth
                        End If

                        propList.Add(New BaseProperty.ValueObject(prevDepthValue, False, key))

                        'Add YFC 20140210
                        propListTVDRT.Add(New BaseProperty.ValueObject(prevDepthTVDRTValue, False, key))
                        propListTVDElevationCode.Add(New BaseProperty.ValueObject(prevDepthTVDElevationCodeValue, False, key))
                    End If

                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Six_am_Depth"))) Then
                        curr6AmDepth = CDbl(r.Item(prevDepthTable.Columns("Six_am_Depth")))
                    Else
                        curr6AmDepth = 0
                    End If

                    footageDepth = curr6AmDepth - prevDepthValue
                    propListFootageDepth.Add(New BaseProperty.ValueObject(footageDepth, False, key))

                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Current_TVD"))) Then
                        curr6AmDepthTVDRT = CDbl(r.Item(prevDepthTable.Columns("Current_TVD")))
                    Else
                        curr6AmDepthTVDRT = 0
                    End If

                    footageDepthTVDRT = curr6AmDepthTVDRT - prevDepthTVDRTValue
                    propListFootageDepthTVDRT.Add(New BaseProperty.ValueObject(footageDepthTVDRT, False, key))

                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Six_am_TVD_ElevationCode"))) Then
                        curr6AmDepthTVDElevationCode = CDbl(r.Item(prevDepthTable.Columns("Six_am_TVD_ElevationCode")))
                    Else
                        curr6AmDepthTVDElevationCode = 0
                    End If

                    footageDepthTVDElevationCode = curr6AmDepthTVDElevationCode - prevDepthTVDElevationCodeValue
                    propListFootageDepthTVDElevationCode.Add(New BaseProperty.ValueObject(footageDepthTVDElevationCode, False, key))

                    'store prior values
                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Midnight_Depth"))) Then
                        prevMidnightDepth = CDbl(r.Item(prevDepthTable.Columns("Midnight_Depth")))
                    Else
                        prevMidnightDepth = 0
                    End If
                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Six_am_Depth"))) Then
                        prev6AmDepth = CDbl(r.Item(prevDepthTable.Columns("Six_am_Depth")))
                    Else
                        prev6AmDepth = 0
                    End If

                    'Add YFC 20140210
                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Midnight_TVDRT"))) Then
                        prevMidnightTVDRTDepth = CDbl(r.Item(prevDepthTable.Columns("Midnight_TVDRT")))
                    Else
                        prevMidnightTVDRTDepth = 0
                    End If
                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Current_TVD"))) Then
                        prev6AmTVDRTDepth = CDbl(r.Item(prevDepthTable.Columns("Current_TVD")))
                    Else
                        prev6AmTVDRTDepth = 0
                    End If

                    'Add YFC 20140210
                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Midnight_TVD_ElevationCode"))) Then
                        prevMidnightTVDElevationCodeDepth = CDbl(r.Item(prevDepthTable.Columns("Midnight_TVD_ElevationCode")))
                    Else
                        prevMidnightTVDElevationCodeDepth = 0
                    End If
                    If Not IsDBNull(r.Item(prevDepthTable.Columns("Six_am_TVD_ElevationCode"))) Then
                        prev6AmTVDElevationCodeDepth = CDbl(r.Item(prevDepthTable.Columns("Six_am_TVD_ElevationCode")))
                    Else
                        prev6AmTVDElevationCodeDepth = 0
                    End If


                Next
            End If
            PropertyList.Add(New DoubleProperty("Last_Depth", "Last Depth", Me, propList))
            'SetLookupKey("Last_Depth")
            SetKeyOverride("Last_Depth", BaseTableName + "Lag_Depth")
            SetReportFormat("Last_Depth", "0.0")

            'Add YFC 20140210
            PropertyList.Add(New DoubleProperty("Last_Depth_TVDRT", "Last Depth TVDRT", Me, propListTVDRT))
            SetKeyOverride("Last_Depth_TVDRT", BaseTableName + "Lag_Depth")
            SetReportFormat("Last_Depth_TVDRT", "0.0")

            'Add YFC 20140210
            PropertyList.Add(New DoubleProperty("Last_Depth_TVD_ElevationCode", "Last Depth TVD" + elevationCode, Me, propListTVDElevationCode))
            SetKeyOverride("Last_Depth_TVD_ElevationCode", BaseTableName + "Midnight_TVDRT")
            SetReportFormat("Last_Depth_TVD_ElevationCode", "0.0")

            'Add YFC 20140210
            PropertyList.Add(New DoubleProperty("Footage_Depth", "Footage Depth", Me, propListFootageDepth))
            SetKeyOverride("Footage_Depth", BaseTableName + "Lag_Depth")
            SetReportFormat("Footage_Depth", "0.0")

            PropertyList.Add(New DoubleProperty("DepthMD", "Depth MD", Me, depthMDList))
            SetKeyOverride("DepthMD", "tblMLDataDepthMD")
            SetReportFormat("DepthMD", "0.00")

            PropertyList.Add(New DoubleProperty("TempIn", "Temp In", Me, tempInList))
            SetKeyOverride("TempIn", "tblMLDataTempIn")
            SetReportFormat("TempIn", "0.00")

            PropertyList.Add(New DoubleProperty("TempOut", "Temp Out", Me, tempOutList))
            SetKeyOverride("TempOut", "tblMLDataTempOut")
            SetReportFormat("TempOut", "0.00")

            PropertyList.Add(New DoubleProperty("DrillHrs", "Drill Hours", Me, drillHrsList))
            SetKeyOverride("DrillHrs", "tblMLDataDrillHrs")
            SetReportFormat("DrillHrs", "0.00")

            PropertyList.Add(New DoubleProperty("PrevDepthMD", "Prev Depth MD", Me, prevDepthMDList))
            SetKeyOverride("PrevDepthMD", "tblMLDataDepthMD")
            SetReportFormat("PrevDepthMD", "0.00")

            PropertyList.Add(New DoubleProperty("PrevDrillHrs", "Prev Drill Hours", Me, prevDrillHrsList))
            SetKeyOverride("PrevDrillHrs", "tblMLDataDrillHrs")
            SetReportFormat("PrevDrillHrs", "0.00")

            Dim ROPAverageList As New List(Of BaseProperty.ValueObject)
            Dim dblROPAverage As Double?
            Dim dblPenyebut As Double
            If morningRptTable.Rows.Count > 0 Then
                For i As Integer = 0 To morningRptTable.Rows.Count - 1
                    dblPenyebut = CDbl(drillHrsList(i).BaseValue()) - CDbl(prevDrillHrsList(i).BaseValue())
                    If Not IsDBNull(dblPenyebut) Then
                        If dblPenyebut = 0 Then
                            dblROPAverage = Nothing
                        Else
                            dblROPAverage = CDbl(propListFootageDepth(i).BaseValue()) / dblPenyebut
                        End If
                    Else
                        dblROPAverage = Nothing
                    End If
                    ROPAverageList.Add(New BaseProperty.ValueObject(dblROPAverage, False, drillHrsList(i).BaseKey()))
                Next
            End If

            PropertyList.Add(New DoubleProperty("ROPAverage", "ROP Average", Me, ROPAverageList))
            SetKeyOverride("ROPAverage", "BitRunDataAvg_ROP")
            SetReportFormat("ROPAverage", "0.0")


            'Add YFC 20140210
            PropertyList.Add(New DoubleProperty("Footage_Depth_TVDRT", "Footage Depth TVDRT", Me, propListFootageDepthTVDRT))
            SetKeyOverride("Footage_Depth_TVDRT", BaseTableName + "Lag_Depth")
            SetReportFormat("Footage_Depth_TVDRT", "0.0")

            'Add YFC 20140210
            PropertyList.Add(New DoubleProperty("Footage_Depth_TVD_ElevationCode", "Footage Depth TVD" + elevationCode, Me, propListFootageDepthTVDElevationCode))
            SetKeyOverride("Footage_Depth_TVD_ElevationCode", BaseTableName + "Midnight_TVDRT")
            SetReportFormat("Footage_Depth_TVD_ElevationCode", "0.0")


            'Get the last Casing
            Dim casingSql = <temp>
                                SELECT 
                                    LU_IntegrityCodeTable.Test_Type AS 'Test_Type', 
                                    Well_Casing_Table.WCAuto, 
                                    Well_Casing_Table.HoleID, 
                                    Well_Casing_Table.Seq, 
                                    Well_Casing_Table.String, 
                                    Well_Casing_Table.Shoe, 
                                    Well_Casing_Table.Weight, 
                                    Well_Casing_Table.Casing_ID, 
                                    Well_Casing_Table.Casing_OD, 
                                    Well_Casing_Table.Hole_Size, 
                                    Well_Casing_Table.Shoe_Depth_TVDRT, 
                                    Well_Casing_Table.Casing_Grade, 
                                    Well_Casing_Table.Casing_Thread, 
                                    Well_Casing_Table.Hole_Depth, 
                                    Well_Casing_Table.Integrity_Test, 
                                    Well_Casing_Table.Test_Type_Code, 
                                    Well_Casing_Table.Test_Depth, 
                                    Well_Casing_Table.Test_Depth_TVDRT as Test_Depth_TVD, 
                                    Well_Casing_Table.TestDateTime, 
                                    Well_Casing_Table.CsgSetDateTime, 
                                    tblSideTrack.WellType 
                                FROM 
                                    Well_Casing_Table 
                                    INNER JOIN tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID
                                    LEFT OUTER JOIN LU_IntegrityCodeTable ON Well_Casing_Table.Test_Type_Code = LU_IntegrityCodeTable.Test_Type_Code
                                WHERE 
                                    Well_Casing_Table.HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                ORDER BY
                                    Well_Casing_Table.Shoe DESC
                            </temp>.Value

            Dim casingTable = Me.Repository.GetDataTable(casingSql)

            'PropertyList.Add(GenerateCustomStringProperty("String", "String", casingTable))
            'SetLookupKey("String")


            'PropertyList.Add(GenerateCustomDoubleProperty("Shoe", "Shoe", casingTable))
            'SetLookupKey("Shoe")
            'SetReportFormat("Shoe", "0.00")

            'Loop thru the base properties to create the calculated properties
            '
            '
            Dim mdProp As BaseProperty = GetProperty("Midnight_Depth")
            Dim lastCasingPropList As New List(Of BaseProperty.ValueObject)
            Dim fitPropList As New List(Of BaseProperty.ValueObject)
            Dim fitNewPropList As New List(Of BaseProperty.ValueObject)
            Dim fitDepthPropList As New List(Of BaseProperty.ValueObject)
            Dim fitDepthTVDRTPropList As New List(Of BaseProperty.ValueObject)

            Dim lastCasingLonelyPropList As New List(Of BaseProperty.ValueObject)
            Dim lastCasingDepthLonelyPropList As New List(Of BaseProperty.ValueObject)

            Dim fitTypePropList As New List(Of BaseProperty.ValueObject)
            Dim costPropList As New List(Of BaseProperty.ValueObject)
            Dim periodPropList As New List(Of BaseProperty.ValueObject)
            Dim spudDatePropList As New List(Of BaseProperty.ValueObject)
            Dim daysFromSpudDatePropList As New List(Of BaseProperty.ValueObject)
            Dim dateRigOnLocationPropList = New List(Of BaseProperty.ValueObject)
            Dim daysOnLocationPropList = New List(Of BaseProperty.ValueObject)
            Dim depth24propList As New List(Of BaseProperty.ValueObject)
            Dim depth24TVDRTpropList As New List(Of BaseProperty.ValueObject)
            Dim progressPropList As New List(Of BaseProperty.ValueObject)
            Dim waterDepthPropList As New List(Of BaseProperty.ValueObject)
            Dim rigAboveDatumPropList As New List(Of BaseProperty.ValueObject)
            Dim daysOnWellPropList = New List(Of BaseProperty.ValueObject)
            Dim daysRigFromSpudList = New List(Of BaseProperty.ValueObject)

            Dim depth24TV_elevationCodepropList As New List(Of BaseProperty.ValueObject)

            Dim costCodePropList As New List(Of BaseProperty.ValueObject)
            Dim afeAmountPropList As New List(Of BaseProperty.ValueObject)
            Dim rigNamePropList As New List(Of BaseProperty.ValueObject)
            Dim depthTVDList As New List(Of BaseProperty.ValueObject)
            Dim oNewPoint As New PDSISCalc.cSurveyPoint



            For Each bv As BaseProperty.ValueObject In mdProp.BaseValues
                Dim dblMidnightDepth As Double
                Dim dtCasingDate As Date

                Dim ldateDiff As Integer
                If bv.ValueIsNull Then
                    dblMidnightDepth = 0
                Else
                    dblMidnightDepth = CDbl(bv.BaseValue)
                End If

                Dim reportDate As BaseProperty = GetProperty("Report_Date")
                Dim dtReportDate As DateTime = CDate(reportDate.GetValue(bv.BaseKey))
                Dim dtReportDateResult As DateTime

                If Not b6am Then
                    dtReportDateResult = dtReportDate + DgrHeader.TimeOfMM
                Else
                    dtReportDateResult = dtReportDate + DgrHeader.TimeOf6AM
                End If


                Dim filter As String = "Shoe <= " + dblMidnightDepth.ToString
                Dim sort As String = "Shoe DESC"

                Dim caseingRow As DataRow = Nothing
                For Each r As DataRow In casingTable.Select(filter, sort)
                    If Not IsDBNull(r.Item("CsgSetDateTime")) Then
                        dtCasingDate = CDate(r.Item("CsgSetDateTime"))
                        ldateDiff = CInt(DateDiff("h", dtCasingDate, dtReportDate.AddDays(1)))
                        If ldateDiff < 0 Then
                        Else
                            caseingRow = r
                            Exit For
                        End If

                    End If
                Next

                'do the rest
                Dim sFITTestType As String = String.Empty
                Dim sLastCasing As String = "N/A"
                Dim sFIT As String = "N/A"
                Dim sFITNew As Decimal
                Dim sFITDepth As Decimal
                Dim sFitDepthTVDRT As Decimal
                Dim sLastCasingLonely As String = String.Empty
                Dim sLastCasingDepthLonely As Double


                If Not caseingRow Is Nothing Then

                    If Not IsDBNull(caseingRow.Item("Integrity_Test")) Then
                        sFITNew = CDec(caseingRow.Item("Integrity_Test"))
                    End If

                    If Not IsDBNull(caseingRow.Item("Test_Depth")) Then
                        sFITDepth = CDec(caseingRow.Item("Test_Depth"))

                        oNewPoint = rep.Convertor.InterpolatePoint(CDbl(sFITDepth), wellDefn, rep)
                    End If

                    If Not IsDBNull(caseingRow.Item("Test_Depth_TVD")) Then
                        sFitDepthTVDRT = CDec(caseingRow.Item("Test_Depth_TVD"))

                        'oNewPoint = rep.Convertor.InterpolatePoint(CDbl(sFitDepthTVDRT), wellDefn, rep)
                    End If


                    If Not IsDBNull(caseingRow.Item("Test_Type_Code")) Then
                        sFITTestType = CStr(caseingRow.Item("Test_Type"))
                    End If
                    sLastCasing = CStr(caseingRow.Item("string")) & " @ "
                    sLastCasingLonely = CStr(caseingRow.Item("string"))
                    sLastCasingDepthLonely = CDbl(caseingRow.Item("shoe"))

                    Dim lbl As String = rep.Convertor.GetLabel("Well_Casing_TableShoe", wellDefn.WellUomType)
                    Dim newVal As Double = 0
                    If Not IsDBNull(caseingRow.Item("shoe")) Then
                        rep.Convertor.GetValue("Well_Casing_TableShoe", CDbl(caseingRow.Item("shoe")), wellDefn.WellUomType, newVal)
                        sLastCasing = sLastCasing & String.Format("{0}{1} MDRT", newVal.ToString("0"), lbl)

                        ' String.Format("{0}{1} ", newVal.ToString("0"), lbl)
                    Else
                        sLastCasing = sLastCasing & String.Format("{0}{1} MDRT", newVal.ToString("0"), lbl)
                        'sLastCasingDepthLonely = String.Format("{0}{1} ", newVal.ToString("0"), lbl)
                        'sLastCasingDepthLonely = CDec(caseingRow.Item("shoe"))
                    End If

                    Dim dblFITVal As Double = 0
                    If Not IsDBNull(caseingRow.Item("Integrity_Test")) Then
                        rep.Convertor.GetValue("Well_Casing_TableIntegrity_Test", CDbl(caseingRow.Item("Integrity_Test")), wellDefn.WellUomType, dblFITVal)
                    End If
                    lbl = rep.Convertor.GetLabel("Well_Casing_TableIntegrity_Test", wellDefn.WellUomType)
                    sFIT = String.Format("{0}{1} EMW @ ", dblFITVal.ToString("0.00"), lbl)

                    Dim dbltDepth As Double = 0
                    If Not IsDBNull(caseingRow.Item("Test_Depth")) Then
                        rep.Convertor.GetValue("Well_Casing_TableTest_Depth", CDbl(caseingRow.Item("Test_Depth")), wellDefn.WellUomType, dbltDepth)
                        sFIT = sFIT & dbltDepth.ToString("###0.0 ")
                    Else
                        sFIT = sFIT & Format(dbltDepth, "0.0 ")
                    End If
                    lbl = rep.Convertor.GetLabel("Well_Casing_TableTest_Depth", wellDefn.WellUomType)
                    sFIT = sFIT & lbl & " MDRT"

                End If

                If String.IsNullOrEmpty(sFITTestType) Then
                    sFITTestType = "Integrity Test"
                End If


                'Cost to date
                Dim dCostToDate As Double
                If dtReportDate <> DateTime.MinValue Then
                    Dim costSql = <temp>
                                    SELECT 
                                        SUM(Daily_Cost) AS Cost
                                    FROM 
                                        tblSidetrack,
                                        Morning_Report_Table 
                                    WHERE 
                                        Morning_Report_Table.HoleID = tblSidetrack.HoleID AND 
                                        tblSidetrack.HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> AND 
                                        Report_Date = '<%= dtReportDate.ToString("yyyy-MM-dd") %>'
                                  </temp>.Value

                    Dim costTable = Me.Repository.GetDataTable(costSql)

                    'If Not costTable.
                    If Not IsDBNull(costTable.Rows(0).Item("Cost")) Then
                        dCostToDate = CDbl(costTable.Rows(0).Item("Cost"))

                    End If
                End If

                'add the property values
                lastCasingPropList.Add(New BaseProperty.ValueObject(sLastCasing, False, bv.BaseKey))

                lastCasingLonelyPropList.Add(New BaseProperty.ValueObject(sLastCasingLonely, False, bv.BaseKey))
                lastCasingDepthLonelyPropList.Add(New BaseProperty.ValueObject(sLastCasingDepthLonely, False, bv.BaseKey))



                fitPropList.Add(New BaseProperty.ValueObject(sFIT, False, bv.BaseKey))
                fitTypePropList.Add(New BaseProperty.ValueObject(sFITTestType, False, bv.BaseKey))
                costPropList.Add(New BaseProperty.ValueObject(dCostToDate, False, bv.BaseKey))
                fitNewPropList.Add(New BaseProperty.ValueObject(sFITNew, False, bv.BaseKey))
                fitDepthPropList.Add(New BaseProperty.ValueObject(sFITDepth, False, bv.BaseKey))
                fitDepthTVDRTPropList.Add(New BaseProperty.ValueObject(sFitDepthTVDRT, False, bv.BaseKey))

                If Not oNewPoint Is Nothing Then
                    depthTVDList.Add(New BaseProperty.ValueObject(oNewPoint.TrueVerticalDepth, False, bv.BaseKey))
                Else
                    depthTVDList.Add(New BaseProperty.ValueObject(DBNull.Value, True, bv.BaseKey))
                End If

                Dim periodStr As String = String.Empty
                If Not b6am Then
                    periodStr = "00:00 - 24:00 Hours"
                Else
                    periodStr = "06:00 - 06:00 Hours"
                End If
                periodPropList.Add(New BaseProperty.ValueObject(periodStr, False, bv.BaseKey))

                Dim dblMinute As Double
                Dim dblHours As Double
                Dim dblDays As Double
                Dim dblRigDays As Double

                If spudDate.HasValue Then
                    spudDatePropList.Add(New BaseProperty.ValueObject(spudDate.Value, False, bv.BaseKey))
                    dblMinute = DateDiff(DateInterval.Second, spudDate.Value, dtReportDateResult)
                    'If Not b6am Then
                    '    dblMinute = DateDiff(DateInterval.Second, spudDate.Value, dtReportDate + DgrHeader.TimeOfMM)
                    'Else
                    '    dblMinute = DateDiff(DateInterval.Second, spudDate.Value, dtReportDate + DgrHeader.TimeOf6AM)
                    'End If
                    dblHours = dblMinute / 3600
                    'dblHours = dblMinute / 60
                    dblDays = dblHours / 24
                    daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(dblDays, False, bv.BaseKey))

                    'Dim daysFromSpud = (dtReportDate + DgrHeader.TwentyFourHours - spudDate.Value).TotalDays
                    'daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(daysFromSpud, False, bv.BaseKey))
                Else
                    spudDatePropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
                    daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(0, False, bv.BaseKey))
                End If

                dblMinute = 0
                If dateRigOnLocation.HasValue Then
                    dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(dateRigOnLocation.Value, False, bv.BaseKey))
                    dblMinute = DateDiff(DateInterval.Second, dateRigOnLocation.Value, dtReportDateResult)
                    'If Not b6am Then
                    '    dblMinute = DateDiff(DateInterval.Second, dateRigOnLocation.Value, dtReportDate + DgrHeader.TimeOfMM)
                    'Else
                    '    dblMinute = DateDiff(DateInterval.Second, dateRigOnLocation.Value, dtReportDate + DgrHeader.TimeOf6AM)
                    'End If
                    dblHours = dblMinute / 3600
                    dblDays = dblHours / 24
                    daysOnLocationPropList.Add(New BaseProperty.ValueObject(dblDays, False, bv.BaseKey))

                    'Dim daysOnLocation = (dtReportDate + DgrHeader.TwentyFourHours - dateRigOnLocation.Value).TotalDays
                    'daysOnLocationPropList.Add(New BaseProperty.ValueObject(daysOnLocation, False, bv.BaseKey))
                Else
                    dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
                    daysOnLocationPropList.Add(New BaseProperty.ValueObject(0, False, bv.BaseKey))
                End If

                dblMinute = 0
                Dim dblSumTotalWellMinute As Double
                Const tandaLebihKecil As String = "<="
                Dim dateWellSQL = <temp>
                                SELECT 
	                                    Start_Section_Date
	                                    , End_Section_Date  
                                FROM Drilling_Phase WHERE HoleId = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
	                                    and  IsSpud is null and IsTdReached is null and Start_Section_Date <%= tandaLebihKecil %> '<%= dtReportDateResult %>'
                                ORDER BY Phase 
                              </temp>.Value

                'Dim dtReportResult As Date = Date.Now
                'If Not b6am Then
                '    dtReportResult = dtReportDate + DgrHeader.TimeOfMM
                'Else
                '    dtReportResult = dtReportDate + DgrHeader.TimeOf6AM
                'End If


                'If CDate(dtReportDateResult) = CDate("08/02/2024  23:59:59") Then
                '    Dim a As String
                '    a = "ada"
                'End If

                Dim dateWellTable = Me.Repository.GetDataTable(dateWellSQL)
                If dateWellTable IsNot Nothing Then
                    dblSumTotalWellMinute = 0
                    dblHours = 0
                    dblDays = 0
                    For intI As Integer = 0 To dateWellTable.Rows.Count - 1
                        dblMinute = 0
                        If intI = dateWellTable.Rows.Count - 1 Then
                            If Not IsDBNull(dateWellTable.Rows(intI).Item("End_Section_Date")) Then
                                If CDate(dateWellTable.Rows(intI).Item("End_Section_Date")) > dtReportDateResult Then
                                    dblMinute = DateDiff(DateInterval.Second, CDate(dateWellTable.Rows(intI).Item("Start_Section_Date")), dtReportDateResult)
                                Else
                                    dblMinute = DateDiff(DateInterval.Second, CDate(dateWellTable.Rows(intI).Item("Start_Section_Date")), CDate(dateWellTable.Rows(intI).Item("End_Section_Date")))
                                End If
                            Else
                                dblMinute = DateDiff(DateInterval.Second, CDate(dateWellTable.Rows(intI).Item("Start_Section_Date")), dtReportDateResult)
                            End If
                        Else
                            If Not IsDBNull(dateWellTable.Rows(intI).Item("End_Section_Date")) Then


                                dblMinute = DateDiff(DateInterval.Second, CDate(dateWellTable.Rows(intI).Item("Start_Section_Date")), CDate(dateWellTable.Rows(intI).Item("End_Section_Date")))
                            End If
                        End If



                        dblSumTotalWellMinute += dblMinute
                    Next

                    dblHours = dblSumTotalWellMinute / 3600
                    dblDays = dblHours / 24

                    dblRigDays = dblDays - cummulativeSpudDays

                    daysOnWellPropList.Add(New BaseProperty.ValueObject(dblDays, False, bv.BaseKey))
                    daysRigFromSpudList.Add(New BaseProperty.ValueObject(dblRigDays, False, bv.BaseKey))
                End If

                ''set the well dates
                'If isBatchDrilling = False Then
                '    If spudDate.HasValue Then
                '        Dim spudDateValue = spudDate.Value
                '        spudDatePropList.Add(New BaseProperty.ValueObject(spudDateValue, False, bv.BaseKey))
                '        If Not b6am Then
                '            Dim daysFromSpud = (dtReportDate + DgrHeader.TwentyFourHours - spudDateValue).TotalDays
                '            daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(daysFromSpud, False, bv.BaseKey))
                '        Else
                '            Dim daysFromSpud = (dtReportDate + DgrHeader.SixHours - spudDateValue).TotalDays
                '            daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(daysFromSpud, False, bv.BaseKey))
                '        End If
                '    Else
                '        spudDatePropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
                '        daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))
                '    End If

                '    If dateRigOnLocation.HasValue Then
                '        Dim dateRigOnLocationValue = dateRigOnLocation.Value
                '        dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(dateRigOnLocationValue, False, bv.BaseKey))

                '        Dim daysOnLocation = (dtReportDate + DgrHeader.TwentyFourHours - dateRigOnLocationValue).TotalDays
                '        daysOnLocationPropList.Add(New BaseProperty.ValueObject(daysOnLocation, False, bv.BaseKey))
                '    Else
                '        dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
                '        daysOnLocationPropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))
                '    End If
                'Else
                '    If spudDate.HasValue Then
                '        Dim spudDateValue = spudDate.Value
                '        spudDatePropList.Add(New BaseProperty.ValueObject(spudDateValue, False, bv.BaseKey))
                '    Else
                '        spudDatePropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
                '    End If
                '    If dateRigOnLocation.HasValue Then
                '        Dim dateRigOnLocationValue = dateRigOnLocation.Value
                '        dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(dateRigOnLocationValue, False, bv.BaseKey))
                '    Else
                '        dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
                '    End If

                '    Dim startEndSection As Date
                '    Dim dateEndSection As Date
                '    Dim dateEndSectionBefore As Date
                '    Dim selisihDays As Double
                '    Dim selisihDaysBefore As Double
                '    Dim totalSelisihDays As Double
                '    Dim dtReportDateOriginal As DateTime
                '    If Not b6am Then
                '        dtReportDateOriginal = dtReportDate + DgrHeader.TwentyFourHours
                '    Else
                '        dtReportDateOriginal = dtReportDate + DgrHeader.SixHours
                '    End If

                '    totalSelisihDays = 0
                '    Dim drillingPhaseSql = <temp>
                '                    SELECT 
                '                        * 
                '                    FROM Drilling_Phase 
                '                    WHERE HoleId = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> order by start_section_date
                '                  </temp>.Value

                '    Dim drillingPhaseTable = Me.Repository.GetDataTable(drillingPhaseSql)
                '    If drillingPhaseTable.Rows.Count > 0 Then
                '        For i As Integer = 0 To drillingPhaseTable.Rows.Count - 1
                '            selisihDays = 0
                '            If Not IsDBNull(drillingPhaseTable.Rows(i)("End_Section_Date")) Then
                '                dateEndSection = CDate(drillingPhaseTable.Rows(i)("End_Section_Date"))
                '                selisihDays = (CDate(drillingPhaseTable.Rows(i)("End_Section_Date")) - CDate(drillingPhaseTable.Rows(i)("Start_Section_Date"))).TotalDays
                '            Else
                '                dateEndSection = CDate(drillingPhaseTable.Rows(i)("Start_Section_Date"))
                '            End If
                '            startEndSection = CDate(drillingPhaseTable.Rows(i)("Start_Section_Date"))

                '            If dtReportDateOriginal >= startEndSection And dtReportDateOriginal < dateEndSection Then
                '                selisihDays = (dtReportDateOriginal - startEndSection).TotalDays
                '                totalSelisihDays = totalSelisihDays + selisihDays
                '                Exit For
                '            Else
                '                If i = drillingPhaseTable.Rows.Count - 1 Then
                '                    If dtReportDateOriginal > startEndSection Then
                '                        selisihDays = (dtReportDateOriginal - startEndSection).TotalDays
                '                        totalSelisihDays = totalSelisihDays + selisihDays
                '                        Exit For
                '                    Else
                '                        Exit For
                '                    End If
                '                Else
                '                    If dtReportDateOriginal > startEndSection Then
                '                        totalSelisihDays = totalSelisihDays + selisihDays
                '                    Else
                '                        Exit For
                '                    End If
                '                End If
                '            End If
                '        Next

                '        daysOnLocationPropList.Add(New BaseProperty.ValueObject(totalSelisihDays, False, bv.BaseKey))

                '    Else
                '        daysOnLocationPropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))
                '    End If

                '    'daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))

                '    Dim dateSpud As Date
                '    Dim dateSpudBefore As Date
                '    totalSelisihDays = 0
                '    Dim spudDateSql = <temp>
                '                    SELECT 
                '                        Start_Section_Date 
                '                    FROM Drilling_Phase 
                '                    WHERE IsSpud = 1 
                '                        And HoleId = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                '                    order by start_section_date
                '                  </temp>.Value

                '    Dim spudDateTable = Me.Repository.GetDataTable(spudDateSql)
                '    If spudDateTable.Rows.Count > 0 Then
                '        dateSpudBefore = CDate(spudDateTable.Rows(0)("Start_Section_Date"))
                '        dateSpud = CDate(spudDateTable.Rows(0)("Start_Section_Date"))
                '        If dtReportDateOriginal < dateSpud Then
                '        Else
                '            Dim drillingPhaseSpudSql = <temp>
                '                    SELECT 
                '                        * 
                '                    FROM Drilling_Phase 
                '                    WHERE HoleId = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                '                        AND Start_Section_Date > '<%= dateSpud.ToString("yyyy-MM-dd") %>'  
                '                        AND IsSpud is null 
                '                    order by start_section_date
                '                  </temp>.Value

                '            Dim drillingPhaseSpudTable = Me.Repository.GetDataTable(drillingPhaseSpudSql)
                '            If drillingPhaseSpudTable.Rows.Count > 0 Then
                '                For i As Integer = 0 To drillingPhaseSpudTable.Rows.Count - 1
                '                    If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
                '                        dateEndSection = CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))
                '                    Else
                '                        dateEndSection = CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date"))
                '                    End If

                '                    If dtReportDateOriginal < dateEndSection Then
                '                        If dtReportDateOriginal > dateSpud Then
                '                            dateSpudBefore = dateSpud
                '                        End If
                '                        selisihDays = (dtReportDateOriginal - dateSpudBefore).TotalDays
                '                        totalSelisihDays = totalSelisihDays + selisihDays
                '                        Exit For
                '                    Else
                '                        If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
                '                            selisihDays = (CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) - dateSpud).TotalDays
                '                        Else
                '                            selisihDays = (dtReportDateOriginal - dateSpud).TotalDays  '(CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date")) - dateSpud).TotalDays
                '                        End If
                '                        totalSelisihDays = totalSelisihDays + selisihDays
                '                        If Not IsDBNull(drillingPhaseSpudTable.Rows(i)("End_Section_Date")) Then
                '                            dateSpudBefore = CDate(drillingPhaseSpudTable.Rows(i)("End_Section_Date"))
                '                        Else
                '                            dateSpudBefore = CDate(drillingPhaseSpudTable.Rows(i)("Start_Section_Date"))
                '                        End If

                '                    End If

                '                    If i < drillingPhaseSpudTable.Rows.Count - 1 Then
                '                        dateSpud = CDate(drillingPhaseSpudTable.Rows(i + 1)("Start_Section_Date"))
                '                    End If
                '                Next
                '            Else
                '            End If
                '        End If

                '        daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(totalSelisihDays, False, bv.BaseKey))
                '    Else
                '        daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))
                '    End If

                '    'select * from drilling_phase WHERE HoleId = " & SqlChar(Current.Well.HoleID) & " And Start_Section_Date > '" & Format(dateSpud, "yyyy-MM-dd") & "' and IsSpud is null order by start_section_date
                'End If


                'depth @ 24
                Dim depthat24h As String
                If Not b6am Then
                    depthat24h = String.Format("{0} {1} MDRT", dblMidnightDepth.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_Depth", wellDefn.WellUomType))
                Else
                    Dim sixamDepth As BaseProperty = GetProperty("Six_am_Depth")
                    Dim sixamDepthDbl As Double = CDbl(sixamDepth.GetValue(bv.BaseKey))
                    depthat24h = String.Format("{0} {1} MDRT", sixamDepthDbl.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableSix_am_Depth", wellDefn.WellUomType))
                End If
                depth24propList.Add(New BaseProperty.ValueObject(depthat24h, False, bv.BaseKey))

                'depth @ TVDRT
                Dim depthatTVDRT As String
                Dim depthatTV_elevationCode As String
                Dim depthatTV_elevationCodeValue As Double

                If Not b6am Then
                    Dim Midnight_TVDRTprop As BaseProperty = GetProperty("Midnight_TVDRT")
                    Dim Midnight_TVDRTdbl As Double = CDbl(Midnight_TVDRTprop.GetValue(bv.BaseKey))
                    depthatTVDRT = String.Format("{0} {1} TVDRT", Midnight_TVDRTdbl.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_TVDRT", wellDefn.WellUomType))

                    Dim realrt As Double
                    rep.Convertor.GetValue("Well_TableRig_RT_above_Datum", rigRtAboveDatum, wellDefn.WellUomType, realrt)


                    depthatTV_elevationCodeValue = Midnight_TVDRTdbl - realrt
                    depthatTV_elevationCode = String.Format("{0} {1} TVD{2}", depthatTV_elevationCodeValue.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_TVDRT", wellDefn.WellUomType), elevationCode)

                Else
                    Dim Current_TVDprop As BaseProperty = GetProperty("Current_TVD")
                    Dim Current_TVDdbl As Double = CDbl(Current_TVDprop.GetValue(bv.BaseKey))
                    depthatTVDRT = String.Format("{0} {1} TVDRT", Current_TVDdbl.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableCurrent_TVD", wellDefn.WellUomType))

                    Dim realrt As Double
                    rep.Convertor.GetValue("Well_TableRig_RT_above_Datum", realrt, wellDefn.WellUomType, realrt)

                    depthatTV_elevationCodeValue = Current_TVDdbl - rigRtAboveDatum
                    depthatTV_elevationCode = String.Format("{0} {1} TVD{2}", depthatTV_elevationCodeValue.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_TVDRT", wellDefn.WellUomType), elevationCode)
                End If

                depth24TVDRTpropList.Add(New BaseProperty.ValueObject(depthatTVDRT, False, bv.BaseKey))
                depth24TV_elevationCodepropList.Add(New BaseProperty.ValueObject(depthatTV_elevationCode, False, bv.BaseKey))


                'Progress
                Dim progressStr As Double
                Dim lastDepthProp As BaseProperty = GetProperty("Last_Depth")
                Dim dblLastDepth As Double = CDbl(lastDepthProp.GetValue(bv.BaseKey))
                If Not b6am Then

                    progressStr = dblMidnightDepth - dblLastDepth
                Else
                    Dim sixamDepth As BaseProperty = GetProperty("Six_am_Depth")
                    Dim sixamDepthDbl As Double = CDbl(sixamDepth.GetValue(bv.BaseKey))
                    progressStr = sixamDepthDbl - dblLastDepth
                End If
                progressPropList.Add(New BaseProperty.ValueObject(progressStr, False, bv.BaseKey))


                'Days On Location
                If Not b6am Then

                End If

                'Days From Spud




                'waterDepth
                waterDepthPropList.Add(New BaseProperty.ValueObject(waterDepth, False, bv.BaseKey))
                rigAboveDatumPropList.Add(New BaseProperty.ValueObject(rigRtAboveDatum, False, bv.BaseKey))
                costCodePropList.Add(New BaseProperty.ValueObject(costCode, False, bv.BaseKey))
                afeAmountPropList.Add(New BaseProperty.ValueObject(afeAmount, False, bv.BaseKey))
                rigNamePropList.Add(New BaseProperty.ValueObject(rigName, False, bv.BaseKey))




            Next

            Dim ls_depth As BaseProperty = GetProperty("LastSurveyDepth")
            Dim ls_TVDRTPropList As New List(Of BaseProperty.ValueObject)
            Dim ls_TVDElevationCodePropList As New List(Of BaseProperty.ValueObject)
            Dim ls_Local_XPropList As New List(Of BaseProperty.ValueObject)
            Dim ls_Local_YPropList As New List(Of BaseProperty.ValueObject)
            Dim ls_DLSPropList As New List(Of BaseProperty.ValueObject)
            Dim ls_Vert_SectionPropList As New List(Of BaseProperty.ValueObject)

            If Not ls_depth Is Nothing Then
                For Each bv As BaseProperty.ValueObject In ls_depth.BaseValues
                    Dim last_survey_depth As Double = CDbl(bv.BaseValue)


                    Dim ls_TVDRT As Double
                    Dim ls_TVDElevationCode As Double
                    Dim ls_Local_X As Double
                    Dim ls_Local_Y As Double
                    Dim ls_DLS As Double
                    Dim ls_Vert_Section As Double
                    getSurveyInformation(last_survey_depth, ls_TVDRT, ls_TVDElevationCode, ls_Local_X, ls_Local_Y, ls_DLS, ls_Vert_Section)

                    ls_TVDRTPropList.Add(New BaseProperty.ValueObject(ls_TVDRT, False, bv.BaseKey))
                    ls_TVDElevationCodePropList.Add(New BaseProperty.ValueObject(ls_TVDElevationCode, False, bv.BaseKey))
                    ls_Local_XPropList.Add(New BaseProperty.ValueObject(ls_Local_X, False, bv.BaseKey))
                    ls_Local_YPropList.Add(New BaseProperty.ValueObject(ls_Local_Y, False, bv.BaseKey))
                    ls_DLSPropList.Add(New BaseProperty.ValueObject(ls_DLS, False, bv.BaseKey))
                    ls_Vert_SectionPropList.Add(New BaseProperty.ValueObject(ls_Vert_Section, False, bv.BaseKey))



                Next
                PropertyList.Add(New DoubleProperty("TVDRT", "Last Survey TVDRT", Me, ls_TVDRTPropList))
                PropertyList.Add(New DoubleProperty("TVD_elevationCode", "Last Survey TVD" & wellDefn.ElevationCode, Me, ls_TVDElevationCodePropList))
                PropertyList.Add(New DoubleProperty("Local_X", "Last Survey +N/S-", Me, ls_Local_XPropList))
                PropertyList.Add(New DoubleProperty("Local_Y", "Last Survey -E/W-", Me, ls_Local_YPropList))
                PropertyList.Add(New DoubleProperty("DLS", "Last Survey Dogleg", Me, ls_DLSPropList))
                PropertyList.Add(New DoubleProperty("Vert_Section", "Last Survey VertSerc", Me, ls_Vert_SectionPropList))



            End If


            SetKeyOverride("TVD_elevationCode", "Dir_Survey_Station" + "TVDSS")
            SetReportFormat("TVD_elevationCode", "0.0")
            SetKeyOverride("TVDRT", "Dir_Survey_Station" + "TVDRT")
            SetReportFormat("TVDRT", "0.0")
            SetKeyOverride("Local_X", "Dir_Survey_Station" + "Local_X")
            SetReportFormat("Local_X", "0.0")
            SetKeyOverride("Local_Y", "Dir_Survey_Station" + "Local_Y")
            SetReportFormat("Local_Y", "0.0")
            SetKeyOverride("DLS", "Dir_Survey_Station" + "DLS")
            SetReportFormat("DLS", "0.0")
            SetKeyOverride("Vert_Section", "Dir_Survey_Station" + "Vert_Section")
            SetReportFormat("Vert_Section", "0.0")



            'now create the props
            PropertyList.Add(New StringProperty("Last_Casing", "Last Casing", Me, lastCasingPropList))
            SetLookupKey("Last_Casing")

            'PropertyList.Add(GenerateCustomStringProperty("String", "String", casingTable))
            'SetLookupKey("String")


            'PropertyList.Add(GenerateCustomDoubleProperty("Shoe", "Shoe", casingTable))
            'SetLookupKey("Shoe")
            'SetReportFormat("Shoe", "0.00")

            PropertyList.Add(New StringProperty("Casing", "Casing", Me, lastCasingLonelyPropList))
            SetLookupKey("Casing")

            PropertyList.Add(New DoubleProperty("Casing_Depth", "Casing Depth", Me, lastCasingDepthLonelyPropList))
            SetLookupKeyFull("Casing_Depth", "Well_Casing_Table")
            SetReportFormat("Casing_Depth", "0.0")



            PropertyList.Add(New StringProperty("FitSummary", "FIT Summary", Me, fitPropList))
            SetLookupKey("FitSummary")

            PropertyList.Add(New DoubleProperty("Fit", "FIT", Me, fitNewPropList))
            SetKeyOverride("Fit", "Well_Casing_TableIntegrity_Test")


            PropertyList.Add(New DoubleProperty("FitDepth", "FIT Depth", Me, fitDepthPropList))
            SetKeyOverride("FitDepth", "Well_Casing_TableTest_Depth")
            SetReportFormat("FitDepth", "0.0")

            PropertyList.Add(New DoubleProperty("FitDepthTVD", "FIT Depth TVD", Me, fitDepthTVDRTPropList))
            SetKeyOverride("FitDepthTVD", "Well_Casing_TableTest_Depth_TVD")
            SetReportFormat("FitDepthTVD", "0.0")

            'PropertyList.Add(New DoubleProperty("FitDepthTVD", "FIT Depth TVD", Me, depthTVDList))
            'SetKeyOverride("FitDepthTVD", "Well_Casing_TableTest_Depth")
            'SetReportFormat("FitDepthTVD", "0.0")

            PropertyList.Add(New StringProperty("FitType", "FIT Type", Me, fitTypePropList))
            SetLookupKey("FitType")

            PropertyList.Add(New StringProperty("DailyCost", "Daily Cost", Me, costPropList))
            SetLookupKey("DailyCost")
            SetReportFormat("DailyCost", "C")

            PropertyList.Add(New StringProperty("ReportPeriod", "Report Period", Me, periodPropList))
            SetLookupKey("ReportPeriod")

            PropertyList.Add(New DateTimeProperty("SpudDate", "Spud Date", Me, spudDatePropList))
            SetLookupKey("SpudDate")
            SetReportFormat("SpudDate", "dd-MMM-yyyy HH:mm")



            Me.PropertyList.Add(GenerateCustomDoubleProperty("DaysFromST", "Days From ST", morningRptTable))
            Me.SetLookupKey("DaysFromST")
            Me.SetReportFormat("DaysFromST", "0.00")

            Me.PropertyList.Add(New DateTimeProperty("Date_on_Location", "Date Rig on Location", Me, dateRigOnLocationPropList))
            Me.SetLookupKey("Date_on_Location")
            Me.SetReportFormat("Date_on_Location", "dd-MMM-yyyy HH:mm")



            PropertyList.Add(New StringProperty("Depth24HrMDRT", "Depth @ 24 Hrs MDRT", Me, depth24propList))
            SetLookupKey("Depth24HrMDRT")

            PropertyList.Add(New StringProperty("Depth24HrTVDRT", "Depth @ 24 Hrs TVDRT", Me, depth24TVDRTpropList))
            SetLookupKey("Depth24HrTVDRT")

            PropertyList.Add(New DoubleProperty("Progress", "Progress", Me, progressPropList))
            SetKeyOverride("Progress", BaseTableName + "Lag_Depth")
            SetReportFormat("Progress", "0.0")

            PropertyList.Add(New DoubleProperty("Water_Depth", "Water Depth", Me, waterDepthPropList))
            SetLookupKeyFull("Water_Depth", "Well_Table")
            SetReportFormat("Water_Depth", "0.0")

            PropertyList.Add(New DoubleProperty("Rig_RT_above_Datum", "RT", Me, rigAboveDatumPropList))
            SetLookupKeyFull("Rig_RT_above_Datum", "Well_Table")
            SetReportFormat("Rig_RT_above_Datum", "0.0")

            PropertyList.Add(New StringProperty("Cost_Code", "AFE Code", Me, costCodePropList))
            SetLookupKeyFull("Cost_Code", "Well_Table")

            PropertyList.Add(New DoubleProperty("AFE_Amount", "AFE Amount", Me, afeAmountPropList))
            SetLookupKeyFull("AFE_Amount", "Well_Table")
            SetReportFormat("AFE_Amount", "C")

            PropertyList.Add(New StringProperty("Rig_Name", "Rig", Me, rigNamePropList))
            SetLookupKeyFull("Rig_Name", "Well_Table")


            'PropertyList.Add(New DoubleProperty("Depth@24Hrs_TVDSS", "Depth@24Hrs_TVDSS", Me, depth24TV_elevationCodepropList))
            'SetKeyOverride("Depth@24Hrs_TVDSS", "Well_TableWaterDepth")
            'SetReportFormat("Depth@24Hrs_TVDSS", "0.0")

            PropertyList.Add(New StringProperty("Depth24HrTVD_elevationCode", "Depth @ 24 Hrs TVD" + elevationCode, Me, depth24TV_elevationCodepropList))
            SetLookupKey("Depth24HrTVD_elevationCode")


            Me.PropertyList.Add(New DoubleProperty("DaysOnLocation", "Days on Location", Me, daysOnLocationPropList))
            Me.SetLookupKey("DaysOnLocation")
            Me.SetReportFormat("DaysOnLocation", "0.00")

            Me.PropertyList.Add(New DoubleProperty("DaysFromSpudDate", "Days From Spud", Me, daysFromSpudDatePropList))
            Me.SetLookupKey("DaysFromSpudDate")
            Me.SetReportFormat("DaysFromSpudDate", "0.00")

            Me.PropertyList.Add(New DoubleProperty("DaysOnWell", "Days On Well", Me, daysOnWellPropList))
            Me.SetLookupKey("DaysOnWell")
            Me.SetReportFormat("DaysOnWell", "0.00")

            Me.PropertyList.Add(New DoubleProperty("RigDaysFromSpud", "Rig Days From Spud", Me, daysRigFromSpudList))
            Me.SetLookupKey("RigDaysFromSpud")
            Me.SetReportFormat("RigDaysFromSpud", "0.00")





            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Bit_Size"
                        bp.DisplayName = "Bit Size"
                    Case "Mud_Weight"
                        bp.DisplayName = "Mud Weight"

                    Case "Mud_Type"
                        bp.DisplayName = "Mud Type"

                    Case "Dxc"
                        bp.DisplayName = "Dxc Trend"

                    Case "ECD_TD"
                        bp.DisplayName = "ECD at TD"
                    Case "Pore_Pressure"
                        bp.DisplayName = "Pore Pressure"
                    Case "LastSurveyDepth"
                        bp.DisplayName = "Last Survey Depth"
                    Case "LastSurveyInclination"
                        bp.DisplayName = "Last Survey Inclination"
                    Case "LastSurveyAzimuth"
                        bp.DisplayName = "Last Survey Azimuth"

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub


    Private Sub getSurveyInformation(ByVal surveyDepth As Double, ByRef ls_TVDRT As Double, ByRef ls_TVDElevationCode As Double, ByRef ls_Local_X As Double, ByRef ls_Local_Y As Double, ByRef ls_DLS As Double, ByRef ls_Vert_Section As Double)
        If Not _surveySummaryCache Is Nothing Then
            Dim recCount As Integer = _surveySummaryCache.PropertyList(0).BaseValues.Count
            Dim matchId As Integer = 0
            Dim found As Boolean = False
            For i As Integer = 0 To recCount - 1

                Dim depthIn As Double = CDbl(_surveySummaryCache.GetProperty("Survey_Depth").BaseValues(i).BaseValue)

                If depthIn = surveyDepth Then
                    found = True
                End If
                If found Then
                    matchId = i
                    Exit For
                End If
            Next

            If found Then
                ls_TVDRT = CDbl(_surveySummaryCache.GetProperty("TVDRT").BaseValues(matchId).BaseValue)
                ls_TVDElevationCode = CDbl(_surveySummaryCache.GetProperty("TVD_elevationCode").BaseValues(matchId).BaseValue)
                ls_Local_X = CDbl(_surveySummaryCache.GetProperty("Local_X").BaseValues(matchId).BaseValue)
                ls_Local_Y = CDbl(_surveySummaryCache.GetProperty("Local_Y").BaseValues(matchId).BaseValue)
                ls_DLS = CDbl(_surveySummaryCache.GetProperty("DLS").BaseValues(matchId).BaseValue)
                ls_Vert_Section = CDbl(_surveySummaryCache.GetProperty("Vert_Section").BaseValues(matchId).BaseValue)
            End If

        End If


    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR Header"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRHeader"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Morning_Report_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Daily Geological Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the daily geological report header for a well"
        End Get
    End Property

    'Private _surveySummaryCache As SurveySummary

    'Private Shared ReadOnly TwentyFourHours As New TimeSpan(24, 0, 0)

    'Private Sub getBitInformation(ByVal wellDefn As WellDefinition, ByVal sixAMDepth As Double, ByRef bitName As String, ByRef bitType As String)
    '    Const tanda As String = "<="
    '    Dim sql = <temp>
    '                    SELECT TOP 1
    '                        BitName
    '                        , BitType
    '                    FROM 
    '                        BitRunData 
    '                    WHERE 
    '                        DepthIn <%= tanda %><%= sixAMDepth %>
    '                        AND  Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
    '                    ORDER BY 
    '                        DateIn DESC
    '                  </temp>.Value

    '    Dim dt = Me.Repository.GetDataTable(sql)

    '    If dt.Rows.Count > 0 Then
    '        bitName = CStr(dt.Rows(0).Item("BitName"))
    '        bitType = CStr(dt.Rows(0).Item("BitType"))
    '    Else
    '        bitName = String.Empty
    '        bitType = String.Empty
    '    End If
    'End Sub

    'Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter), ByVal surveySummaryCache As SurveySummary)
    '    'get data connection
    '    'execute query
    '    'parse the datatable and populate class properties
    '    MyBase.New(rep, plist)
    '    _surveySummaryCache = surveySummaryCache

    '    Dim b6am = (wellDefn.ReportPeriod = 1)

    '    Try
    '        'load wellDataSource info
    '        Dim wellSourceSql = <temp>
    '                                SELECT 
    '                                    Spud_Date,
    '                                    Date_on_Location,
    '                                    OffShore,
    '                                    Water_Depth,
    '                                    GL_Elevation,
    '                                    Rig_RT_above_Datum,
    '                                    LU_Well_Elevations.Elevation_Code,
    '                                    Rig_Name,
    '                                    Cost_Code,
    '                                    AFE_Amount 
    '                                FROM 
    '                                    Well_Table 
    '                                    LEFT OUTER JOIN LU_Well_Elevations ON Well_Table.WEAuto = LU_Well_Elevations.WEAuto
    '                                WHERE 
    '                                    Seq = <%= BaseClass.SqlGUID(wellDefn.WellId) %>
    '                            </temp>.Value


    '        Dim wellSourceTable = Me.Repository.GetDataTable(wellSourceSql)

    '        Dim spudDate As Date?
    '        Dim dateRigOnLocation As Date?
    '        Dim waterDepth As Double
    '        Dim rigRtAboveDatum As Double
    '        Dim costCode As String = String.Empty
    '        Dim afeAmount As Double
    '        Dim rigName As String = String.Empty
    '        Dim elevationCode As String = String.Empty

    '        If wellSourceTable.Rows.Cast(Of DataRow).Any() Then
    '            Dim firstRow = wellSourceTable.Rows.OfType(Of DataRow).First()

    '            spudDate = CNDate(firstRow("Spud_Date"))
    '            dateRigOnLocation = CNDate(firstRow("Date_on_Location"))

    '            If CBool(wellSourceTable.Rows(0).Item("OffShore")) Then
    '                If Not IsDBNull(wellSourceTable.Rows(0).Item("Water_Depth")) Then
    '                    waterDepth = CDbl(wellSourceTable.Rows(0).Item("Water_Depth"))
    '                End If
    '            Else
    '                If Not IsDBNull(wellSourceTable.Rows(0).Item("GL_Elevation")) Then
    '                    waterDepth = CDbl(wellSourceTable.Rows(0).Item("GL_Elevation"))
    '                End If
    '            End If

    '            If Not IsDBNull(wellSourceTable.Rows(0).Item("Rig_RT_above_Datum")) Then
    '                rigRtAboveDatum = CDbl(wellSourceTable.Rows(0).Item("Rig_RT_above_Datum"))
    '            End If

    '            If Not IsDBNull(wellSourceTable.Rows(0).Item("Cost_Code")) Then
    '                costCode = CStr(wellSourceTable.Rows(0).Item("Cost_Code"))
    '            End If

    '            If Not IsDBNull(wellSourceTable.Rows(0).Item("AFE_Amount")) Then
    '                afeAmount = CDbl(wellSourceTable.Rows(0).Item("AFE_Amount"))
    '            End If

    '            If Not IsDBNull(wellSourceTable.Rows(0).Item("Rig_Name")) Then
    '                rigName = CStr(wellSourceTable.Rows(0).Item("Rig_Name"))
    '            End If

    '            If Not IsDBNull(wellSourceTable.Rows(0).Item("Elevation_Code")) Then
    '                elevationCode = CStr(wellSourceTable.Rows(0).Item("Elevation_Code"))
    '            End If

    '        End If


    '        'Ensure to set the filterKey for parameterised datasets

    '        Dim morningReportSql = <temp>
    '                                SELECT 
    '                                    MRAuto AS 'FilterKey', 
    '                                    Current_TVD - <%= rigRtAboveDatum.ToString() %> AS 'Current_TVD_ElevationCode', 
    '                                    Midnight_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Midnight_TVD_ElevationCode',
    '                                    'HYDROCARBON FLUORESCENCE' as Fluorescence_Label,
    '                                    'MUDLOGGING EQUIPMENT/PERSONNEL' as Mudloging_Label,
    '                                    'SAMPLE QUALITY' as Sampling_Label,
    '                                    'GAS SUMMARY' as Gas_Label,
    '                                    'LITHOLOGY' as Lithology_Label,
    '                                    'WIRELINE' as Wireline_Label,
    '                                    'FORMATION PRESSURE' as Fm_Pressure_Label,
    '                                    'FORMATION TOPS' as Formation_Tops_Label,
    '                                    'REMARKS' as Remarks_Label,
    '                                    'MWD' as MWD_Label,
    '                                    'CALCIMETRY' as Calcimetry_Label,
    '                                    'SURVEY DATA' as Survey_Label,
    '                                    'WATER BASED MUD DATA' as WaterBasedMudData_Label,
    '                                    'OIL BASED MUD DATA' as OilBasedMudData_Label,
    '                                    'RUN SUMMARY' as RunSummary_Label,
    '                                    'TEMPERATURE SUMMARY' as TemperatureSummary_Label,
    '                                    'LESSON LEARNED' as LessonLearned_Label,
    '                                    * ,
    '                                    DATEADD(d,1,Report_Date) as Date_After 
    '                                FROM 
    '                                    Morning_Report_Table 
    '                                WHERE 
    '                                    <%= createSQLFilter("MRAuto") %> 
    '                                ORDER BY 
    '                                    Report_Number
    '                               </temp>.Value

    '        'load morning report data
    '        Dim morningRptTable = Me.Repository.GetDataTable(morningReportSql)

    '        'Generate custom properties with keys if required
    '        '

    '        PropertyList.Add(GenerateCustomStringProperty("Fluorescence_Label", "Fluorescence Label", morningRptTable))
    '        SetLookupKey("Fluorescence_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Mudloging_Label", "Mudloging Label", morningRptTable))
    '        SetLookupKey("Mudloging_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Sampling_Label", "Sampling Label", morningRptTable))
    '        SetLookupKey("Sampling_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Gas_Label", "Gas Label", morningRptTable))
    '        SetLookupKey("Gas_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Lithology_Label", "Lithology Label", morningRptTable))
    '        SetLookupKey("Lithology_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Wireline_Label", "Wireline Label", morningRptTable))
    '        SetLookupKey("Wireline_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Fm_Pressure_Label", "Fm Pressure Label", morningRptTable))
    '        SetLookupKey("Fm_Pressure_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Formation_Tops_Label", "Formation Tops Label", morningRptTable))
    '        SetLookupKey("Formation_Tops_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Remarks_Label", "Remarks Label", morningRptTable))
    '        SetLookupKey("Remarks_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("MWD_Label", "MWD Label", morningRptTable))
    '        SetLookupKey("MWD_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Calcimetry_Label", "Calcimetry Label", morningRptTable))
    '        SetLookupKey("Calcimetry_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("Survey_Label", "Survey Label", morningRptTable))
    '        SetLookupKey("Survey_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("WaterBasedMudData_Label", "Water Based Mud Data Label", morningRptTable))
    '        SetLookupKey("WaterBasedMudData_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("OilBasedMudData_Label", "Oil Based Mud Data Label", morningRptTable))
    '        SetLookupKey("OilBasedMudDate_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("RunSummary_Label", "Run Summary Label", morningRptTable))
    '        SetLookupKey("RunSummary_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("TemperatureSummary_Label", "Temperature Summary Label", morningRptTable))
    '        SetLookupKey("TemperatureSummary_Label")
    '        PropertyList.Add(GenerateCustomStringProperty("LessonLearned_Label", "Lesson Learned Label", morningRptTable))
    '        SetLookupKey("LessonLearned_Label")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Midnight_Depth", "Midnight Depth", morningRptTable))
    '        SetLookupKey("Midnight_Depth")
    '        SetReportFormat("Midnight_Depth", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Six_am_Depth", "6am Depth", morningRptTable))
    '        SetLookupKey("Six_am_Depth")
    '        SetReportFormat("Six_am_Depth", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Bit_Size", "Bit_Size", morningRptTable))
    '        SetLookupKey("Bit_Size")
    '        SetReportFormat("Bit_Size", "0.0")

    '        Dim sixAMDepthPointer As BaseProperty = GetProperty("Six_am_Depth")
    '        Dim bitNamePropList As New List(Of BaseProperty.ValueObject)
    '        Dim bitTypePropList As New List(Of BaseProperty.ValueObject)
    '        If morningRptTable.Rows.Count > 0 Then
    '            For i As Integer = 0 To morningRptTable.Rows.Count - 1
    '                Dim sd As Double = 0
    '                If Not sixAMDepthPointer.BaseValues(i).ValueIsNull Then
    '                    sd = CDbl(sixAMDepthPointer.BaseValues(i).BaseValue)
    '                End If

    '                Dim bitName As String = String.Empty
    '                Dim bitType As String = String.Empty
    '                getBitInformation(wellDefn, sd, bitName, bitType)

    '                bitNamePropList.Add(New BaseProperty.ValueObject(bitName, False, sixAMDepthPointer.BaseValues(i).BaseKey))
    '                bitTypePropList.Add(New BaseProperty.ValueObject(bitType, False, sixAMDepthPointer.BaseValues(i).BaseKey))
    '            Next

    '            PropertyList.Add(New StringProperty("BitName", "Bit Name", Me, bitNamePropList))
    '            PropertyList.Add(New StringProperty("BitType", "Bit Type", Me, bitTypePropList))
    '        End If

    '        PropertyList.Add(GenerateCustomDoubleProperty("Mud_Weight", "Mud_Weight", morningRptTable))
    '        SetLookupKey("Mud_Weight")
    '        SetReportFormat("Mud_Weight", "0.00")

    '        PropertyList.Add(GenerateCustomStringProperty("Mud_Type", "Mud_Type", morningRptTable))
    '        SetLookupKey("Mud_Type")

    '        PropertyList.Add(GenerateCustomStringProperty("Dxc", "Dxc", morningRptTable))
    '        SetLookupKey("Dxc")


    '        PropertyList.Add(GenerateCustomDoubleProperty("ECD_TD", "ECD_TD", morningRptTable))
    '        SetLookupKey("ECD_TD")
    '        SetReportFormat("ECD_TD", "0.00")

    '        'PropertyList.Add(GenerateCustomDoubleProperty("Chlorides", "Chlorides", morningRptTable))
    '        'SetLookupKey("Chlorides")
    '        'SetReportFormat("Chlorides", "0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Pore_Pressure", "Pore_Pressure", morningRptTable))
    '        SetLookupKey("Pore_Pressure")
    '        SetReportFormat("Pore_Pressure", "0.00")

    '        PropertyList.Add(GenerateCustomDoubleProperty("LastSurveyDepth", "LastSurveyDepth", morningRptTable))
    '        SetLookupKey("LastSurveyDepth")
    '        SetReportFormat("LastSurveyDepth", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("LastSurveyIncLination", "LastSurveyInclination", morningRptTable))
    '        SetLookupKey("LastSurveyIncLination")
    '        SetReportFormat("LastSurveyIncLination", "0.00")

    '        PropertyList.Add(GenerateCustomDoubleProperty("LastSurveyAzimuth", "LastSurveyAzimuth", morningRptTable))
    '        SetLookupKey("LastSurveyAzimuth")
    '        SetReportFormat("LastSurveyAzimuth", "0.00")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Midnight_TVDRT", "Midnight TVDRT", morningRptTable))
    '        SetLookupKey("Midnight_TVDRT")
    '        SetReportFormat("Midnight_TVDRT", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Midnight_TVD_ElevationCode", "Midnight TVD" + elevationCode, morningRptTable))
    '        SetKeyOverride("Midnight_TVD_ElevationCode", BaseTableName + "Midnight_TVDRT")
    '        SetReportFormat("Midnight_TVD_ElevationCode", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Lag_Depth", "Lag Depth", morningRptTable))
    '        SetLookupKey("Lag_Depth")
    '        SetReportFormat("Lag_Depth", "0.0")

    '        'PropertyList.Add(GenerateCustomDoubleProperty("Six_am_Depth", "6am Depth", morningRptTable))
    '        'SetLookupKey("Six_am_Depth")
    '        'SetReportFormat("Six_am_Depth", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Current_TVD", "Current TVD", morningRptTable))
    '        SetLookupKey("Current_TVD")
    '        SetReportFormat("Current_TVD", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Current_TVD_ElevationCode", "Current TVD" + elevationCode, morningRptTable))
    '        SetKeyOverride("Current_TVD_ElevationCode", BaseTableName + "Current_TVD")
    '        SetReportFormat("Current_TVD_ElevationCode", "0.0")

    '        PropertyList.Add(GenerateCustomDateProperty("Report_Date", "Report Date", morningRptTable))
    '        SetLookupKey("Report_Date")
    '        SetReportFormat("Report_Date", "dd MMM yyyy")

    '        PropertyList.Add(GenerateCustomIntegerProperty("Report_Number", "Report Number", morningRptTable))
    '        SetLookupKey("Report_Number")

    '        '--------------------------------------------------------------------------------------------------
    '        'Add YFC 20130617
    '        '--------------------------------------------------------------------------------------------------
    '        PropertyList.Add(GenerateCustomDoubleProperty("solids_pc", "% Solids", morningRptTable))
    '        SetLookupKey("solids_pc")
    '        SetReportFormat("solids_pc", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("HGS_pc_or_ppb", "HGS", morningRptTable))
    '        SetLookupKey("HGS_pc_or_ppb")
    '        SetReportFormat("HGS_pc_or_ppb", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Fluid_Loss", "Fluid Loss", morningRptTable))
    '        SetLookupKey("Fluid_Loss")
    '        SetReportFormat("Fluid_Loss", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Viscosity", "Fluid Viscosity", morningRptTable))
    '        SetLookupKey("Viscosity")
    '        SetReportFormat("Viscosity", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("PV", "Plastic Viscosity", morningRptTable))
    '        SetLookupKey("PV")
    '        SetReportFormat("PV", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("YP", "Yield Point", morningRptTable))
    '        SetLookupKey("YP")
    '        SetReportFormat("YP", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("pH", "pH", morningRptTable))
    '        SetLookupKey("pH")
    '        SetReportFormat("pH", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Chlorides", "Chlorides", morningRptTable))
    '        SetLookupKey("Chlorides")
    '        SetReportFormat("Chlorides", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("KCL_pc", "KCL", morningRptTable))
    '        SetLookupKey("KCL_pc")
    '        SetReportFormat("KCL_pc", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Oil_pc", "Oil", morningRptTable))
    '        SetLookupKey("Oil_pc")
    '        SetReportFormat("Oil_pc", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Water_pc", "Water", morningRptTable))
    '        SetLookupKey("Water_pc")
    '        SetReportFormat("Water_pc", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Electrical_Stability", "Electrical Stability", morningRptTable))
    '        SetLookupKey("Electrical_Stability")
    '        SetReportFormat("Electrical_Stability", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Water_Phase_Sal", "WP Salinity", morningRptTable))
    '        SetLookupKey("Water_Phase_Sal")
    '        SetReportFormat("Water_Phase_Sal", "0.0")

    '        PropertyList.Add(GenerateCustomStringProperty("Ester_Water_Ratio", "Water Ratio", morningRptTable))
    '        SetLookupKey("Ester_Water_Ratio")
    '        'SetReportFormat("Ester_Water_Ratio", "0.0")

    '        'PropertyList.Add(GenerateCustomDoubleProperty("Ester_Water_Ratio", "Water Ratio", morningRptTable))
    '        'SetLookupKey("Ester_Water_Ratio")
    '        'SetReportFormat("Ester_Water_Ratio", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("WP_CaCl2", "CaCl2", morningRptTable))
    '        SetLookupKey("WP_CaCl2")
    '        SetReportFormat("WP_CaCl2", "0.0")

    '        PropertyList.Add(GenerateCustomDoubleProperty("Hot_Mud_Weight", "Hot Mud Weight", morningRptTable))
    '        SetLookupKey("Hot_Mud_Weight")
    '        SetReportFormat("Hot_Mud_Weight", "0.0")
    '        '--------------------------------------------------------------------------------------------------

    '        'som custom properties
    '        Dim lsiPropList As New List(Of BaseProperty.ValueObject)
    '        Dim lsaPropList As New List(Of BaseProperty.ValueObject)
    '        Dim filterPropertyList As New List(Of BaseProperty.ValueObject)
    '        Dim lsi As BaseProperty = GetProperty("LastSurveyInclination")
    '        For Each vo As BaseProperty.ValueObject In lsi.BaseValues
    '            Dim lsiStr As String = String.Empty

    '            If Not vo.ValueIsNull Then
    '                Dim lbl As String = rep.Convertor.GetLabel("Morning_Report_TableLastSurveyIncLination", wellDefn.WellUomType)
    '                Dim lsiDbl As Double = CDbl(vo.BaseValue)

    '                If lbl.Equals(Chr(176)) Then
    '                    lsiStr = String.Format("Incl. {0}{1}", lsiDbl.ToString("0.00"), lbl)
    '                Else
    '                    lsiStr = String.Format("Incl. {0}{1}", lsiDbl.ToString("0.00"), lbl)
    '                End If


    '                lsiPropList.Add(New BaseProperty.ValueObject(lsiStr, False, vo.BaseKey))
    '            Else
    '                lsiPropList.Add(New BaseProperty.ValueObject(lsiStr, True, vo.BaseKey))
    '            End If

    '            For Each i As DatasetParameter In plist
    '                If vo.BaseKey = i.ParameterKey Then
    '                    filterPropertyList.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
    '                    Exit For
    '                End If
    '            Next

    '        Next
    '        PropertyList.Add(New StringProperty("LastSurvey", "LastSurvey", Me, lsiPropList))
    '        SetLookupKey("LastSurvey")
    '        PropertyList.Add(New StringProperty("DGRHeaderFilter", "DGRHeaderFilter", Me, filterPropertyList))

    '        'New feature
    '        'lookup the survey data and report on
    '        'tvdrt

    '        'add in the parameter value
    '        'Find last depth
    '        Dim prevDepthSql = <temp>
    '                            SELECT 
    '                                MRAuto as 'FilterKey',
    '                                Midnight_Depth,
    '                                Six_am_Depth 
    '                            FROM
    '                                Morning_Report_Table
    '                            WHERE 
    '                                HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
    '                            ORDER BY 
    '                                Report_Number
    '                           </temp>.Value

    '        Dim prevDepthTable = Me.Repository.GetDataTable(prevDepthSql)

    '        Dim propList As New List(Of BaseProperty.ValueObject)

    '        If prevDepthTable.Rows.Count > 0 Then
    '            Dim firstRec As Boolean = True
    '            Dim prevDepthValue As Double
    '            Dim prevMidnightDepth As Double
    '            Dim prev6AmDepth As Double
    '            For Each r As DataRow In prevDepthTable.Rows
    '                Dim key As String = String.Empty
    '                If Not prevDepthTable.Columns("FilterKey") Is Nothing Then
    '                    key = r.Item("FilterKey").ToString
    '                End If


    '                If firstRec Then
    '                    firstRec = False
    '                    prevDepthValue = 0
    '                    propList.Add(New BaseProperty.ValueObject(prevDepthValue, False, key))
    '                Else
    '                    If Not b6am Then
    '                        prevDepthValue = prevMidnightDepth
    '                    Else
    '                        prevDepthValue = prev6AmDepth
    '                    End If
    '                    propList.Add(New BaseProperty.ValueObject(prevDepthValue, False, key))
    '                End If



    '                'store prior values
    '                If Not IsDBNull(r.Item(prevDepthTable.Columns("Midnight_Depth"))) Then
    '                    prevMidnightDepth = CDbl(r.Item(prevDepthTable.Columns("Midnight_Depth")))
    '                Else
    '                    prevMidnightDepth = 0
    '                End If
    '                If Not IsDBNull(r.Item(prevDepthTable.Columns("Six_am_Depth"))) Then
    '                    prev6AmDepth = CDbl(r.Item(prevDepthTable.Columns("Six_am_Depth")))
    '                Else
    '                    prev6AmDepth = 0
    '                End If
    '            Next
    '        End If
    '        PropertyList.Add(New DoubleProperty("Last_Depth", "Last Depth", Me, propList))
    '        'SetLookupKey("Last_Depth")
    '        SetKeyOverride("Last_Depth", BaseTableName + "Lag_Depth")

    '        SetReportFormat("Last_Depth", "0.0")


    '        'Get the last Casing


    '        Dim casingSql = <temp>
    '                            SELECT 
    '                                LU_IntegrityCodeTable.Test_Type AS 'Test_Type', 
    '                                Well_Casing_Table.WCAuto, 
    '                                Well_Casing_Table.HoleID, 
    '                                Well_Casing_Table.Seq, 
    '                                Well_Casing_Table.String, 
    '                                Well_Casing_Table.Shoe, 
    '                                Well_Casing_Table.Weight, 
    '                                Well_Casing_Table.Casing_ID, 
    '                                Well_Casing_Table.Casing_OD, 
    '                                Well_Casing_Table.Hole_Size, 
    '                                Well_Casing_Table.Shoe_Depth_TVDRT, 
    '                                Well_Casing_Table.Casing_Grade, 
    '                                Well_Casing_Table.Casing_Thread, 
    '                                Well_Casing_Table.Hole_Depth, 
    '                                Well_Casing_Table.Integrity_Test, 
    '                                Well_Casing_Table.Test_Type_Code, 
    '                                Well_Casing_Table.Test_Depth, 
    '                                Well_Casing_Table.TestDateTime, 
    '                                Well_Casing_Table.CsgSetDateTime, 
    '                                tblSideTrack.WellType 
    '                            FROM 
    '                                Well_Casing_Table 
    '                                INNER JOIN tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID
    '                                LEFT OUTER JOIN LU_IntegrityCodeTable ON Well_Casing_Table.Test_Type_Code = LU_IntegrityCodeTable.Test_Type_Code
    '                            WHERE 
    '                                Well_Casing_Table.HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
    '                            ORDER BY
    '                                Well_Casing_Table.Shoe DESC
    '                        </temp>.Value

    '        Dim casingTable = Me.Repository.GetDataTable(casingSql)

    '        'Loop thru the base properties to create the calculated properties
    '        '
    '        '
    '        Dim mdProp As BaseProperty = GetProperty("Midnight_Depth")
    '        Dim lastCasingPropList As New List(Of BaseProperty.ValueObject)
    '        Dim fitPropList As New List(Of BaseProperty.ValueObject)
    '        Dim fitNewPropList As New List(Of BaseProperty.ValueObject)
    '        Dim fitDepthPropList As New List(Of BaseProperty.ValueObject)

    '        Dim lastCasingLonelyPropList As New List(Of BaseProperty.ValueObject)
    '        Dim lastCasingDepthLonelyPropList As New List(Of BaseProperty.ValueObject)

    '        Dim fitTypePropList As New List(Of BaseProperty.ValueObject)
    '        Dim costPropList As New List(Of BaseProperty.ValueObject)
    '        Dim periodPropList As New List(Of BaseProperty.ValueObject)
    '        Dim spudDatePropList As New List(Of BaseProperty.ValueObject)
    '        Dim daysFromSpudDatePropList As New List(Of BaseProperty.ValueObject)
    '        Dim dateRigOnLocationPropList = New List(Of BaseProperty.ValueObject)
    '        Dim daysOnLocationPropList = New List(Of BaseProperty.ValueObject)
    '        Dim depth24propList As New List(Of BaseProperty.ValueObject)
    '        Dim depth24TVDRTpropList As New List(Of BaseProperty.ValueObject)
    '        Dim progressPropList As New List(Of BaseProperty.ValueObject)
    '        Dim waterDepthPropList As New List(Of BaseProperty.ValueObject)
    '        Dim rigAboveDatumPropList As New List(Of BaseProperty.ValueObject)

    '        Dim depth24TV_elevationCodepropList As New List(Of BaseProperty.ValueObject)

    '        Dim costCodePropList As New List(Of BaseProperty.ValueObject)
    '        Dim afeAmountPropList As New List(Of BaseProperty.ValueObject)
    '        Dim rigNamePropList As New List(Of BaseProperty.ValueObject)
    '        Dim depthTVDList As New List(Of BaseProperty.ValueObject)
    '        Dim oNewPoint As New PDSISCalc.cSurveyPoint



    '        For Each bv As BaseProperty.ValueObject In mdProp.BaseValues
    '            Dim dblMidnightDepth As Double
    '            Dim dtCasingDate As Date

    '            Dim ldateDiff As Integer
    '            If bv.ValueIsNull Then
    '                dblMidnightDepth = 0
    '            Else
    '                dblMidnightDepth = CDbl(bv.BaseValue)
    '            End If

    '            Dim reportDate As BaseProperty = GetProperty("Report_Date")
    '            Dim dtReportDate As DateTime = CDate(reportDate.GetValue(bv.BaseKey))

    '            Dim filter As String = "Shoe <= " + dblMidnightDepth.ToString
    '            Dim sort As String = "Shoe DESC"

    '            Dim caseingRow As DataRow = Nothing
    '            For Each r As DataRow In casingTable.Select(filter, sort)
    '                If Not IsDBNull(r.Item("CsgSetDateTime")) Then
    '                    dtCasingDate = CDate(r.Item("CsgSetDateTime"))
    '                    ldateDiff = CInt(DateDiff("h", dtCasingDate, dtReportDate.AddDays(1)))
    '                    If ldateDiff < 0 Then
    '                    Else
    '                        caseingRow = r
    '                        Exit For
    '                    End If

    '                End If
    '            Next

    '            'do the rest
    '            Dim sFITTestType As String = String.Empty
    '            Dim sLastCasing As String = "N/A"
    '            Dim sFIT As String = "N/A"
    '            Dim sFITNew As Decimal
    '            Dim sFITDepth As Decimal
    '            Dim sLastCasingLonely As String = String.Empty
    '            Dim sLastCasingDepthLonely As Double

    '            If Not caseingRow Is Nothing Then

    '                If Not IsDBNull(caseingRow.Item("Integrity_Test")) Then
    '                    sFITNew = CDec(caseingRow.Item("Integrity_Test"))
    '                End If

    '                If Not IsDBNull(caseingRow.Item("Test_Depth")) Then
    '                    sFITDepth = CDec(caseingRow.Item("Test_Depth"))
    '                End If


    '                'If Not IsDBNull(caseingRow.Item("Test_Type_Code")) Then
    '                '    sFITTestType = CStr(caseingRow.Item("Test_Type"))
    '                'End If
    '                'sLastCasing = CStr(caseingRow.Item("string")) & " @ "
    '                'Dim lbl As String = rep.Convertor.GetLabel("Well_Casing_TableShoe", wellDefn.WellUomType)
    '                'Dim newVal As Double = 0
    '                'If Not IsDBNull(caseingRow.Item("shoe")) Then
    '                '    rep.Convertor.GetValue("Well_Casing_TableShoe", CDbl(caseingRow.Item("shoe")), wellDefn.WellUomType, newVal)
    '                '    sLastCasing = sLastCasing & String.Format("{0} {1} MDRT", newVal.ToString("0.0"), lbl)
    '                'Else
    '                '    sLastCasing = sLastCasing & String.Format("{0} {1} MDRT", newVal.ToString("0.0"), lbl)
    '                'End If

    '                'Dim dblFITVal As Double = 0
    '                'If Not IsDBNull(caseingRow.Item("Integrity_Test")) Then
    '                '    rep.Convertor.GetValue("Well_Casing_TableIntegrity_Test", CDbl(caseingRow.Item("Integrity_Test")), wellDefn.WellUomType, dblFITVal)
    '                'End If
    '                'lbl = rep.Convertor.GetLabel("Well_Casing_TableIntegrity_Test", wellDefn.WellUomType)
    '                'sFIT = String.Format("{0} {1} EMW @ ", dblFITVal.ToString("0.00"), lbl)

    '                If Not IsDBNull(caseingRow.Item("Test_Type_Code")) Then
    '                    sFITTestType = CStr(caseingRow.Item("Test_Type"))
    '                End If
    '                sLastCasing = CStr(caseingRow.Item("string")) & " @ "

    '                sLastCasingLonely = CStr(caseingRow.Item("string"))
    '                sLastCasingDepthLonely = CDbl(caseingRow.Item("shoe"))

    '                Dim lbl As String = rep.Convertor.GetLabel("Well_Casing_TableShoe", wellDefn.WellUomType)
    '                Dim newVal As Double = 0
    '                If Not IsDBNull(caseingRow.Item("shoe")) Then
    '                    rep.Convertor.GetValue("Well_Casing_TableShoe", CDbl(caseingRow.Item("shoe")), wellDefn.WellUomType, newVal)
    '                    sLastCasing = sLastCasing & String.Format("{0}{1} MDRT", newVal.ToString("0"), lbl)
    '                Else
    '                    sLastCasing = sLastCasing & String.Format("{0}{1} MDRT", newVal.ToString("0"), lbl)
    '                End If

    '                Dim dblFITVal As Double = 0
    '                If Not IsDBNull(caseingRow.Item("Integrity_Test")) Then
    '                    rep.Convertor.GetValue("Well_Casing_TableIntegrity_Test", CDbl(caseingRow.Item("Integrity_Test")), wellDefn.WellUomType, dblFITVal)
    '                End If
    '                lbl = rep.Convertor.GetLabel("Well_Casing_TableIntegrity_Test", wellDefn.WellUomType)
    '                sFIT = String.Format("{0}{1} EMW @ ", dblFITVal.ToString("0.00"), lbl)

    '                Dim dbltDepth As Double = 0
    '                If Not IsDBNull(caseingRow.Item("Test_Depth")) Then
    '                    rep.Convertor.GetValue("Well_Casing_TableTest_Depth", CDbl(caseingRow.Item("Test_Depth")), wellDefn.WellUomType, dbltDepth)
    '                    sFIT = sFIT & dbltDepth.ToString("###0.0 ")
    '                Else
    '                    sFIT = sFIT & Format(dbltDepth, "0.0 ")
    '                End If
    '                lbl = rep.Convertor.GetLabel("Well_Casing_TableTest_Depth", wellDefn.WellUomType)
    '                sFIT = sFIT & lbl & " MDRT"

    '            End If

    '            If String.IsNullOrEmpty(sFITTestType) Then
    '                sFITTestType = "Integrity Test"
    '            End If


    '            'Cost to date
    '            Dim dCostToDate As Double
    '            If dtReportDate <> DateTime.MinValue Then
    '                Dim costSql = <temp>
    '                                SELECT 
    '                                    SUM(Daily_Cost) AS Cost
    '                                FROM 
    '                                    tblSidetrack,
    '                                    Morning_Report_Table 
    '                                WHERE 
    '                                    Morning_Report_Table.HoleID = tblSidetrack.HoleID AND 
    '                                    tblSidetrack.HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> AND 
    '                                    Report_Date &lt;= <%= dtReportDate.ToString("dd-Mmm-yyyy") %>
    '                              </temp>.Value

    '                Dim costTable = Me.Repository.GetDataTable(costSql)

    '                'If Not costTable.
    '                If Not IsDBNull(costTable.Rows(0).Item("Cost")) Then
    '                    dCostToDate = CDbl(costTable.Rows(0).Item("Cost"))

    '                End If
    '            End If

    '            'add the property values
    '            lastCasingPropList.Add(New BaseProperty.ValueObject(sLastCasing, False, bv.BaseKey))

    '            lastCasingLonelyPropList.Add(New BaseProperty.ValueObject(sLastCasingLonely, False, bv.BaseKey))
    '            lastCasingDepthLonelyPropList.Add(New BaseProperty.ValueObject(sLastCasingDepthLonely, False, bv.BaseKey))

    '            fitPropList.Add(New BaseProperty.ValueObject(sFIT, False, bv.BaseKey))
    '            fitTypePropList.Add(New BaseProperty.ValueObject(sFITTestType, False, bv.BaseKey))
    '            costPropList.Add(New BaseProperty.ValueObject(dCostToDate, False, bv.BaseKey))
    '            fitNewPropList.Add(New BaseProperty.ValueObject(sFITNew, False, bv.BaseKey))
    '            fitDepthPropList.Add(New BaseProperty.ValueObject(sFITDepth, False, bv.BaseKey))

    '            If Not oNewPoint Is Nothing Then
    '                depthTVDList.Add(New BaseProperty.ValueObject(oNewPoint.TrueVerticalDepth, False, bv.BaseKey))
    '            Else
    '                depthTVDList.Add(New BaseProperty.ValueObject(DBNull.Value, True, bv.BaseKey))
    '            End If

    '            Dim periodStr As String = String.Empty
    '            If Not b6am Then
    '                periodStr = "00:00 - 24:00 Hours"
    '            Else
    '                periodStr = "06:00 - 06:00 Hours"
    '            End If
    '            periodPropList.Add(New BaseProperty.ValueObject(periodStr, False, bv.BaseKey))

    '            'set the well dates
    '            If spudDate.HasValue Then
    '                Dim spudDateValue = spudDate.Value
    '                spudDatePropList.Add(New BaseProperty.ValueObject(spudDateValue, False, bv.BaseKey))

    '                Dim daysFromSpud = (dtReportDate + DgrHeader.TwentyFourHours - spudDateValue).TotalDays
    '                daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(daysFromSpud, False, bv.BaseKey))
    '            Else
    '                spudDatePropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
    '                daysFromSpudDatePropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))
    '            End If

    '            If dateRigOnLocation.HasValue Then
    '                Dim dateRigOnLocationValue = dateRigOnLocation.Value
    '                dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(dateRigOnLocationValue, False, bv.BaseKey))

    '                Dim daysOnLocation = (dtReportDate + DgrHeader.TwentyFourHours - dateRigOnLocationValue).TotalDays
    '                daysOnLocationPropList.Add(New BaseProperty.ValueObject(daysOnLocation, False, bv.BaseKey))
    '            Else
    '                dateRigOnLocationPropList.Add(New BaseProperty.ValueObject(CDate(Nothing), True, bv.BaseKey))
    '                daysOnLocationPropList.Add(New BaseProperty.ValueObject(CDbl(Nothing), True, bv.BaseKey))
    '            End If

    '            'depth @ 24
    '            Dim depthat24h As String
    '            If Not b6am Then
    '                depthat24h = String.Format("{0} {1} MDRT", dblMidnightDepth.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_Depth", wellDefn.WellUomType))
    '            Else
    '                Dim sixamDepth As BaseProperty = GetProperty("Six_am_Depth")
    '                Dim sixamDepthDbl As Double = CDbl(sixamDepth.GetValue(bv.BaseKey))
    '                depthat24h = String.Format("{0} {1} MDRT", sixamDepthDbl.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableSix_am_Depth", wellDefn.WellUomType))
    '            End If
    '            depth24propList.Add(New BaseProperty.ValueObject(depthat24h, False, bv.BaseKey))

    '            'depth @ TVDRT
    '            Dim depthatTVDRT As String
    '            Dim depthatTV_elevationCode As String
    '            Dim depthatTV_elevationCodeValue As Double

    '            If Not b6am Then
    '                Dim Midnight_TVDRTprop As BaseProperty = GetProperty("Midnight_TVDRT")
    '                Dim Midnight_TVDRTdbl As Double = CDbl(Midnight_TVDRTprop.GetValue(bv.BaseKey))
    '                depthatTVDRT = String.Format("{0} {1} TVDRT", Midnight_TVDRTdbl.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_TVDRT", wellDefn.WellUomType))

    '                Dim realrt As Double
    '                rep.Convertor.GetValue("Well_TableRig_RT_above_Datum", rigRtAboveDatum, wellDefn.WellUomType, realrt)


    '                depthatTV_elevationCodeValue = Midnight_TVDRTdbl - realrt
    '                depthatTV_elevationCode = String.Format("{0} {1} TVD{2}", depthatTV_elevationCodeValue.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_TVDRT", wellDefn.WellUomType), elevationCode)

    '            Else
    '                Dim Current_TVDprop As BaseProperty = GetProperty("Current_TVD")
    '                Dim Current_TVDdbl As Double = CDbl(Current_TVDprop.GetValue(bv.BaseKey))
    '                depthatTVDRT = String.Format("{0} {1} TVDRT", Current_TVDdbl.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableCurrent_TVD", wellDefn.WellUomType))

    '                Dim realrt As Double
    '                rep.Convertor.GetValue("Well_TableRig_RT_above_Datum", realrt, wellDefn.WellUomType, realrt)

    '                depthatTV_elevationCodeValue = Current_TVDdbl - rigRtAboveDatum
    '                depthatTV_elevationCode = String.Format("{0} {1} TVD{2}", depthatTV_elevationCodeValue.ToString("0.0"), rep.Convertor.GetLabel("Morning_Report_TableMidnight_TVDRT", wellDefn.WellUomType), elevationCode)
    '            End If

    '            depth24TVDRTpropList.Add(New BaseProperty.ValueObject(depthatTVDRT, False, bv.BaseKey))
    '            depth24TV_elevationCodepropList.Add(New BaseProperty.ValueObject(depthatTV_elevationCode, False, bv.BaseKey))


    '            'Progress
    '            Dim progressStr As Double
    '            Dim lastDepthProp As BaseProperty = GetProperty("Last_Depth")
    '            Dim dblLastDepth As Double = CDbl(lastDepthProp.GetValue(bv.BaseKey))
    '            If Not b6am Then

    '                progressStr = dblMidnightDepth - dblLastDepth
    '            Else
    '                Dim sixamDepth As BaseProperty = GetProperty("Six_am_Depth")
    '                Dim sixamDepthDbl As Double = CDbl(sixamDepth.GetValue(bv.BaseKey))
    '                progressStr = sixamDepthDbl - dblLastDepth
    '            End If
    '            progressPropList.Add(New BaseProperty.ValueObject(progressStr, False, bv.BaseKey))


    '            'waterDepth
    '            waterDepthPropList.Add(New BaseProperty.ValueObject(waterDepth, False, bv.BaseKey))
    '            rigAboveDatumPropList.Add(New BaseProperty.ValueObject(rigRtAboveDatum, False, bv.BaseKey))
    '            costCodePropList.Add(New BaseProperty.ValueObject(costCode, False, bv.BaseKey))
    '            afeAmountPropList.Add(New BaseProperty.ValueObject(afeAmount, False, bv.BaseKey))
    '            rigNamePropList.Add(New BaseProperty.ValueObject(rigName, False, bv.BaseKey))




    '        Next

    '        Dim ls_depth As BaseProperty = GetProperty("LastSurveyDepth")
    '        Dim ls_TVDRTPropList As New List(Of BaseProperty.ValueObject)
    '        Dim ls_TVDElevationCodePropList As New List(Of BaseProperty.ValueObject)
    '        Dim ls_Local_XPropList As New List(Of BaseProperty.ValueObject)
    '        Dim ls_Local_YPropList As New List(Of BaseProperty.ValueObject)
    '        Dim ls_DLSPropList As New List(Of BaseProperty.ValueObject)
    '        Dim ls_Vert_SectionPropList As New List(Of BaseProperty.ValueObject)

    '        If Not ls_depth Is Nothing Then
    '            For Each bv As BaseProperty.ValueObject In ls_depth.BaseValues
    '                Dim last_survey_depth As Double = CDbl(bv.BaseValue)


    '                Dim ls_TVDRT As Double
    '                Dim ls_TVDElevationCode As Double
    '                Dim ls_Local_X As Double
    '                Dim ls_Local_Y As Double
    '                Dim ls_DLS As Double
    '                Dim ls_Vert_Section As Double
    '                getSurveyInformation(last_survey_depth, ls_TVDRT, ls_TVDElevationCode, ls_Local_X, ls_Local_Y, ls_DLS, ls_Vert_Section)

    '                ls_TVDRTPropList.Add(New BaseProperty.ValueObject(ls_TVDRT, False, bv.BaseKey))
    '                ls_TVDElevationCodePropList.Add(New BaseProperty.ValueObject(ls_TVDElevationCode, False, bv.BaseKey))
    '                ls_Local_XPropList.Add(New BaseProperty.ValueObject(ls_Local_X, False, bv.BaseKey))
    '                ls_Local_YPropList.Add(New BaseProperty.ValueObject(ls_Local_Y, False, bv.BaseKey))
    '                ls_DLSPropList.Add(New BaseProperty.ValueObject(ls_DLS, False, bv.BaseKey))
    '                ls_Vert_SectionPropList.Add(New BaseProperty.ValueObject(ls_Vert_Section, False, bv.BaseKey))



    '            Next
    '            PropertyList.Add(New DoubleProperty("TVDRT", "Last Survey TVDRT", Me, ls_TVDRTPropList))
    '            PropertyList.Add(New DoubleProperty("TVD_elevationCode", "Last Survey TVD" & wellDefn.ElevationCode, Me, ls_TVDElevationCodePropList))
    '            PropertyList.Add(New DoubleProperty("Local_X", "Last Survey +N/S-", Me, ls_Local_XPropList))
    '            PropertyList.Add(New DoubleProperty("Local_Y", "Last Survey -E/W-", Me, ls_Local_YPropList))
    '            PropertyList.Add(New DoubleProperty("DLS", "Last Survey Dogleg", Me, ls_DLSPropList))
    '            PropertyList.Add(New DoubleProperty("Vert_Section", "Last Survey VertSerc", Me, ls_Vert_SectionPropList))



    '        End If


    '        SetKeyOverride("TVD_elevationCode", "Dir_Survey_Station" + "TVDSS")
    '        SetReportFormat("TVD_elevationCode", "0.0")
    '        SetKeyOverride("TVDRT", "Dir_Survey_Station" + "TVDRT")
    '        SetReportFormat("TVDRT", "0.0")
    '        SetKeyOverride("Local_X", "Dir_Survey_Station" + "Local_X")
    '        SetReportFormat("Local_X", "0.0")
    '        SetKeyOverride("Local_Y", "Dir_Survey_Station" + "Local_Y")
    '        SetReportFormat("Local_Y", "0.0")
    '        SetKeyOverride("DLS", "Dir_Survey_Station" + "DLS")
    '        SetReportFormat("DLS", "0.0")
    '        SetKeyOverride("Vert_Section", "Dir_Survey_Station" + "Vert_Section")
    '        SetReportFormat("Vert_Section", "0.0")



    '        'now create the props
    '        PropertyList.Add(New StringProperty("Last_Casing", "Last Casing", Me, lastCasingPropList))
    '        SetLookupKey("Last_Casing")

    '        PropertyList.Add(New StringProperty("Casing", "Casing", Me, lastCasingLonelyPropList))
    '        SetLookupKey("Casing")

    '        PropertyList.Add(New DoubleProperty("Casing_Depth", "Casing Depth", Me, lastCasingDepthLonelyPropList))
    '        SetLookupKeyFull("Casing_Depth", "Well_Casing_Table")
    '        SetReportFormat("Casing_Depth", "0.0")


    '        PropertyList.Add(New StringProperty("FitSummary", "FIT Summary", Me, fitPropList))
    '        SetLookupKey("FitSummary")

    '        PropertyList.Add(New DoubleProperty("Fit", "FIT", Me, fitNewPropList))
    '        SetKeyOverride("Fit", "Well_Casing_TableIntegrity_Test")


    '        PropertyList.Add(New DoubleProperty("FitDepth", "FIT Depth", Me, fitDepthPropList))
    '        SetKeyOverride("FitDepth", "Well_Casing_TableTest_Depth")
    '        SetReportFormat("FitDepth", "0.0")

    '        PropertyList.Add(New DoubleProperty("FitDepthTVD", "FIT Depth TVD", Me, depthTVDList))
    '        SetKeyOverride("FitDepthTVD", "Well_Casing_TableTest_Depth")
    '        SetReportFormat("FitDepthTVD", "0.0")

    '        PropertyList.Add(New StringProperty("FitType", "FIT Type", Me, fitTypePropList))
    '        SetLookupKey("FitType")

    '        PropertyList.Add(New StringProperty("DailyCost", "Daily Cost", Me, costPropList))
    '        SetLookupKey("DailyCost")
    '        SetReportFormat("DailyCost", "C")

    '        PropertyList.Add(New StringProperty("ReportPeriod", "Report Period", Me, periodPropList))
    '        SetLookupKey("ReportPeriod")

    '        PropertyList.Add(New DateTimeProperty("SpudDate", "Spud Date", Me, spudDatePropList))
    '        SetLookupKey("SpudDate")
    '        SetReportFormat("SpudDate", "dd-MMM-yyyy HH:mm")

    '        Me.PropertyList.Add(New DoubleProperty("DaysFromSpudDate", "Days From Spud", Me, daysFromSpudDatePropList))
    '        Me.SetLookupKey("DaysFromSpudDate")
    '        Me.SetReportFormat("DaysFromSpudDate", "0.00")

    '        Me.PropertyList.Add(New DateTimeProperty("Date_on_Location", "Date Rig on Location", Me, dateRigOnLocationPropList))
    '        Me.SetLookupKey("Date_on_Location")
    '        Me.SetReportFormat("Date_on_Location", "dd-MMM-yyyy HH:mm")

    '        Me.PropertyList.Add(New DoubleProperty("DaysOnLocation", "Days on Location", Me, daysOnLocationPropList))
    '        Me.SetLookupKey("DaysOnLocation")
    '        Me.SetReportFormat("DaysOnLocation", "0.00")

    '        PropertyList.Add(New StringProperty("Depth24HrMDRT", "Depth @ 24 Hrs MDRT", Me, depth24propList))
    '        SetLookupKey("Depth24HrMDRT")

    '        PropertyList.Add(New StringProperty("Depth24HrTVDRT", "Depth @ 24 Hrs TVDRT", Me, depth24TVDRTpropList))
    '        SetLookupKey("Depth24HrTVDRT")

    '        PropertyList.Add(New DoubleProperty("Progress", "Progress", Me, progressPropList))
    '        SetKeyOverride("Progress", BaseTableName + "Lag_Depth")
    '        SetReportFormat("Progress", "0.0")

    '        PropertyList.Add(New DoubleProperty("Water_Depth", "Water Depth", Me, waterDepthPropList))
    '        SetLookupKeyFull("Water_Depth", "Well_Table")
    '        SetReportFormat("Water_Depth", "0.0")

    '        PropertyList.Add(New DoubleProperty("Rig_RT_above_Datum", "RT", Me, rigAboveDatumPropList))
    '        SetLookupKeyFull("Rig_RT_above_Datum", "Well_Table")
    '        SetReportFormat("Rig_RT_above_Datum", "0.0")

    '        PropertyList.Add(New StringProperty("Cost_Code", "AFE Code", Me, costCodePropList))
    '        SetLookupKeyFull("Cost_Code", "Well_Table")

    '        PropertyList.Add(New DoubleProperty("AFE_Amount", "AFE Amount", Me, afeAmountPropList))
    '        SetLookupKeyFull("AFE_Amount", "Well_Table")
    '        SetReportFormat("AFE_Amount", "C")

    '        PropertyList.Add(New StringProperty("Rig_Name", "Rig", Me, rigNamePropList))
    '        SetLookupKeyFull("Rig_Name", "Well_Table")


    '        'PropertyList.Add(New DoubleProperty("Depth@24Hrs_TVDSS", "Depth@24Hrs_TVDSS", Me, depth24TV_elevationCodepropList))
    '        'SetKeyOverride("Depth@24Hrs_TVDSS", "Well_TableWaterDepth")
    '        'SetReportFormat("Depth@24Hrs_TVDSS", "0.0")

    '        PropertyList.Add(New StringProperty("Depth24HrTVD_elevationCode", "Depth @ 24 Hrs TVD" + elevationCode, Me, depth24TV_elevationCodepropList))
    '        SetLookupKey("Depth24HrTVD_elevationCode")


    '        'store the parent class name in the property
    '        For Each bp As BaseProperty In PropertyList
    '            Select Case bp.DisplayName
    '                Case "Bit_Size"
    '                    bp.DisplayName = "Bit Size"
    '                Case "Mud_Weight"
    '                    bp.DisplayName = "Mud Weight"

    '                Case "Mud_Type"
    '                    bp.DisplayName = "Mud Type"

    '                Case "Dxc"
    '                    bp.DisplayName = "Dxc Trend"

    '                Case "ECD_TD"
    '                    bp.DisplayName = "ECD at TD"
    '                Case "Pore_Pressure"
    '                    bp.DisplayName = "Pore Pressure"
    '                Case "LastSurveyDepth"
    '                    bp.DisplayName = "Last Survey Depth"
    '                Case "LastSurveyInclination"
    '                    bp.DisplayName = "Last Survey Inclination"
    '                Case "LastSurveyAzimuth"
    '                    bp.DisplayName = "Last Survey Azimuth"

    '            End Select

    '            bp.ParentName = InternalName
    '        Next

    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try
    'End Sub


    'Private Sub getSurveyInformation(ByVal surveyDepth As Double, ByRef ls_TVDRT As Double, ByRef ls_TVDElevationCode As Double, ByRef ls_Local_X As Double, ByRef ls_Local_Y As Double, ByRef ls_DLS As Double, ByRef ls_Vert_Section As Double)
    '    If Not _surveySummaryCache Is Nothing Then
    '        Dim recCount As Integer = _surveySummaryCache.PropertyList(0).BaseValues.Count
    '        Dim matchId As Integer = 0
    '        Dim found As Boolean = False
    '        For i As Integer = 0 To recCount - 1

    '            Dim depthIn As Double = CDbl(_surveySummaryCache.GetProperty("Survey_Depth").BaseValues(i).BaseValue)

    '            If depthIn = surveyDepth Then
    '                found = True
    '            End If
    '            If found Then
    '                matchId = i
    '                Exit For
    '            End If
    '        Next

    '        If found Then
    '            ls_TVDRT = CDbl(_surveySummaryCache.GetProperty("TVDRT").BaseValues(matchId).BaseValue)
    '            ls_TVDElevationCode = CDbl(_surveySummaryCache.GetProperty("TVD_elevationCode").BaseValues(matchId).BaseValue)
    '            ls_Local_X = CDbl(_surveySummaryCache.GetProperty("Local_X").BaseValues(matchId).BaseValue)
    '            ls_Local_Y = CDbl(_surveySummaryCache.GetProperty("Local_Y").BaseValues(matchId).BaseValue)
    '            ls_DLS = CDbl(_surveySummaryCache.GetProperty("DLS").BaseValues(matchId).BaseValue)
    '            ls_Vert_Section = CDbl(_surveySummaryCache.GetProperty("Vert_Section").BaseValues(matchId).BaseValue)
    '        End If

    '    End If


    'End Sub

    'Public Overrides ReadOnly Property Lable() As String
    '    Get
    '        Return "DGR Header"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property InternalName() As String
    '    Get
    '        Return "DGRHeader"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property BaseTableName() As String
    '    Get
    '        Return "Morning_Report_Table"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Category() As String
    '    Get
    '        Return "Daily Geological Report"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Description() As String
    '    Get
    '        Return "Contains the daily geological report header for a well"
    '    End Get
    'End Property
End Class
