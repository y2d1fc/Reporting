Imports System.Data.SqlClient

Public Class WirelinePressureData
    Inherits BaseClass

    

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim rt As Double = wellDefn.RigRtAboveDatum

            'InitialFormationEMW,
            'RepeatFormationEMW1,
            'RepeatFormationEMW2,

            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                SELECT 
                    R.WRAuto AS 'FilterKey', 
                    Wireline_Header_Table.Suite,
                    R.Run_number, 
                    Pretest_Number,
                    Pretest_Depth_MD,
                    Pretest_Depth_TVDSS, 
                    Pretest_Depth_TVDSS - <%= rt.ToString %> AS 'Pretest_Depth_TVD_elevationCode',
                    Formation_Name,
                    AnnualPressureBefore,
                    FSIP_psia,
                    Mobility,
                    Pretest_Result, 
                    TestType,
                    SixSecSlope,
                    PumpStatus,
                    CirculationRate,
                    QualityBitBestTest,
                    WellDeviation,
                    ProbeOrientation,
                    Time_Fill_up,
                    FinalTemperature,
                    WPD.Comments,
                    Mini_pretest_Number,
                    Hydrostatic_before_psia,
                    Draw_Down_Volume,
                    IFP_psia,
                    Gauge_Temperature,
                    Hydrostatic_After_psia,
                    CASE Sample_Taken 
                    WHEN 1 THEN 'Yes' 
                    ELSE '' 
                    END AS 'Sample_Taken', 
                    Gas_Point,
                    Oil_Point,
                    Water_Point,
                    Outlier_Point,
                    Programmed_Number,
                    Programmed_Depth_MD,
                    Programmed_depth_TVDSS,
                    Programmed_depth_TVDSS - <%= rt.ToString %> AS 'Programmed_TVD_elevationCode',
                    Set_Time,
                    Hydrostatic_Before_psig,
                    Start_DD_Time,
                    FFP_psia,
                    ISIP_psia,
                    Start_Shut_in_Time,
                    End_Shut_in_Time,
                    Hydrostatic_After_psig,
                    Gas_Series,
                    Gas_Series_Name,
                    Oil_Series,
                    Oil_Series_Name,
                    Water_Series,
                    Water_Series_Name,
                    Outlier_Series,
                    Outlier_Series_Name,
                    Start_Pumpout_Time,
                    End_Pumpout_Time,
                    Minimum_Pressure_psia,
                    Volume_Pumped,
                    Resistivity_Initial,
                    Resistivity_End,
                    Variable_Throttle,
                    Throttle_setting,
                    Open_To_Chamber_Time,
                    Seal_Chamber_Time,
                    oil_gradient,
                    oil_gradient_series,
                    gas_gradient,
                    gas_gradient_series,
                    water_gradient,
                    water_gradient_series,
                    hydro_gradient,
                    Pretest_Result,
                    OFA_Colour,
                    OFA_Fluid_Type,
                    Zones,
                    PretestRate1,
                    PretestVol1,
                    PretestDuration1,
                    PretestRate2,
                    PretestVol2,
                    PretestDuration2,
                    TestTypeRemark,
                    AnnualPressureAfter,
                    InitialDrawDownPressure,
                    RepeatDrawDownPressure1,
                    RepeatDrawDownPressure2,
                    TotalTestTime,
                    TimeSinceDrilled,
                    MudWeight,
                    NumberBestTest,
                    ResultRemark,
                    RepeateFormationPressure1,
                    RepeateFormationPressure2
                FROM 
                    Wireline_Pressure_Data_Table AS WPD 
                    INNER JOIN Wireline_Run_Table AS R ON WPD.WRAuto = R.WRAuto
                    INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto
                    INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                    LEFT JOIN Well_Formation_Tops_Table WFTT ON WPD.FTAuto = WFTT.FTAuto
                    LEFT JOIN LU_Formations LF ON WFTT.FormationID = LF.FormationID
                WHERE 
                    <%= Me.createSQLFilter("R.WRAuto") %> AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>  
                ORDER BY 
                    WPD.Pretest_Number
              </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Dim pretestDepth As BaseProperty = GetProperty("Pretest_Depth_TVDSS")
            Dim EMWFSIPList As New List(Of BaseProperty.ValueObject)
            Dim EMWHAList As New List(Of BaseProperty.ValueObject)
            Dim EMWHAUnitsList As New List(Of BaseProperty.ValueObject)
            Dim EMWHBList As New List(Of BaseProperty.ValueObject)
            Dim EMWHBUnitsList As New List(Of BaseProperty.ValueObject)
            Dim EMWInitialFormationList As New List(Of BaseProperty.ValueObject)
            Dim EMWFormation1List As New List(Of BaseProperty.ValueObject)
            Dim EMWFormation2List As New List(Of BaseProperty.ValueObject)


            rep.PropertyCalcEMW(dt, rt, pretestDepth, EMWFSIPList, EMWHAList, EMWHAUnitsList, EMWHBList, EMWHBUnitsList, EMWInitialFormationList, EMWFormation1List, EMWFormation2List, Me, PropertyList)

            'If dt.Rows.Count > 0 Then
            '    For Each vo As BaseProperty.ValueObject In pretestDepth.BaseValues
            '        If Not vo.BaseValue Is Nothing Then
            '            dblResult = Nothing
            '            If Not IsDBNull(dt.Rows(i)("FSIP_psia")) Then
            '                dblResult = rep.GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("FSIP_psia")))
            '            End If
            '            EMWFSIPList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

            '            dblResult = Nothing
            '            If Not IsDBNull(dt.Rows(i)("Hydrostatic_After_psia")) Then
            '                dblResult = rep.GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_After_psia")))
            '            End If
            '            EMWHAList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

            '            dblResult = Nothing
            '            If Not IsDBNull(dt.Rows(i)("Hydrostatic_After_psig")) Then
            '                dblResult = rep.GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_After_psig")))
            '            End If
            '            EMWHAUnitsList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

            '            dblResult = Nothing
            '            If Not IsDBNull(dt.Rows(i)("Hydrostatic_before_psia")) Then
            '                dblResult = rep.GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_before_psia")))
            '            End If
            '            EMWHBList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

            '            dblResult = Nothing
            '            If Not IsDBNull(dt.Rows(i)("Hydrostatic_Before_psig")) Then
            '                dblResult = rep.GetCalcEMW(CDbl(dt.Rows(i)("Pretest_Depth_TVDSS")), rt, CDbl(dt.Rows(i)("Hydrostatic_Before_psig")))
            '            End If
            '            EMWHBUnitsList.Add(New BaseProperty.ValueObject(dblResult, False, vo.BaseKey))

            '            i += 1
            '        End If
            '    Next

            'PropertyList.Add(New DoubleProperty("EMWFSIP", "EMW FSIP", Me, EMWFSIPList))
            'SetKeyOverride("EMWFSIP", "MUD_DATAMudWeight")

            '    PropertyList.Add(New DoubleProperty("EMWHA", "EMW HA", Me, EMWHAList))
            '    SetKeyOverride("EMWHA", "MUD_DATAMudWeight")

            '    PropertyList.Add(New DoubleProperty("EMWHAUnits", "EMW HA Units", Me, EMWHAUnitsList))
            '    SetKeyOverride("EMWHAUnits", "MUD_DATAMudWeight")

            '    PropertyList.Add(New DoubleProperty("EMWHB", "EMW HB", Me, EMWHBList))
            '    SetKeyOverride("EMWHB", "MUD_DATAMudWeight")

            '    PropertyList.Add(New DoubleProperty("EMWHBUnits", "EMW HB Units", Me, EMWHBUnitsList))
            '    SetKeyOverride("EMWHBUnits", "MUD_DATAMudWeight")
            'End If

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Pretest_Depth_MD", "0.0")
            SetReportFormat("Pretest_Depth_TVDSS", "0.0")
            SetReportFormat("ISIP_psia", "0.0")
            SetReportFormat("ISIP_psia", "0.0")
            SetReportFormat("RepeateFormationPressure1", "0.0")
            SetReportFormat("RepeateFormationPressure2", "0.0")
            SetReportFormat("WellDeviation", "0.0")
            SetReportFormat("PretestRate1", "0.0")
            SetReportFormat("PretestVol1", "0.0")
            SetReportFormat("PretestDuration1", "0.0")
            SetReportFormat("PretestRate2", "0.0")
            SetReportFormat("PretestVol2", "0.0")
            SetReportFormat("PretestDuration2", "0.0")
            SetReportFormat("InitialFormationEMW", "0.0")
            SetReportFormat("RepeatFormationEMW1", "0.0")
            SetReportFormat("RepeatFormationEMW2", "0.0")
            SetReportFormat("Mobility", "0.0")
            SetReportFormat("AnnualPressureBefore", "0.0")
            SetReportFormat("AnnualPressureAfer", "0.0")
            SetReportFormat("InitialDrawDownPressure", "0.0")
            SetReportFormat("RepeatDrawDownPressure1", "0.0")
            SetReportFormat("RepeatDrawDownPressure2", "0.0")
            SetReportFormat("SixSecSlope", "0.0")
            SetReportFormat("ProbeOrientation", "0.0")
            SetReportFormat("CirculationRate", "0.0")
            SetReportFormat("NumberBestTest", "0.0")
            SetReportFormat("MudWeight", "0.0")
            SetReportFormat("FinalTemperature", "0.0")

            SetReportFormat("Pretest_Depth_TVD_elevationCode", "0.0")
            SetColumnHeader("Pretest_Depth_TVD_elevationCode", "Pretest Depth TVD" & wellDefn.ElevationCode)
            SetKeyOverride("Pretest_Depth_TVD_elevationCode", BaseTableName + "Pretest_Depth_TVDSS")


            SetReportFormat("EMWFSIP", "0.00")
            SetReportFormat("EMWHA", "0.00")
            SetReportFormat("EMWHAUnits", "0.00")
            SetReportFormat("EMWHB", "0.00")
            SetReportFormat("EMWHBUnits", "0.00")
            SetReportFormat("EMWInitialFormation", "0.00")
            SetReportFormat("EMWRepeatFormation1", "0.00")
            SetReportFormat("EMWRepeatFormation2", "0.00")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "PretestRate1"
                        bp.DisplayName = "Pretest Rate 1"
                    Case "PretestVol1"
                        bp.DisplayName = "Pretest Volume 1"
                    Case "PretestDuration1"
                        bp.DisplayName = "Pretest Duration 1"
                    Case "PretestRate2"
                        bp.DisplayName = "Pretest Rate 2"
                    Case "PretestVol2"
                        bp.DisplayName = "Pretest Volume 2"
                    Case "PretestDuration2"
                        bp.DisplayName = "Pretest Duration 2"
                    Case "InitialFormationEMW"
                        bp.DisplayName = "Initial Formation EMW"
                    Case "RepeatFormationEMW1"
                        bp.DisplayName = "Repeat Formation EMW 1"
                    Case "RepeatFormationEMW2"
                        bp.DisplayName = "Repeat Formation EMW 2"
                    Case "Mobility"
                        bp.DisplayName = "Mobility"

                    Case "AnnualPressureBefore"
                        bp.DisplayName = "Annular Pressure Before"
                    Case "AnnualPressureAfer"
                        bp.DisplayName = "Annular Pressure Afer"
                    Case "InitialDrawDownPressure"
                        bp.DisplayName = "Initial Draw Down Pressure"
                    Case "RepeatDrawDownPressure1"
                        bp.DisplayName = "Repeat Draw Down Pressure 1"
                    Case "RepeatDrawDownPressure2"
                        bp.DisplayName = "Repeat Draw Down Pressure 2"
                    Case "SixSecSlope"
                        bp.DisplayName = "6 Sec Slope"
                    Case "ProbeOrientation"
                        bp.DisplayName = "Probe Orientation"
                    Case "PumpStatus"
                        bp.DisplayName = "Pump Status"
                    Case "CirculationRate"
                        bp.DisplayName = "Circulation Rate"
                    Case "QualityBitBestTest"
                        bp.DisplayName = "Quality Bit Best Test"

                    Case "NumberBestTest"
                        bp.DisplayName = "Number Best Test"
                    Case "TotalTestTime"
                        bp.DisplayName = "Total Test Time"
                    Case "MudWeight"
                        bp.DisplayName = "Mud Weight"
                    Case "FinalTemperature"
                        bp.DisplayName = "Final Temperature"
                    Case "TestTypeRemark"
                        bp.DisplayName = "Test Type Remark"
                    Case "ResultRemark"
                        bp.DisplayName = "Result Remark"
                    Case "Comments"
                        bp.DisplayName = "Comments"
                End Select

                bp.ParentName = InternalName
            Next


            ''Set default report format if required
            'SetReportFormat("Pretest_Depth_MD", "0.0")
            'SetReportFormat("Pretest_Depth_TVDSS", "0.0")
            'SetReportFormat("Hydrostatic_before_psia", "0.0")
            'SetReportFormat("Draw_Down_Volume", "0.00")
            'SetReportFormat("IFP_psia", "0.0")
            'SetReportFormat("FSIP_psia", "0.0")

            'SetReportFormat("Gauge_Temperature", "0.0")
            'SetReportFormat("Hydrostatic_After_psia", "0.0")
            'SetReportFormat("Mobility", "0.0")

            'SetReportFormat("Pretest_Depth_TVD_elevationCode", "0.0")
            'SetColumnHeader("Pretest_Depth_TVD_elevationCode", "Pretest Depth TVD" & wellDefn.ElevationCode)
            'SetKeyOverride("Pretest_Depth_TVD_elevationCode", BaseTableName + "Pretest_Depth_TVDSS")

            ''store the parent class name in the property
            'For Each bp As BaseProperty In PropertyList
            '    bp.ParentName = InternalName
            'Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    'Private Function getCalcEMW(ByVal pDepth As Double, ByVal pRTDatum As Double, ByVal pValue As Double) As Double
    '    Dim result As Double
    '    pDepth = pDepth / CSI
    '    pDepth = pDepth + (pRTDatum / CSI)

    '    pValue = pValue / CPressure1
    '    result = pValue / (pDepth * CPressure2)
    '    result = result * CUnits

    '    Return result
    'End Function

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Pressure Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelinePressureDataTable"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Pressure_Data_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Pressures"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line pressure data for a well"
        End Get
    End Property
End Class
