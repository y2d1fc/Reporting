VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsHornerPlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum TemperatureOptionEnum
    toUseSeabed
    toUseSurface
End Enum

'Public Enum NormalizeCalculateOptionEnum
'    ncStandardRWEBCalculate
'    ncCustomCalculate
'End Enum


Public Enum DisplayOptionEnum
    doHornerPlot
    doGradientPlot
    doHornerData
    doGeothermalData
End Enum

Public Enum ReturnedDataOptionEnum
    rdHorner
    rdHornerModified
    rdShell
    rdAverage
End Enum

Public Enum ApplicationOptionEnum
    apRWEB
    apRWEBReporting
End Enum

Public Enum GeothermalGradientOptionEnum
    ggNormalTemperature
    ggNormalizeTemperature
    ggCorrectionTemperature
End Enum



'Public Enum UnitOptionEnum
'    uoMetric
'    uoImperial
'    uoAPI
'    uoCustom
'End Enum

Private eTemperatureOption As TemperatureOptionEnum
'Private eNormalizeCalculateOption As NormalizeCalculateOptionEnum
Private eDisplayOption As DisplayOptionEnum
Private eReturnedDataOption As ReturnedDataOptionEnum
Private eApplicationOption As ApplicationOptionEnum
Private eGeothermalGradientOption As GeothermalGradientOptionEnum
'Private eUnitOption As UnitOptionEnum

Private strConnectionString As String
Private blnIsShowNormalized As Boolean
Private dblWaterDepth As Double
Private dblLoggersDepth As Double
Private dblTemperature As Double
Private dblHornerTemperature As Double
Private dblHornerModTemperature As Double
Private dblShellTemperature As Double
Private dblGradHorner As Double
Private dblGradHorderMod As Double
Private dblGradShell As Double
Private dblAverageGrad As Double
Private dblAverageBHT As Double
Private strHoleID As String
Private strWellID As String

Private dblTemperature_SI As Double

'Private dblHornerTemperature_SI As Double
'Private dblHornerModTemperature_SI As Double
'Private dblShellTemperature_SI As Double
'Private dblAverageBHT_SI As Double
'Private dblGradHorner_SI As Double
'Private dblGradHorderMod_SI As Double
'Private dblGradShell_SI As Double
'Private dblAverageGrad_SI As Double


Private dblHornerTemperature_SI As Variant
Private dblHornerModTemperature_SI As Variant
Private dblShellTemperature_SI As Variant
Private dblAverageBHT_SI As Variant
Private dblGradHorner_SI As Variant
Private dblGradHorderMod_SI As Variant
Private dblGradShell_SI As Variant
Private dblAverageGrad_SI As Variant




'Private parlHornerTemperature() As Double
'Private parlHornerModTemperature() As Double
'Private parlShellTemperature() As Double
'Private parlAverageBHT() As Double
'Private parlGradHorner() As Double
'Private parlGradHornerMod() As Double
'Private parlGradShell() As Double
'Private parlAverageGrad() As Double

Private parlHornerTemperature() As Variant
Private parlHornerModTemperature() As Variant
Private parlShellTemperature() As Variant
Private parlAverageBHT() As Variant
Private parlGradHorner() As Variant
Private parlGradHornerMod() As Variant
Private parlGradShell() As Variant
Private parlAverageGrad() As Variant

Private parlWaterDepth() As Variant 'Double
Private parlLoggersDepth() As Variant 'Double
Private parlTemperature() As Variant
Private parlWHAuto() As String
Private parlWMAuto() As String
Private parlSuite() As Variant 'String
Private parlMudDate() As Variant 'Date




Private dblCountBaris As Integer




Public Property Let ConnectionString(value As String)
    strConnectionString = value
End Property

Public Property Let IsShowNormalized(value As Boolean)
    blnIsShowNormalized = value
End Property

Public Property Get IsShowNormalized() As Boolean
    IsShowNormalized = blnIsShowNormalized
End Property

Public Property Let DisplayUnits(value As String)
    Cur_DisplayUnit = value
End Property

Public Property Let TemperatureOption(value As TemperatureOptionEnum)
    eTemperatureOption = value
End Property

Public Property Get TemperatureOption() As TemperatureOptionEnum
    TemperatureOption = eTemperatureOption
End Property

'Public Property Let NormalizeCalculateOption(value As NormalizeCalculateOptionEnum)
'    eNormalizeCalculateOption = value
'End Property
'
'Public Property Get NormalizeCalculateOption() As NormalizeCalculateOptionEnum
'    NormalizeCalculateOption = eNormalizeCalculateOption
'End Property


Public Property Let DisplayOption(value As DisplayOptionEnum)
    eDisplayOption = value
End Property

Public Property Get DisplayOption() As DisplayOptionEnum
    DisplayOption = eDisplayOption
End Property

Public Property Let ReturnedDataOption(value As ReturnedDataOptionEnum)
    eReturnedDataOption = value
End Property

Public Property Get ReturnedDataOption() As ReturnedDataOptionEnum
    ReturnedDataOption = eReturnedDataOption
End Property

Public Property Let ApplicationOption(value As ApplicationOptionEnum)
    eApplicationOption = value
End Property

Public Property Get ApplicationOption() As ApplicationOptionEnum
    ApplicationOption = eApplicationOption
End Property

Public Property Let GeothermalGradientOption(value As GeothermalGradientOptionEnum)
    eGeothermalGradientOption = value
End Property

Public Property Get GeothermalGradientOption() As GeothermalGradientOptionEnum
    GeothermalGradientOption = eGeothermalGradientOption
End Property

'Public Property Let UnitOption(value As UnitOptionEnum)
'    eUnitOption = value
'End Property
'
'Public Property Get UnitOption() As UnitOptionEnum
'    UnitOption = eUnitOption
'End Property

Public Property Get WaterDepth() As Double
    WaterDepth = dblWaterDepth
End Property

Public Property Get LoggersDepth() As Double
    LoggersDepth = dblLoggersDepth
End Property

Public Property Get Temperature() As Double
    Temperature = dblTemperature
End Property

Public Property Get HornerTemperature() As Double
    HornerTemperature = dblHornerTemperature
End Property

Public Property Get HornerModTemperature() As Double
    HornerModTemperature = dblHornerModTemperature
End Property

Public Property Get ShellTemperature() As Double
    ShellTemperature = dblShellTemperature
End Property

Public Property Get GradHorner() As Double
    GradHorner = dblGradHorner
End Property

Public Property Get GradHorderMod() As Double
    GradHorderMod = dblGradHorderMod
End Property

Public Property Get GradShell() As Double
    GradShell = dblGradShell
End Property

Public Property Get AverageGrad() As Double
    AverageGrad = dblAverageGrad
End Property

Public Property Get AverageBHT() As Double
    AverageBHT = dblAverageBHT
End Property

Public Property Get Temperature_SI() As Double
    Temperature_SI = dblTemperature_SI
End Property

'Public Property Get HornerTemperature_SI() As Double
'    HornerTemperature_SI = dblHornerTemperature_SI
'End Property
'
'Public Property Get HornerModTemperature_SI() As Double
'    HornerModTemperature_SI = dblHornerModTemperature_SI
'End Property
'
'Public Property Get ShellTemperature_SI() As Double
'    ShellTemperature_SI = dblShellTemperature_SI
'End Property
'
'Public Property Get AverageBHT_SI() As Double
'    AverageBHT_SI = dblAverageBHT_SI
'End Property
'
'Public Property Get GradHorner_SI() As Double
'    GradHorner_SI = dblGradHorner_SI
'End Property
'
'Public Property Get GradHorderMod_SI() As Double
'    GradHorderMod_SI = dblGradHorderMod_SI
'End Property
'
'Public Property Get GradShell_SI() As Double
'    GradShell_SI = dblGradShell_SI
'End Property
'
'Public Property Get AverageGrad_SI() As Double
'    AverageGrad_SI = dblAverageGrad_SI
'End Property

Public Property Get HornerTemperature_SI() As Variant
    HornerTemperature_SI = dblHornerTemperature_SI
End Property

Public Property Get HornerModTemperature_SI() As Variant
    HornerModTemperature_SI = dblHornerModTemperature_SI
End Property

Public Property Get ShellTemperature_SI() As Variant
    ShellTemperature_SI = dblShellTemperature_SI
End Property

Public Property Get AverageBHT_SI() As Variant
    AverageBHT_SI = dblAverageBHT_SI
End Property

Public Property Get GradHorner_SI() As Variant
    GradHorner_SI = dblGradHorner_SI
End Property

Public Property Get GradHorderMod_SI() As Variant
    GradHorderMod_SI = dblGradHorderMod_SI
End Property

Public Property Get GradShell_SI() As Variant
    GradShell_SI = dblGradShell_SI
End Property

Public Property Get AverageGrad_SI() As Variant
    AverageGrad_SI = dblAverageGrad_SI
End Property

Public Property Let HoleID(value As String)
    strHoleID = value
End Property

Public Property Let WellID(value As String)
    strWellID = value
End Property

Public Property Get HornerTemperatureArray() As Variant
    HornerTemperatureArray = parlHornerTemperature
End Property

Public Property Get HornerModTemperatureArray() As Variant
    HornerModTemperatureArray = parlHornerModTemperature
End Property

Public Property Get ShellTemperatureArray() As Variant
    ShellTemperatureArray = parlShellTemperature
End Property

Public Property Get AverageBHTArray() As Variant
    AverageBHTArray = parlAverageBHT
End Property

Public Property Get WaterDepthArray() As Variant
    WaterDepthArray = parlWaterDepth
End Property

Public Property Get LoggersDepthArray() As Variant
    LoggersDepthArray = parlLoggersDepth
End Property

Public Property Get TemperatureArray() As Variant
    TemperatureArray = parlTemperature
End Property

Public Property Get GradHornerArray() As Variant
    GradHornerArray = parlGradHorner
End Property

Public Property Get GradHornerModArray() As Variant
    GradHornerModArray = parlGradHornerMod
End Property

Public Property Get GradShellArray() As Variant
    GradShellArray = parlGradShell
End Property

Public Property Get AverageGradArray() As Variant
    AverageGradArray = parlAverageGrad
End Property

Public Property Get WHAutoArray() As Variant
    WHAutoArray = parlWHAuto
End Property

Public Property Get WMAutoArray() As Variant
    WMAutoArray = parlWMAuto
End Property

Public Property Get SuiteArray() As Variant
    SuiteArray = parlSuite
End Property

Public Property Get MudDateArray() As Variant
    MudDateArray = parlMudDate
End Property

Public Property Get CountBaris() As Integer
    CountBaris = dblCountBaris
End Property

Public Sub Init()
    
End Sub

Public Sub Calculate()
    Select Case eDisplayOption
        Case doHornerPlot
        Case doGradientPlot
        Case doHornerData
        Case doGeothermalData
            Select Case eApplicationOption
                Case apRWEB
                    calculateGeothermalData
                Case apRWEBReporting
                    calculateGeothermalDataReporting
            End Select
    End Select
End Sub

Public Function getGradientHornerMod(ByVal dblWaterDepth As Double, ByVal dblLoggersDepth As Double, ByVal dblTemperature As Double, _
    ByVal dblBHTHornerMod As Double) As Double
    
    Dim dblHornerModGradient As Double
    Dim sIntercept As Double
    Dim sYArr() As Double
    Dim sXArr() As Double
    
    Dim cu As PDSIUOM.uom
    Set cu = New PDSIUOM.uom
    cu.ConnectionString = strConnectionString
    cu.Load cu.ConnectionString, Cur_DisplayUnit
    
    ReDim sYArr(1)
    ReDim sXArr(1)

    sXArr(0) = dblWaterDepth
    sXArr(1) = dblLoggersDepth

    sYArr(0) = dblTemperature
    sYArr(1) = dblBHTHornerMod
    
    'Use SI units
    sXArr(0) = cu.storeY("Well_Table", "Water_Depth", sXArr(0))
    sXArr(1) = cu.storeY("Well_Table", "Water_Depth", sXArr(1))
    sYArr(0) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(0))
    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units
    
    sIntercept = Intercept(sYArr(), sXArr(), dblHornerModGradient)
    dblHornerModGradient = cu.getX("Wireline_Header_Table", "GeoGradient", dblHornerModGradient)
    
    getGradientHornerMod = dblHornerModGradient
End Function

Private Sub calculateGeothermalData()
    Dim sYArr() As Double
    Dim sXArr() As Double
    Dim sSlope As Double
    Dim sBHTHorner As Double
    Dim sBHTHornerMod As Double
    Dim sBHTShell As Double
    Dim sAverage As Double
    Dim lLoggersDepth As Double
    Dim lRigRT As Double
    Dim lWaterDepth As Double
    Dim lMudSelect As String
    Dim rsWell As ADODB.Recordset
    Dim rs_Logging As ADODB.Recordset
    Dim rs_BHT As ADODB.Recordset
    Dim rs_MudSelect As ADODB.Recordset
    Dim conn As ADODB.Connection
    Dim lSeaBedTemp As Double
    Dim cu As PDSIUOM.uom
    Dim lCurrentLoggingSuite As String
    Dim lCurrentLoggingSuiteId As String
    Dim dLoggingDate As Date
    Dim nArr As Long
    Dim XHornerData As XArrayDB
    Dim XHornerDataNorm As XArrayDB
    Dim tx As Double
    Dim lDateDiff As Double
    Dim iVar As Integer
    Dim sIntercept As Double
    Dim sHornerGrad As Double, sHornerModGrad As Double, sShellGrad As Double
    Dim XGradientValue As XArrayDB
    Dim sSQL As String
    
    Const CORRECTION_FACTOR = 1.09
    stbl = "Wireline_Header_Table"
    
    Set cu = New PDSIUOM.uom
    cu.ConnectionString = strConnectionString
    cu.Load cu.ConnectionString, Cur_DisplayUnit
    
    sSQL = "SELECT WHAuto, HoleID, [Dates], Seq, Suite, Depth_Ref, Date_Start, " _
        & "     Date_End, ContractorTypeLinkID, Engineers, Witnesses, Bit_Size, " _
        & "     Drillers_Depth, Loggers_Depth, Drillers_Shoe_Depth, Loggers_Shoe_Depth, " _
        & "     Survey_Type, Surface_Temp, Sea_Bed_Temp, Max_BHT_Temp, Max_BHT_depth, " _
        & "     ExBHT , ExBHTMethod, GeoGradient, Max_Deviation, Deviation_Depth, " _
        & "     Unit_Number, Unit_Type, Hole_Problems, Comments, L.LLSourceId, D.SourceId, Loggers_DepthTVD  " _
        & " FROM ( Wireline_Header_Table " _
        & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId) " _
        & " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId " _
        & " WHERE HoleId = " & SqlGUID(strHoleID) & " ORDER BY Dates, Suite"
    Set rs_Logging = New ADODB.Recordset
    rs_Logging.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rs_Logging.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    
    lSeaBedTemp = IIf(IsNull(rs_Logging.Fields("Sea_Bed_Temp").value), Empty, _
          cu.getX(stbl, "Sea_Bed_Temp", rs_Logging.Fields("Sea_Bed_Temp").value))
    lLoggersDepth = IIf(IsNull(rs_Logging.Fields("Loggers_DepthTVD").value), Empty, cu.getX(stbl, "Loggers_DepthTVD", rs_Logging.Fields("Loggers_DepthTVD").value))
    
    dblTemperature_SI = rs_Logging.Fields("Sea_Bed_Temp").value
    
    lCurrentLoggingSuite = rs_Logging.Fields("Suite").value
    lCurrentLoggingSuiteId = rs_Logging.Fields("WHAuto").value
    dLoggingDate = rs_Logging.Fields("Dates").value
    
    
    
    sSQL = "SELECT     WMAuto, Date_Mud_Check, Mud_Type, Mud_Name, Mud_Viscosity, Mud_Weight," _
        & "           Mud_Fluid_Loss, Mud_pH, Mud_PV, Mud_YP, Mud_Solids_pc, Mud_KCl_pc, " _
        & "           Mud_Salinity, Mud_Chlorides, Mud_NaCl_Eqv, Mud_Barite_pc, Estimated_Rmf, " _
        & "           Electrical_Stability, Ester_Water_Ratio, WP_Salinity, WP_CaCL2, " _
        & "           TracerName, TracerValue, Hot_Mud_Weight, Sample_From, " _
        & "           Date_Time_Circ_Stopped, Circ_Time, Rm, Rmf, Rmc, Rm_Temp, " _
        & "           Rmf_Temp, Rmc_Temp, Comments " _
        & "FROM       Wireline_Mud_Table " _
        & "WHERE      (Wireline_Mud_Table.[WHAuto]= " & SqlChar(lCurrentLoggingSuiteId) & ")" _
        & "ORDER BY   Wireline_Mud_Table.Date_Mud_Check"
    Set rs_MudSelect = New ADODB.Recordset
    rs_MudSelect.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rs_MudSelect.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    lMudSelect = rs_MudSelect.Fields("WMAuto").value
    
    
    sSQL = "SELECT Wireline_Run_Table.WRAuto, Wireline_Run_Table.WHAuto, " _
        & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Max_BHT," _
        & " Wireline_Run_Table.MaxBHTDepth, Wireline_Mud_Table.Date_Mud_Check," _
        & " Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time," _
        & " Wireline_Mud_Table.WMAuto, Wireline_Header_Table.ExBHT, Wireline_Header_Table.Loggers_Depth," _
        & " Wireline_Header_Table.GeoGradient, Wireline_Header_Table.Sea_Bed_Temp," _
        & " Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Header_Table.ExBHTMethod, " _
        & " Wireline_Header_Table.Surface_Temp " _
        & " FROM ((Wireline_Header_Table INNER JOIN Wireline_Mud_Table " _
        & "   ON Wireline_Mud_Table.WHAuto=Wireline_Header_Table.WHAuto) " _
        & " INNER JOIN Wireline_Run_Table " _
        & "   ON Wireline_Run_Table.WHAuto=Wireline_Mud_Table.WHAuto " _
        & "   AND Wireline_Run_Table.WMAuto=Wireline_Mud_Table.WMAuto) "
    sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlGUID(lCurrentLoggingSuiteId)
    sSQL = sSQL & " AND Wireline_Mud_Table.WMAuto=" & SqlGUID(lMudSelect) _
        & " AND Wireline_Run_Table.Useforhorner <> 0" & "" _
        & " ORDER BY Wireline_Run_Table.Run_Number"
      
    Set rs_BHT = New ADODB.Recordset
    rs_BHT.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rs_BHT.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    ReDim sXArr(0)
    ReDim sYArr(0)
    nArr = 0
    
    rs_BHT.MoveFirst
    Set XHornerData = New XArrayDB
    XHornerData.ReDim 0, rs_BHT.RecordCount - 1, 0, 5
    
    Set XHornerDataNorm = New XArrayDB
    XHornerDataNorm.ReDim 0, rs_BHT.RecordCount - 1, 0, 5
    
    Do While Not rs_BHT.EOF
       tx = IIf(IsNull(rs_BHT.Fields("Circ_Time").value), 0, _
            cu.getX("Wireline_Mud_Table", "Circ_Time", rs_BHT.Fields("Circ_Time").value))
            
       lDateDiff = 0
       If Not IsNull(rs_BHT.Fields("Date_Time_Circ_Stopped").value) _
            And Not IsNull(rs_BHT.Fields("Date_Time_On_Bottom").value) _
       Then
            lDateDiff = (DateDiff("s", rs_BHT.Fields("Date_Time_Circ_Stopped").value, _
                rs_BHT.Fields("Date_Time_On_Bottom").value)) / 3600
       End If
    
         
       nArr = nArr + 1
       ReDim Preserve sXArr(nArr - 1)
       ReDim Preserve sYArr(nArr - 1)
       
       XHornerData.value(nArr - 1, 0) = IIf(IsNull(rs_BHT.Fields("MaxBHTDepth").value), 0, _
            cu.getX("Wireline_Run_Table", "MaxBHTDepth", rs_BHT.Fields("MaxBHTDepth").value))
       XHornerData.value(nArr - 1, 1) = IIf(IsNull(rs_BHT.Fields("Max_BHT").value), 0, _
            cu.getX("Wireline_Run_Table", "Max_BHT", rs_BHT.Fields("Max_BHT").value))
      
       sYArr(nArr - 1) = XHornerData.value(nArr - 1, 1)
       
       If tx > 0 And lDateDiff > 0 Then
            XHornerData.value(nArr - 1, 4) = lDateDiff / (tx + lDateDiff)
            sXArr(nArr - 1) = XHornerData.value(nArr - 1, 4) 'lDateDiff / (tx + lDateDiff)
       End If
       
       'iRow = iRow + 1
       rs_BHT.MoveNext
    Loop

    
    For iVar = LBound(sXArr) To UBound(sXArr)
         sXArr(iVar) = Log(sXArr(iVar))
    Next iVar
      
    sBHTHorner = Intercept(sYArr(), sXArr(), sSlope)
    sBHTHornerMod = sBHTHorner * CORRECTION_FACTOR
    sBHTShell = ShellCorrectedTemp(sYArr(0), strConnectionString)
    sAverage = (sBHTHorner + sBHTHornerMod + sBHTShell) / 3
    
    
    sSQL = "SELECT Well_Table.Rig_RT_above_Datum, Well_Table.Water_Depth, OffShore FROM Well_Table WHERE [Seq] = " & SqlGUID(strWellID)
    Set rsWell = New ADODB.Recordset
    rsWell.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rsWell.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    
    
   
    lWaterDepth = IIf(IsNull(rsWell!water_depth), Empty, _
        cu.getX("Well_Table", "Water_Depth", rsWell!water_depth))

    lRigRT = IIf(IsNull(rsWell!Rig_RT_Above_datum), Empty, _
        cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell!Rig_RT_Above_datum))
    
    ReDim sYArr(1)
    ReDim sXArr(1)

    sXArr(0) = lWaterDepth
    sXArr(1) = lLoggersDepth - lRigRT

    sYArr(0) = lSeaBedTemp
    sYArr(1) = sBHTHorner

    'Use SI units
    sXArr(0) = cu.storeY("Well_Table", "Water_Depth", sXArr(0))
    sXArr(1) = cu.storeY("Well_Table", "Water_Depth", sXArr(1))
    sYArr(0) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(0))
    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))
    
    sIntercept = Intercept(sYArr(), sXArr(), sHornerGrad)
    sHornerGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerGrad) ' rs_BHT.Fields("GeoGradient").value ' cu.getX("Wireline_Header_Table", "GeoGradient", sHornerGrad)
    
    sYArr(1) = sBHTHornerMod
    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units
    
    sIntercept = Intercept(sYArr(), sXArr(), sHornerModGrad)
    sHornerModGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerModGrad)

    sYArr(1) = sBHTShell
    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units
    
    sIntercept = Intercept(sYArr(), sXArr(), sShellGrad)
    sShellGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sShellGrad)
    
    dblAverageBHT = sAverage
    
    dblWaterDepth = lWaterDepth
    dblLoggersDepth = lLoggersDepth - lRigRT
    dblTemperature = lSeaBedTemp
    
    dblHornerTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", sBHTHorner)
    dblHornerTemperature = cu.getX("Wireline_Header_Table", "Sea_Bed_Temp", dblHornerTemperature_SI)
    
    dblHornerModTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", sBHTHornerMod)
    dblHornerModTemperature = cu.getX("Wireline_Header_Table", "Sea_Bed_Temp", dblHornerModTemperature_SI)
    
    dblShellTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", sBHTShell)
    dblShellTemperature = cu.getX("Wireline_Header_Table", "Sea_Bed_Temp", dblShellTemperature_SI)
    
    dblGradHorner_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", sHornerGrad)
    dblGradHorner = cu.getX("Wireline_Header_Table", "GeoGradient", dblGradHorner_SI)
    
    dblGradHorderMod_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", sHornerModGrad)
    dblGradHorderMod = cu.getX("Wireline_Header_Table", "GeoGradient", dblGradHorderMod_SI)
    
    dblGradShell_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", sShellGrad)
    dblGradShell = cu.getX("Wireline_Header_Table", "GeoGradient", dblGradShell_SI)
    
    dblAverageGrad = (sHornerGrad + sHornerModGrad + sShellGrad) / 3
    dblAverageGrad_SI = (dblGradHorner_SI + dblGradHorderMod_SI + dblGradShell_SI) / 3
    dblAverageBHT_SI = (dblHornerTemperature_SI + dblHornerModTemperature_SI + dblShellTemperature_SI) / 3
    
    
'    dblHornerTemperature = sBHTHorner
'    dblHornerModTemperature = sBHTHornerMod
'    dblShellTemperature = sBHTShell
'    dblGradHorner = sHornerGrad
'    dblGradHorderMod = sHornerModGrad
'    dblGradShell = sShellGrad
'    dblAverageGrad = (sHornerGrad + sHornerModGrad + sShellGrad) / 3
'
'
'
'    dblHornerTemperatureIU = dblHornerTemperature + 273.15
'    dblHornerModTemperatureIU = dblHornerModTemperature + 273.15
'    dblShellTemperatureIU = dblShellTemperature + 273.15
'    dblGradHornerIU = dblGradHorner * 0.01
'    dblGradHorderModIU = dblGradHorderMod * 0.01
'    dblGradShellIU = dblGradShell * 0.01
'    dblAverageGradIU = (dblGradHornerIU + dblGradHorderModIU + dblGradShellIU) / 3
'    dblAverageBHTIU = (dblHornerTemperatureIU + dblHornerModTemperatureIU + dblShellTemperatureIU) / 3
    
    
    conn.Close
    Set rsWell = Nothing
    Set rs_Logging = Nothing
    Set rs_BHT = Nothing
    Set rs_MudSelect = Nothing
End Sub

Private Sub calculateGeothermalDataReporting()
    Dim sYArr() As Double
    Dim sXArr() As Double
    Dim sSlope As Double
    Dim sBHTHorner As Double
    Dim sBHTHornerMod As Double
    Dim sBHTShell As Double
    Dim sAverage As Double
    Dim lLoggersDepth As Double
    Dim lRigRT As Double
    Dim lWaterDepth As Double
    Dim lMudSelect As String
    Dim rsWell As ADODB.Recordset
    Dim rs_Logging As ADODB.Recordset
    Dim rs_BHT As ADODB.Recordset
    Dim rs_MudSelect As ADODB.Recordset
    Dim rs_Count As ADODB.Recordset
    Dim conn As ADODB.Connection
    Dim lSeaBedTemp As Double
    Dim cu As PDSIUOM.uom
    Dim lCurrentLoggingSuite As String
    Dim lCurrentLoggingSuiteId As String
    Dim dMudDate As Date
    Dim dLoggingDate As Date
    Dim nArr As Long
    Dim XHornerData As XArrayDB
    Dim tx As Double
    Dim lDateDiff As Double
    Dim iVar As Integer
    Dim sIntercept As Double
    Dim sHornerGrad As Double, sHornerModGrad As Double, sShellGrad As Double
    Dim XGradientValue As XArrayDB
    Dim sSQL As String
    Dim iCount As Integer
    Dim iCountDouble As Integer
    Dim iCountArray As Integer
    Dim bOnlyOnePoint As Boolean
    
    Dim dMaxBHT As Double
    Dim dMaxBHTDepth As Double

    
    Dim dWaterDepth As Variant 'Double
    Dim dLoggersDepth As Variant 'Double
    Dim dTemperature_SI As Variant
    
'    Dim dHornerTemperature_SI As Double
'    Dim dHornerModTemperature_SI As Double
'    Dim dShellTemperature_SI As Double
'    Dim dGradHorner_SI As Double
'    Dim dGradHorderMod_SI As Double
'    Dim dGradShell_SI As Double
'    Dim dAverageGrad_SI As Double
'    Dim dAverageBHT_SI As Double

    Dim dHornerTemperature_SI As Variant
    Dim dHornerModTemperature_SI As Variant
    Dim dShellTemperature_SI As Variant
    Dim dGradHorner_SI As Variant
    Dim dGradHorderMod_SI As Variant
    Dim dGradShell_SI As Variant
    Dim dAverageGrad_SI As Variant
    Dim dAverageBHT_SI As Variant
    
    
'    Dim arlHornerTemperature() As Double
'    Dim arlHornerModTemperature() As Double
'    Dim arlShellTemperature() As Double
'    Dim arlAverageBHT() As Double
'    Dim arlGradHorner() As Double
'    Dim arlGradHornerMod() As Double
'    Dim arlGradShell() As Double
'    Dim arlAverageGrad() As Double

    Dim arlHornerTemperature() As Variant
    Dim arlHornerModTemperature() As Variant
    Dim arlShellTemperature() As Variant
    Dim arlAverageBHT() As Variant
    Dim arlGradHorner() As Variant
    Dim arlGradHornerMod() As Variant
    Dim arlGradShell() As Variant
    Dim arlAverageGrad() As Variant
    
    Dim arlWaterDepth() As Variant 'Double
    Dim arlLoggersDepth() As Variant 'Double
    Dim arlTemperature() As Variant
    Dim arlWHAuto() As String
    Dim arlWMAuto() As String
    Dim arlSuite() As Variant 'String
    Dim arlMudDate() As Variant 'Date

    
    Const CORRECTION_FACTOR = 1.09
    stbl = "Wireline_Header_Table"
    
    Set cu = New PDSIUOM.uom
    cu.ConnectionString = strConnectionString
    cu.Load cu.ConnectionString, Cur_DisplayUnit
    
    sSQL = "SELECT  WMAuto " _
            & " From Wireline_Mud_Table " _
            & " WHERE WHAuto in (SELECT WHAuto " _
                & " FROM ( Wireline_Header_Table " _
                & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId) " _
                & " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId " _
                & " WHERE HoleId = " & SqlGUID(strHoleID) & ")"
    
    Set rs_Count = New ADODB.Recordset
    rs_Count.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rs_Count.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs_Count.RecordCount > 0 Then
        ReDim arlHornerTemperature(rs_Count.RecordCount - 1)
        ReDim arlHornerModTemperature(rs_Count.RecordCount - 1)
        ReDim arlShellTemperature(rs_Count.RecordCount - 1)
        ReDim arlAverageBHT(rs_Count.RecordCount - 1)
        ReDim arlWaterDepth(rs_Count.RecordCount - 1)
        ReDim arlLoggersDepth(rs_Count.RecordCount - 1)
        ReDim arlTemperature(rs_Count.RecordCount - 1)
        ReDim arlGradHorner(rs_Count.RecordCount - 1)
        ReDim arlGradHornerMod(rs_Count.RecordCount - 1)
        ReDim arlGradShell(rs_Count.RecordCount - 1)
        ReDim arlAverageGrad(rs_Count.RecordCount - 1)
        ReDim arlWHAuto(rs_Count.RecordCount - 1)
        ReDim arlWMAuto(rs_Count.RecordCount - 1)
        ReDim arlSuite(rs_Count.RecordCount - 1)
        ReDim arlMudDate(rs_Count.RecordCount - 1)
        ReDim arlMessage(rs_Count.RecordCount - 1)
        
        dblCountBaris = rs_Count.RecordCount - 1
    Else
    
        dblCountBaris = -1
    End If
    
    iCountArray = 0
    
    sSQL = "SELECT Well_Table.Rig_RT_above_Datum, Well_Table.Water_Depth, OffShore FROM Well_Table WHERE [Seq] = " & SqlGUID(strWellID)
    Set rsWell = New ADODB.Recordset
    rsWell.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rsWell.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    lWaterDepth = IIf(IsNull(rsWell!water_depth), Empty, _
        cu.getX("Well_Table", "Water_Depth", rsWell!water_depth))

    lRigRT = IIf(IsNull(rsWell!Rig_RT_Above_datum), Empty, _
        cu.getX("Well_Table", "Rig_RT_above_Datum", rsWell!Rig_RT_Above_datum))
        
    
    sSQL = "SELECT WHAuto, HoleID, [Dates], Seq, Suite, Depth_Ref, Date_Start, " _
        & "     Date_End, ContractorTypeLinkID, Engineers, Witnesses, Bit_Size, " _
        & "     Drillers_Depth, Loggers_Depth, Drillers_Shoe_Depth, Loggers_Shoe_Depth, " _
        & "     Survey_Type, Surface_Temp, Sea_Bed_Temp, Max_BHT_Temp, Max_BHT_depth, " _
        & "     ExBHT , ExBHTMethod, GeoGradient, Max_Deviation, Deviation_Depth, " _
        & "     Unit_Number, Unit_Type, Hole_Problems, Comments, L.LLSourceId, D.SourceId, Loggers_DepthTVD  " _
        & " FROM ( Wireline_Header_Table " _
        & " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId) " _
        & " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId " _
        & " WHERE HoleId = " & SqlGUID(strHoleID) & " ORDER BY Dates, Suite"
    Set rs_Logging = New ADODB.Recordset
    rs_Logging.CursorLocation = adUseClient
    Set conn = New ADODB.Connection
    If conn.State <> adStateOpen Then
        conn.Open strConnectionString
    End If
    rs_Logging.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
    
    If rs_Logging.RecordCount > 0 Then
        rs_Logging.MoveFirst
        
        For iCount = 0 To rs_Logging.RecordCount - 1
            lSeaBedTemp = IIf(IsNull(rs_Logging.Fields("Sea_Bed_Temp").value), Empty, _
                  cu.getX(stbl, "Sea_Bed_Temp", rs_Logging.Fields("Sea_Bed_Temp").value))
            lLoggersDepth = IIf(IsNull(rs_Logging.Fields("Loggers_DepthTVD").value), Empty, cu.getX(stbl, "Loggers_DepthTVD", rs_Logging.Fields("Loggers_DepthTVD").value))

            dTemperature_SI = IIf(IsNull(rs_Logging.Fields("Sea_Bed_Temp").value), Null, rs_Logging.Fields("Sea_Bed_Temp").value)
            lCurrentLoggingSuite = IIf(IsNull(rs_Logging.Fields("Suite").value), Empty, rs_Logging.Fields("Suite").value)
            lCurrentLoggingSuiteId = rs_Logging.Fields("WHAuto").value
            dLoggingDate = IIf(IsNull(rs_Logging.Fields("Dates").value), Null, rs_Logging.Fields("Dates").value)

            
            sSQL = "SELECT     WMAuto, Date_Mud_Check, Mud_Type, Mud_Name, Mud_Viscosity, Mud_Weight," _
                & "           Mud_Fluid_Loss, Mud_pH, Mud_PV, Mud_YP, Mud_Solids_pc, Mud_KCl_pc, " _
                & "           Mud_Salinity, Mud_Chlorides, Mud_NaCl_Eqv, Mud_Barite_pc, Estimated_Rmf, " _
                & "           Electrical_Stability, Ester_Water_Ratio, WP_Salinity, WP_CaCL2, " _
                & "           TracerName, TracerValue, Hot_Mud_Weight, Sample_From, " _
                & "           Date_Time_Circ_Stopped, Circ_Time, Rm, Rmf, Rmc, Rm_Temp, " _
                & "           Rmf_Temp, Rmc_Temp, Comments " _
                & "FROM       Wireline_Mud_Table " _
                & "WHERE      (Wireline_Mud_Table.[WHAuto]= " & SqlChar(lCurrentLoggingSuiteId) & ")" _
                & "ORDER BY   Wireline_Mud_Table.Date_Mud_Check"
            Set rs_MudSelect = New ADODB.Recordset
            rs_MudSelect.CursorLocation = adUseClient
            Set conn = New ADODB.Connection
            If conn.State <> adStateOpen Then
                conn.Open strConnectionString
            End If
            rs_MudSelect.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
            
            If rs_MudSelect.RecordCount > 0 Then
                rs_MudSelect.MoveFirst
                
                For iCountDouble = 0 To rs_MudSelect.RecordCount - 1
                    lMudSelect = rs_MudSelect.Fields("WMAuto").value
                    dMudDate = IIf(IsNull(rs_MudSelect.Fields("Date_Mud_Check").value), Empty, rs_MudSelect.Fields("Date_Mud_Check").value)
            
                    sSQL = "SELECT Wireline_Run_Table.WRAuto, Wireline_Run_Table.WHAuto, " _
                        & " Wireline_Run_Table.Run_Number, Wireline_Run_Table.Max_BHT," _
                        & " Wireline_Run_Table.MaxBHTDepth, Wireline_Mud_Table.Date_Mud_Check," _
                        & " Wireline_Mud_Table.Date_Time_Circ_Stopped, Wireline_Mud_Table.Circ_Time," _
                        & " Wireline_Mud_Table.WMAuto, Wireline_Header_Table.ExBHT, Wireline_Header_Table.Loggers_Depth," _
                        & " Wireline_Header_Table.GeoGradient, Wireline_Header_Table.Sea_Bed_Temp," _
                        & " Wireline_Run_Table.Date_Time_On_Bottom, Wireline_Header_Table.ExBHTMethod, " _
                        & " Wireline_Header_Table.Surface_Temp " _
                        & " FROM ((Wireline_Header_Table INNER JOIN Wireline_Mud_Table " _
                        & "   ON Wireline_Mud_Table.WHAuto=Wireline_Header_Table.WHAuto) " _
                        & " INNER JOIN Wireline_Run_Table " _
                        & "   ON Wireline_Run_Table.WHAuto=Wireline_Mud_Table.WHAuto " _
                        & "   AND Wireline_Run_Table.WMAuto=Wireline_Mud_Table.WMAuto) "
                    sSQL = sSQL & " WHERE Wireline_Header_Table.WHAuto=" & SqlGUID(lCurrentLoggingSuiteId)
                    sSQL = sSQL & " AND Wireline_Mud_Table.WMAuto=" & SqlGUID(lMudSelect) _
                        & " AND Wireline_Run_Table.Useforhorner <> 0" & "" _
                        & " ORDER BY Wireline_Run_Table.Run_Number"
                    
                    Set rs_BHT = New ADODB.Recordset
                    rs_BHT.CursorLocation = adUseClient
                    Set conn = New ADODB.Connection
                    If conn.State <> adStateOpen Then
                        conn.Open strConnectionString
                    End If
                    rs_BHT.Open sSQL, conn, adOpenForwardOnly, adLockReadOnly, adCmdText
                    
                    
                    If rs_BHT.RecordCount > 0 Then
                        If rs_BHT.RecordCount = 1 Then
                            bOnlyOnePoint = True
                        Else
                            bOnlyOnePoint = False
                        End If
                    Else
                        bOnlyOnePoint = False
                        
                        dWaterDepth = lWaterDepth
                        dLoggersDepth = lLoggersDepth - lRigRT
'                        dHornerTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", 0)
'                        dHornerModTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", 0)
'                        dShellTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", 0)
'                        dGradHorner_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", 0)
'                        dGradHorderMod_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", 0)
'                        dGradShell_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", 0)
'                        dAverageGrad_SI = (dblGradHorner_SI + dblGradHorderMod_SI + dblGradShell_SI) / 3
'                        dAverageBHT_SI = (dblHornerTemperature_SI + dblHornerModTemperature_SI + dblShellTemperature_SI) / 3

                        dHornerTemperature_SI = Null
                        dHornerModTemperature_SI = Null
                        dShellTemperature_SI = Null
                        dGradHorner_SI = Null
                        dGradHorderMod_SI = Null
                        dGradShell_SI = Null
                        dAverageGrad_SI = Null
                        dAverageBHT_SI = Null
                        
                        arlHornerTemperature(iCountArray) = dHornerTemperature_SI
                        arlHornerModTemperature(iCountArray) = dHornerModTemperature_SI
                        arlGradHorner(iCountArray) = dGradHorner_SI
                        arlGradHornerMod(iCountArray) = dGradHorderMod_SI
                            
                        arlShellTemperature(iCountArray) = dShellTemperature_SI
                        arlAverageBHT(iCountArray) = dAverageBHT_SI
                        arlWaterDepth(iCountArray) = dWaterDepth
                        arlLoggersDepth(iCountArray) = dLoggersDepth
                        arlTemperature(iCountArray) = dTemperature_SI
                        
                        arlGradShell(iCountArray) = dGradShell_SI
                        arlAverageGrad(iCountArray) = dAverageGrad_SI
                        arlWHAuto(iCountArray) = lCurrentLoggingSuiteId
                        arlWMAuto(iCountArray) = lMudSelect
                        arlSuite(iCountArray) = lCurrentLoggingSuite
                        arlMudDate(iCountArray) = dMudDate

                        
                        GoTo exit_sub
                    End If
                    
                    ReDim sXArr(0)
                    ReDim sYArr(0)
                    nArr = 0
                    
                    'rs_BHT.MoveFirst
                    Set XHornerData = New XArrayDB
                    XHornerData.ReDim 0, rs_BHT.RecordCount - 1, 0, 5
                    
                    Do While Not rs_BHT.EOF
                       dMaxBHT = 0
                       dMaxBHTDepth = 0

                    
                       tx = IIf(IsNull(rs_BHT.Fields("Circ_Time").value), 0, _
                            cu.getX("Wireline_Mud_Table", "Circ_Time", rs_BHT.Fields("Circ_Time").value))
                            
                       lDateDiff = 0
                       If Not IsNull(rs_BHT.Fields("Date_Time_Circ_Stopped").value) _
                            And Not IsNull(rs_BHT.Fields("Date_Time_On_Bottom").value) _
                       Then
                            lDateDiff = (DateDiff("s", rs_BHT.Fields("Date_Time_Circ_Stopped").value, _
                                rs_BHT.Fields("Date_Time_On_Bottom").value)) / 3600
                       End If
                         
                       nArr = nArr + 1
                       ReDim Preserve sXArr(nArr - 1)
                       ReDim Preserve sYArr(nArr - 1)
                       
                       dMaxBHTDepth = IIf(IsNull(rs_BHT.Fields("MaxBHTDepth").value), 0, _
                              cu.getX("Wireline_Run_Table", "MaxBHTDepth", rs_BHT.Fields("MaxBHTDepth").value))
                       dMaxBHT = IIf(IsNull(rs_BHT.Fields("Max_BHT").value), 0, _
                              cu.getX("Wireline_Run_Table", "Max_BHT", rs_BHT.Fields("Max_BHT").value))
                       
                       If eGeothermalGradientOption = ggNormalTemperature Then
                            XHornerData.value(nArr - 1, 0) = dMaxBHTDepth 'IIf(IsNull(rs_BHT.Fields("MaxBHTDepth").value), 0, _
                                  'cu.getX("Wireline_Run_Table", "MaxBHTDepth", rs_BHT.Fields("MaxBHTDepth").value))
                            XHornerData.value(nArr - 1, 1) = dMaxBHT 'IIf(IsNull(rs_BHT.Fields("Max_BHT").value), 0, _
                                  'cu.getX("Wireline_Run_Table", "Max_BHT", rs_BHT.Fields("Max_BHT").value))
                            
                       ElseIf eGeothermalGradientOption = ggNormalizeTemperature Then
                            XHornerData.value(nArr - 1, 0) = lLoggersDepth
                            If dMaxBHT <> 0 Then
                                 If dMaxBHTDepth <> 0 Then
                                     XHornerData.value(nArr - 1, 1) = (dMaxBHT / dMaxBHTDepth) * lLoggersDepth
                                 Else
                                     XHornerData.value(nArr - 1, 1) = 0
                                 End If
                            Else
                               XHornerData.value(nArr - 1, 1) = 0
                            End If
                       
                       ElseIf eGeothermalGradientOption = ggCorrectionTemperature Then
                            XHornerData.value(nArr - 1, 0) = lLoggersDepth
                            If dMaxBHT <> 0 Then
                                 If dMaxBHTDepth <> 0 Then
                                     XHornerData.value(nArr - 1, 1) = ((dMaxBHT - lSeaBedTemp) / (dMaxBHTDepth - (lWaterDepth + lRigRT)) * (lLoggersDepth - dMaxBHTDepth)) + dMaxBHT '(dMaxBHT / dMaxBHTDepth) * lLoggersDepth
                                 Else
                                     XHornerData.value(nArr - 1, 1) = 0
                                 End If
                            Else
                               XHornerData.value(nArr - 1, 1) = 0
                            End If
                       End If
                       
                       sYArr(nArr - 1) = XHornerData.value(nArr - 1, 1)
                             
                       If tx > 0 And lDateDiff > 0 Then
                              XHornerData.value(nArr - 1, 4) = lDateDiff / (tx + lDateDiff)
                              sXArr(nArr - 1) = XHornerData.value(nArr - 1, 4) 'lDateDiff / (tx + lDateDiff)
                       End If
                       
                       
                       rs_BHT.MoveNext
                    Loop
                    
                    On Error Resume Next
                    
                    For iVar = LBound(sXArr) To UBound(sXArr)
                         sXArr(iVar) = Log(sXArr(iVar))
                    Next iVar
                      
                    sBHTHorner = Intercept(sYArr(), sXArr(), sSlope)
                    sBHTHornerMod = sBHTHorner * CORRECTION_FACTOR
                    sBHTShell = ShellCorrectedTemp(sYArr(0), strConnectionString)
                    sAverage = (sBHTHorner + sBHTHornerMod + sBHTShell) / 3
                    
                    
                    
                    
                    ReDim sYArr(1)
                    ReDim sXArr(1)
                
                    sXArr(0) = lWaterDepth
                    sXArr(1) = lLoggersDepth - lRigRT
                
                    sYArr(0) = lSeaBedTemp
                    sYArr(1) = sBHTHorner
                
                    'Use SI units
                    sXArr(0) = cu.storeY("Well_Table", "Water_Depth", sXArr(0))
                    sXArr(1) = cu.storeY("Well_Table", "Water_Depth", sXArr(1))
                    sYArr(0) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(0))
                    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))
                    
                    sIntercept = Intercept(sYArr(), sXArr(), sHornerGrad)
                    sHornerGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerGrad) ' rs_BHT.Fields("GeoGradient").value ' cu.getX("Wireline_Header_Table", "GeoGradient", sHornerGrad)
                    
                    sYArr(1) = sBHTHornerMod
                    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units
                    
                    sIntercept = Intercept(sYArr(), sXArr(), sHornerModGrad)
                    sHornerModGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sHornerModGrad)
                
                    sYArr(1) = sBHTShell
                    sYArr(1) = cu.storeY("Wireline_Run_Table", "Max_BHT", sYArr(1))   'Use SI units
                    
                    sIntercept = Intercept(sYArr(), sXArr(), sShellGrad)
                    sShellGrad = cu.getX("Wireline_Header_Table", "GeoGradient", sShellGrad)
                    
                    dWaterDepth = lWaterDepth
                    dLoggersDepth = lLoggersDepth - lRigRT
                    dHornerTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", sBHTHorner)
                    dHornerModTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", sBHTHornerMod)
                    dShellTemperature_SI = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", sBHTShell)
                    dGradHorner_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", sHornerGrad)
                    dGradHorderMod_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", sHornerModGrad)
                    dGradShell_SI = cu.storeY("Wireline_Header_Table", "GeoGradient", sShellGrad)
                    dAverageGrad_SI = (dGradHorner_SI + dGradHorderMod_SI + dGradShell_SI) / 3
                    dAverageBHT_SI = (dHornerTemperature_SI + dHornerModTemperature_SI + dShellTemperature_SI) / 3
                    
                    If Not bOnlyOnePoint Then
                        arlHornerTemperature(iCountArray) = dHornerTemperature_SI
                        arlHornerModTemperature(iCountArray) = dHornerModTemperature_SI
                        arlGradHorner(iCountArray) = dGradHorner_SI
                        arlGradHornerMod(iCountArray) = dGradHorderMod_SI
                        arlAverageBHT(iCountArray) = dAverageBHT_SI
                        arlAverageGrad(iCountArray) = dAverageGrad_SI
                        
                    Else
'                        arlHornerTemperature(iCountArray) = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", 0)
'                        arlHornerModTemperature(iCountArray) = cu.storeY("Wireline_Header_Table", "Sea_Bed_Temp", 0)
'                        arlGradHorner(iCountArray) = cu.storeY("Wireline_Header_Table", "GeoGradient", 0)
'                        arlGradHornerMod(iCountArray) = cu.storeY("Wireline_Header_Table", "GeoGradient", 0)

                        arlHornerTemperature(iCountArray) = Null
                        arlHornerModTemperature(iCountArray) = Null
                        arlGradHorner(iCountArray) = Null
                        arlGradHornerMod(iCountArray) = Null
                        arlAverageBHT(iCountArray) = Null
                        arlAverageGrad(iCountArray) = Null
                    End If
                    
                    arlShellTemperature(iCountArray) = dShellTemperature_SI
                    
                    arlWaterDepth(iCountArray) = dWaterDepth
                    arlLoggersDepth(iCountArray) = dLoggersDepth
                    arlTemperature(iCountArray) = dTemperature_SI
                    
                    arlGradShell(iCountArray) = dGradShell_SI
                    
                    arlWHAuto(iCountArray) = lCurrentLoggingSuiteId
                    arlWMAuto(iCountArray) = lMudSelect
                    arlSuite(iCountArray) = lCurrentLoggingSuite
                    arlMudDate(iCountArray) = dMudDate
                    
                    arlMessage(iCountArray) = ""
                    
exit_sub:
                    iCountArray = iCountArray + 1
                    
                    rs_MudSelect.MoveNext
                Next
            End If

            rs_Logging.MoveNext
        Next iCount
    End If
    

    parlHornerTemperature = arlHornerTemperature
    parlHornerModTemperature = arlHornerModTemperature
    parlShellTemperature = arlShellTemperature
    parlAverageBHT = arlAverageBHT
    parlWaterDepth = arlWaterDepth
    parlLoggersDepth = arlLoggersDepth
    parlTemperature = arlTemperature
    parlGradHorner = arlGradHorner
    parlGradHornerMod = arlGradHornerMod
    parlGradShell = arlGradShell
    parlAverageGrad = arlAverageGrad
    parlWHAuto = arlWHAuto
    parlWMAuto = arlWMAuto
    parlSuite = arlSuite
    parlMudDate = arlMudDate

    

    conn.Close
    Set rsWell = Nothing
    Set rs_Logging = Nothing
    Set rs_BHT = Nothing
    Set rs_MudSelect = Nothing
    Set rs_Count = Nothing
End Sub

'Private Function getUOMStringValue(ByVal p As UnitOptionEnum) As String
'    Select Case p
'        Case uoMetric
'            getUOMStringValue = "MetricUnits_Id"
'        Case uoImperial
'            getUOMStringValue = "ImperialUnits_Id"
'        Case uoAPI
'            getUOMStringValue = "API_Units_Id"
'        Case uoCustom
'            getUOMStringValue = "CustomUnits_Id"
'    End Select
'End Function

