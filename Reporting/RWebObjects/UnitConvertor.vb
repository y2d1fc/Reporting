Imports PDSISCalc

<CLSCompliant(True)>
Public Class UnitConvertor

    Public Sub New()
        'load the conversion tables

    End Sub


    Public Enum UnitMeasurmentType
        Internal
        Metric
        Imperial
        API
        Custom
    End Enum



    Public unitConversionLookupDictionary As New Dictionary(Of String, TableUnitConversion)
    Public unitDictionary As New Dictionary(Of Integer, TableLU_Unit)
    Public unitCategoryDictionary As New Dictionary(Of Integer, TableLU_Unit_Categories)
    Public unitConversionDictionary As New Dictionary(Of Integer, TablePos_Conv)

    Public Sub GetValue(ByVal lookupKey As String, ByVal sourceValue As Double, ByVal measurement As UnitMeasurmentType, ByRef newValue As Double)
        Dim lookup As TableUnitConversion = unitConversionLookupDictionary.Item(lookupKey.ToLower)


        Dim InputUnitItem As TableLU_Unit = unitDictionary.Item(lookup.InternalUnits_Id)

        Dim internalUOM_UnitID As Integer = InputUnitItem.Unit_Id
        Dim IsRefUnit As Boolean = InputUnitItem.SI_Flag

        'Get the factors
        Dim xPosConv As TablePos_Conv = unitConversionDictionary.Item(InputUnitItem.Unit_Id)



        'Get the OutputUnit
        Dim unit As TableLU_Unit = Nothing
        Select Case measurement
            Case UnitMeasurmentType.Internal
                unit = unitDictionary.Item(lookup.InternalUnits_Id)
            Case UnitMeasurmentType.Metric
                unit = unitDictionary.Item(lookup.MetricUnits_Id)
            Case UnitMeasurmentType.Imperial
                unit = unitDictionary.Item(lookup.ImperialUnits_Id)
            Case UnitMeasurmentType.API
                unit = unitDictionary.Item(lookup.API_Units_ID)
            Case UnitMeasurmentType.Custom
                unit = unitDictionary.Item(lookup.CustomUnits_ID)
        End Select

        Dim outputUOM_UnitID As Integer = unit.Unit_Id

        Dim yPosConv As TablePos_Conv = unitConversionDictionary.Item(unit.Unit_Id)


        If internalUOM_UnitID = 0 Then
            IsRefUnit = True
        End If


        'now do the calculations
        Dim workingValue As Double
        Dim factor_a As Double
        Dim factor_b As Double
        Dim factor_c As Double
        Dim factor_d As Double

        If IsRefUnit Then
            workingValue = sourceValue
        Else
            factor_a = xPosConv.factor_a
            factor_b = xPosConv.factor_b
            factor_c = xPosConv.factor_c
            factor_d = xPosConv.factor_d

            If sourceValue = 0 Then
                workingValue = factor_a / factor_c
            Else
                workingValue = (factor_a + factor_b * sourceValue) / (factor_c + factor_d * sourceValue)
            End If

        End If


        If outputUOM_UnitID = 0 Then
            newValue = workingValue
        Else
            factor_a = yPosConv.factor_a
            factor_b = yPosConv.factor_b
            factor_c = yPosConv.factor_c
            factor_d = yPosConv.factor_d

            If workingValue = 0 Then
                newValue = factor_a / -factor_b
            Else
                newValue = (factor_a - factor_c * workingValue) / (factor_d * workingValue - factor_b)
            End If
        End If



    End Sub

    Private Function getSurveyHeader(ByVal wellDefn As WellDefinition, ByVal repository As DataRepository) As DataTable
        Try
            Dim sql = <temp>
                       SELECT 
                            Dir_Survey_ID,
                            Survey_Name,
                            Survey_Date,
                            Definitive_Survey,
                            CL_for_DogLeg,
                            Vert_Sect_Plane
                        FROM Dir_Survey_Hdr
                        WHERE Well_ID = <%= BaseClass.SqlGUID(wellDefn.WellId) %>
                            AND Hole_ID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
                            AND Not Definitive_Survey = 0
                            AND Definitive_Survey IS NOT NULL
                      </temp>.Value

            Return repository.GetDataTable(sql)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Function

    Private Function getSurveyStation(ByVal definitiveID As String, ByVal repository As DataRepository) As DataTable
        Try
            Dim sql = <temp>
                        SELECT 
                            * 
                        FROM Dir_Survey_Station 
                        WHERE Dir_Survey_ID = <%= BaseClass.SqlGUID(definitiveID) %>
                            AND (Not Survey_Point_Type_ID = 'Int'
                            OR Survey_Point_Type_ID IS NULL)
                        ORDER BY Survey_Depth
                      </temp>.Value

            Return repository.GetDataTable(sql)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Function

    Public Function InterpolatePoint(ByVal dblDepth As Double, ByVal wellDefn As WellDefinition, ByVal rep As DataRepository) As cSurveyPoint
        Try
            'Dim oGlobal As PDSISCalc.cSurveyGlobals
            Dim oPointAbove As PDSISCalc.cSurveyPoint
            Dim oPointBelow As PDSISCalc.cSurveyPoint
            Dim oNewPoint As PDSISCalc.cSurveyPoint
            Dim oFunction As PDSISCalc.Functions

            Dim sDefinitiveID As String
            Dim dblVertSectionAzimuth As Double
            Dim dblDogLegDistance As Double
            Dim sngNorthingFactor As Single
            Dim newVal As Double = 0
            Dim dblDepthBase As Double = 0

            newVal = 0
            'rep.Convertor.GetValue("Well_Casing_TableTest_Depth", dblDepth, wellDefn.WellUomType, newVal)

            rep.Convertor.GetValue("Well_Casing_TableTest_Depth", dblDepth, UnitConvertor.UnitMeasurmentType.Metric, newVal)
            dblDepthBase = newVal

            Dim dtSHeader = getSurveyHeader(wellDefn, rep)
            oNewPoint = Nothing

            If dtSHeader.Rows.Count > 0 Then
                sDefinitiveID = dtSHeader.Rows(0).Item(dtSHeader.Columns("Dir_Survey_ID")).ToString
                If Not dtSHeader.Rows(0).Item(dtSHeader.Columns("Vert_Sect_Plane")) Is Nothing Then
                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_HdrVert_Sect_Plane", CDbl(dtSHeader.Rows(0).Item(dtSHeader.Columns("Vert_Sect_Plane"))), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_HdrVert_Sect_Plane", CDbl(dtSHeader.Rows(0).Item(dtSHeader.Columns("Vert_Sect_Plane"))), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    dblVertSectionAzimuth = newVal 'CDbl(dtSHeader.Rows(0).Item(dtSHeader.Columns("Vert_Sect_Plane")))
                End If
                If Not dtSHeader.Rows(0).Item(dtSHeader.Columns("CL_for_DogLeg")) Is Nothing Then
                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_HdrCL_for_DogLeg", CDbl(dtSHeader.Rows(0).Item(dtSHeader.Columns("CL_for_DogLeg"))), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_HdrCL_for_DogLeg", CDbl(dtSHeader.Rows(0).Item(dtSHeader.Columns("CL_for_DogLeg"))), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    dblDogLegDistance = newVal 'CDbl(dtSHeader.Rows(0).Item(dtSHeader.Columns("CL_for_DogLeg")))
                End If

                Dim dtSStation = getSurveyStation(sDefinitiveID, rep)
                'oGlobal = New PDSISCalc.cSurveyGlobals

                oPointAbove = New PDSISCalc.cSurveyPoint
                oPointBelow = New PDSISCalc.cSurveyPoint
                oNewPoint = New PDSISCalc.cSurveyPoint
                oFunction = New PDSISCalc.Functions
                oFunction.globals = New PDSISCalc.cSurveyGlobals

                With oFunction.globals
                    .SurveyMethod = 0
                    .VerticalSectionAzimuth = dblVertSectionAzimuth
                    .DogLegDistance = dblDogLegDistance
                    .DogLegUnit = 0

                    'Dim lbl As String = rep.Convertor.GetLabel("Dir_Survey_HdrCL_For_DogLeg", wellDefn.WellUomType)

                    Dim lbl As String = rep.Convertor.GetLabel("Dir_Survey_HdrCL_For_DogLeg", UnitConvertor.UnitMeasurmentType.Metric)
                    If lbl <> "m" Then
                        .DogLegUnit = 1
                        .DogLegDistance = 100
                    Else
                        .DogLegDistance = 30
                    End If

                End With

                Dim dtRow1 = dtSStation.Select("Survey_Depth >" & dblDepth)
                If dtRow1.Count > 0 Then
                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_StationSurvey_Depth", CDbl(dtRow1(0)("Survey_Depth").ToString), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_StationSurvey_Depth", CDbl(dtRow1(0)("Survey_Depth").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    oPointBelow.MeasuredDepth = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Survey_Depth")))

                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_StationInclination", CDbl(dtRow1(0)("Inclination").ToString), wellDefn.WellUomType, newVal)


                    rep.Convertor.GetValue("Dir_Survey_StationInclination", CDbl(dtRow1(0)("Inclination").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    oPointBelow.Inclination = CDbl(dtRow1(0)("Inclination").ToString) 'newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Inclination")))

                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow1(0)("Azimuth").ToString), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow1(0)("Azimuth").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    oPointBelow.Azimuth = CDbl(dtRow1(0)("Azimuth").ToString) ' newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Azimuth")))

                    If Not dtRow1(0)("TVDRT") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationTVDRT", CDbl(dtRow1(0)("TVDRT").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationTVDRT", CDbl(dtRow1(0)("TVDRT").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.TrueVerticalDepth = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("TVDRT")))
                    End If
                    If Not dtRow1(0)("Vert_Section") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationVert_Section", CDbl(dtRow1(0)("Vert_Section").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationVert_Section", CDbl(dtRow1(0)("Vert_Section").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.VerticalSection = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Vert_Section")))
                    End If
                    If Not dtRow1(0)("Local_Y") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationLocal_Y", CDbl(dtRow1(0)("Local_Y").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationLocal_Y", CDbl(dtRow1(0)("Local_Y").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.NorthSouth = newVal  'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Local_Y")))
                    End If
                    If Not dtRow1(0)("Local_X") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationLocal_X", CDbl(dtRow1(0)("Local_X").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationLocal_X", CDbl(dtRow1(0)("Local_X").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.EastWest = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Local_X")))
                    End If
                    If Not dtRow1(0)("Walk_Rate") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationWalk_Rate", CDbl(dtRow1(0)("Walk_Rate").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationWalk_Rate", CDbl(dtRow1(0)("Walk_Rate").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.TurnRate = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Walk_Rate")))
                    End If
                    If Not dtRow1(0)("Build_Rate") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationBuild_Rate", CDbl(dtRow1(0)("Build_Rate").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationBuild_Rate", CDbl(dtRow1(0)("Build_Rate").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.BuildRate = newVal ' CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Build_Rate")))
                    End If
                    If Not dtRow1(0)("DLS") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationDLS", CDbl(dtRow1(0)("DLS").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationDLS", CDbl(dtRow1(0)("DLS").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointBelow.DogLegSeverity = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("DLS")))
                    End If
                    If Not dtRow1(0)("UTM_Y") Is DBNull.Value Then
                        'newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationUTM_Y", CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("UTM_Y"))), wellDefn.WellUomType, newVal)
                        oPointBelow.Northing = CDbl(dtRow1(0)("UTM_Y").ToString)
                        If oPointBelow.Northing < 0 Then
                            oPointBelow.Northing = Math.Abs(oPointBelow.Northing)
                            sngNorthingFactor = -1
                        Else
                            sngNorthingFactor = 1
                        End If
                    End If
                    If Not dtRow1(0)("UTM_X") Is DBNull.Value Then
                        'newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationUTM_X", CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("UTM_X"))), wellDefn.WellUomType, newVal)
                        oPointBelow.Easting = CDbl(dtRow1(0)("UTM_X").ToString)
                    End If
                End If

                Dim dtRow2 = dtSStation.Select("Survey_Depth <" & dblDepth)
                Dim intRow As Integer = 0
                If dtRow2.Count > 0 Then
                    intRow = dtRow2.Count - 1
                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_StationSurvey_Depth", CDbl(dtRow2(intRow)("Survey_Depth").ToString), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_StationSurvey_Depth", CDbl(dtRow2(intRow)("Survey_Depth").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    oPointAbove.MeasuredDepth = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Survey_Depth")))

                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_StationInclination", CDbl(dtRow2(intRow)("Inclination").ToString), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_StationInclination", CDbl(dtRow2(intRow)("Inclination").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    oPointAbove.Inclination = CDbl(dtRow2(intRow)("Inclination").ToString) 'newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Inclination")))

                    newVal = 0
                    'rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow2(intRow)("Azimuth").ToString), wellDefn.WellUomType, newVal)

                    rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow2(intRow)("Azimuth").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                    oPointAbove.Azimuth = CDbl(dtRow2(intRow)("Azimuth").ToString) ' newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Azimuth")))

                    If Not dtRow2(intRow)("TVDRT") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationTVDRT", CDbl(dtRow2(intRow)("TVDRT").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationTVDRT", CDbl(dtRow2(intRow)("TVDRT").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.TrueVerticalDepth = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("TVDRT")))
                    End If
                    If Not dtRow2(intRow)("Vert_Section") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationVert_Section", CDbl(dtRow2(intRow)("Vert_Section").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationVert_Section", CDbl(dtRow2(intRow)("Vert_Section").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.VerticalSection = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Vert_Section")))
                    End If
                    If Not dtRow2(intRow)("Local_Y") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationLocal_Y", CDbl(dtRow2(intRow)("Local_Y").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationLocal_Y", CDbl(dtRow2(intRow)("Local_Y").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.NorthSouth = newVal  'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Local_Y")))
                    End If
                    If Not dtRow2(intRow)("Local_X") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationLocal_X", CDbl(dtRow2(intRow)("Local_X").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationLocal_X", CDbl(dtRow2(intRow)("Local_X").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.EastWest = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Local_X")))
                    End If
                    If Not dtRow2(intRow)("Walk_Rate") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationWalk_Rate", CDbl(dtRow2(intRow)("Walk_Rate").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationWalk_Rate", CDbl(dtRow2(intRow)("Walk_Rate").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.TurnRate = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Walk_Rate")))
                    End If
                    If Not dtRow2(intRow)("Build_Rate") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationBuild_Rate", CDbl(dtRow2(intRow)("Build_Rate").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationBuild_Rate", CDbl(dtRow2(intRow)("Build_Rate").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.BuildRate = newVal ' CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Build_Rate")))
                    End If
                    If Not dtRow2(intRow)("DLS") Is DBNull.Value Then
                        newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationDLS", CDbl(dtRow2(intRow)("DLS").ToString), wellDefn.WellUomType, newVal)

                        rep.Convertor.GetValue("Dir_Survey_StationDLS", CDbl(dtRow2(intRow)("DLS").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                        oPointAbove.DogLegSeverity = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("DLS")))
                    End If
                    If Not dtRow2(intRow)("UTM_Y") Is DBNull.Value Then
                        'newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationUTM_Y", CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("UTM_Y"))), wellDefn.WellUomType, newVal)
                        oPointAbove.Northing = CDbl(dtRow2(intRow)("UTM_Y").ToString)
                        If oPointAbove.Northing < 0 Then
                            oPointAbove.Northing = Math.Abs(oPointAbove.Northing)
                            sngNorthingFactor = -1
                        Else
                            sngNorthingFactor = 1
                        End If
                    End If
                    If Not dtRow2(intRow)("UTM_X") Is DBNull.Value Then
                        'newVal = 0
                        'rep.Convertor.GetValue("Dir_Survey_StationUTM_X", CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("UTM_X"))), wellDefn.WellUomType, newVal)
                        oPointAbove.Easting = CDbl(dtRow2(intRow)("UTM_X").ToString)
                    End If
                End If



                If oFunction.Interpolate(dblDepth, 0, oPointAbove, oPointBelow, oNewPoint) = 0 Then
                    'Dim internalUnitIDForInclination As Integer = rep.Convertor.GetInternalUnitID("Dir_Survey_StationInclination")
                    'Dim internalUnitIDForAzimuth As Integer = rep.Convertor.GetInternalUnitID("Dir_Survey_StationAzimuth")

                    oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
                    'If internalUnitIDForInclination = 983 Then
                    '    oNewPoint.Inclination = oNewPoint.Inclination * 0.0174533
                    'End If

                    'oNewPoint.Azimuth = oNewPoint.Azimuth * 0.0174533
                End If
            End If


            Return oNewPoint
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try


    End Function

    Public Function GetUnit(ByVal lookupKey As String, ByVal measurement As UnitMeasurmentType) As TableLU_Unit
        Dim lookup As TableUnitConversion = unitConversionLookupDictionary.Item(lookupKey.ToLower)

        'Get the OutputUnit
        Dim unit As TableLU_Unit = Nothing
        Select Case measurement
            Case UnitMeasurmentType.Internal
                unit = unitDictionary.Item(lookup.InternalUnits_Id)
            Case UnitMeasurmentType.Metric
                unit = unitDictionary.Item(lookup.MetricUnits_Id)
            Case UnitMeasurmentType.Imperial
                unit = unitDictionary.Item(lookup.ImperialUnits_Id)
            Case UnitMeasurmentType.API
                unit = unitDictionary.Item(lookup.API_Units_ID)
            Case UnitMeasurmentType.Custom
                unit = unitDictionary.Item(lookup.CustomUnits_ID)
        End Select

        Return unit

    End Function

    Public Function GetLabel(ByVal lookupKey As String, ByVal measurement As UnitMeasurmentType) As String
        Dim lookup As TableUnitConversion = unitConversionLookupDictionary.Item(lookupKey.ToLower)

        'Get the OutputUnit
        Dim unit As TableLU_Unit = Nothing
        Select Case measurement
            Case UnitMeasurmentType.Internal
                unit = unitDictionary.Item(lookup.InternalUnits_Id)
            Case UnitMeasurmentType.Metric
                unit = unitDictionary.Item(lookup.MetricUnits_Id)
            Case UnitMeasurmentType.Imperial
                unit = unitDictionary.Item(lookup.ImperialUnits_Id)
            Case UnitMeasurmentType.API
                unit = unitDictionary.Item(lookup.API_Units_ID)
            Case UnitMeasurmentType.Custom
                unit = unitDictionary.Item(lookup.CustomUnits_ID)
        End Select

        Return unit.Unit_Name

    End Function


    Public Function GetInternalUnitID(ByVal lookupKey As String) As Integer
        'lookup
        If unitConversionLookupDictionary.ContainsKey(lookupKey.ToLower) Then
            Dim lookup As TableUnitConversion = unitConversionLookupDictionary.Item(lookupKey.ToLower)
            If IsDBNull(lookup.InternalUnits_Id) Then
                Return 0
            Else
                Return lookup.InternalUnits_Id
            End If

        Else
            Return 0
        End If



    End Function




End Class





