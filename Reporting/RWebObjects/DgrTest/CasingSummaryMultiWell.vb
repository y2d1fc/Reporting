Imports System.Data.SqlClient
Imports PDSISCalc

Public Class CasingSummaryMultiWell
    Inherits BaseClass

#Region "Original Query"
    'Dim sql = <temp>
    '                    SELECT 
    '                        WellType,
    '                        WCAuto, 
    '                        Well_Casing_Table.HoleID, 
    '                        Well_Casing_Table.Seq, 
    '                        String AS 'Casing_String', 
    '                        Shoe, 
    '                        Weight, 
    '                        Casing_ID, 
    '                        Casing_OD, 
    '                        Hole_Size, 
    '                        Shoe_Depth_TVDRT, 
    '                        Casing_Grade, 
    '                        Casing_Thread, 
    '                        Hole_Depth, 
    '                        Hole_Depth_TVDRT, 
    '                        Integrity_Test, 
    '                        Test_Type_Code, 
    '                        Test_Depth, 
    '                        TestDateTime, 
    '                        CsgSetDateTime
    '                    FROM 
    '                        Well_Casing_Table, 
    '                        tblSidetrack 
    '                        LEFT OUTER JOIN LU_IntegrityCodeTable on Well_Casing_Table.Test_Type_Code = LU_IntegrityCodeTable.Sequence
    '                    WHERE 
    '                        tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
    '                        tblSidetrack.HoleID = Well_Casing_Table.HoleID AND 
    '                        ((Well_Casing_Table.Open_Hole IS NULL) OR (Well_Casing_Table.Open_Hole = 0)) 
    '                    ORDER BY 
    '                        ko_depth,
    '                        Well_Casing_Table.Seq
    '                  </temp>.Value
#End Region

    Private Function InterpolatePoint(ByVal dblDepth As Double, ByVal HoleID As String, ByVal rep As DataRepository) As cSurveyPoint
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

        Dim dtSHeader = getSurveyHeader(HoleID)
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

            Dim dtSStation = getSurveyStation(sDefinitiveID)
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
                oPointBelow.Inclination = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Inclination")))

                newVal = 0
                'rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow1(0)("Azimuth").ToString), wellDefn.WellUomType, newVal)

                rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow1(0)("Azimuth").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                oPointBelow.Azimuth = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Azimuth")))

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
                oPointAbove.Inclination = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Inclination")))

                newVal = 0
                'rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow2(intRow)("Azimuth").ToString), wellDefn.WellUomType, newVal)

                rep.Convertor.GetValue("Dir_Survey_StationAzimuth", CDbl(dtRow2(intRow)("Azimuth").ToString), UnitConvertor.UnitMeasurmentType.Metric, newVal)
                oPointAbove.Azimuth = newVal 'CDbl(dtSStation.Rows(0).Item(dtSStation.Columns("Azimuth")))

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
                oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
            End If
        End If


        Return oNewPoint

    End Function

    Private Function getSurveyHeader(ByVal HoleID As String) As DataTable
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
                        WHERE Hole_ID = <%= SqlGUID(HoleID) %>
                            AND Not Definitive_Survey = 0
                            AND Definitive_Survey IS NOT NULL
                      </temp>.Value

            Return Me.Repository.GetDataTable(sql)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Function

    Private Function getSurveyStation(ByVal definitiveID As String) As DataTable
        Try
            Dim sql = <temp>
                        SELECT 
                            * 
                        FROM Dir_Survey_Station 
                        WHERE Dir_Survey_ID = <%= SqlGUID(definitiveID) %>
                            AND (Not Survey_Point_Type_ID = 'Int'
                            OR Survey_Point_Type_ID IS NULL)
                        ORDER BY Survey_Depth
                      </temp>.Value

            Return Me.Repository.GetDataTable(SQL)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Function

    Public Sub New(ByVal rep As DataRepository)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)
        Try
            Dim wellObject As WellObject = rep.CurrentWell
            Dim plist As List(Of DatasetParameter)
            Dim sql As String
            plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
            RecordParameterList(plist)


            sql = <temp>
                       SELECT
                            tblSidetrack.HoleID As 'FilterKey',  
                            WellType,
                            Case tblSidetrack.Sidetrack When 0 Then  Well_Table.Well Else tblSidetrack.WellType end as WellName,
                            WCAuto, 
                            Well_Casing_Table.HoleID, 
                            Well_Casing_Table.Seq, 
                            String AS 'Casing_String', 
                            Shoe, 
                            Weight, 
                            Casing_ID, 
                            Casing_OD, 
                            Hole_Size, 
                            Shoe_Depth_TVDRT, 
                            Casing_Grade, 
                            Casing_Thread, 
                            Hole_Depth, 
                            Hole_Depth_TVDRT, 
                            Integrity_Test, 
                            Well_Casing_Table.Test_Type_Code, 
                            LU_IntegrityCodeTable.Test_Type,
                            Test_Depth, 
                            Test_Depth_TVDRT as Test_Depth_TVD,
                            TestDateTime, 
                            CsgSetDateTime
                        FROM 
                            Well_Casing_Table 
                            INNER JOIN tblSidetrack on Well_Casing_Table.HoleID = tblSidetrack.HoleID
                            INNER JOIN Well_Table ON Well_Table."Seq" = tblSidetrack."WellID" 
                            LEFT OUTER JOIN LU_IntegrityCodeTable on Well_Casing_Table.Test_Type_Code = LU_IntegrityCodeTable.Test_Type_Code
                        WHERE 
                            <%= createSQLFilter("tblSidetrack.HoleID") %>  AND 
                            ((Well_Casing_Table.Open_Hole IS NULL) OR (Well_Casing_Table.Open_Hole = 0)) 
                        ORDER BY 
                            WellType,
                            ko_depth,
                            Well_Casing_Table.Seq
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            'Set default report format if required
            SetReportFormat("Shoe", "0.0")
            SetReportFormat("Shoe_Depth_TVDRT", "0.0")

            'Dim DepthTVDList As New List(Of BaseProperty.ValueObject)
            'Dim CasingInfoPropList As New List(Of BaseProperty.ValueObject)
            'Dim sCasingInfo As String = String.Empty
            'Dim sShoe As Double = 0

            'If dt.Rows.Count > 0 Then
            '    For intI As Integer = 0 To dt.Rows.Count - 1
            '        Dim oNewPoint As PDSISCalc.cSurveyPoint
            '        If Not dt.Rows(intI).Item(dt.Columns("Test_Depth")) Is DBNull.Value Then
            '            oNewPoint = InterpolatePoint(CDbl(dt.Rows(intI).Item(dt.Columns("Test_Depth"))), dt.Rows(intI)("FilterKey").ToString(), rep)
            '            If Not oNewPoint Is Nothing Then
            '                DepthTVDList.Add(New BaseProperty.ValueObject(oNewPoint.TrueVerticalDepth, False, dt.Rows(intI)("FilterKey").ToString()))
            '            Else
            '                DepthTVDList.Add(New BaseProperty.ValueObject(DBNull.Value, True, dt.Rows(intI)("FilterKey").ToString()))
            '            End If
            '        Else
            '            DepthTVDList.Add(New BaseProperty.ValueObject(DBNull.Value, True, dt.Rows(intI)("FilterKey").ToString()))
            '        End If

            '        sCasingInfo = dt.Rows(intI).Item("Casing_String").ToString() & " @ "

            '        'Dim lbl As String = rep.Convertor.GetLabel("Well_Casing_TableShoe", wellDefn.WellUomType)
            '        Dim newVal As Double = 0
            '        If Not IsDBNull(dt.Rows(intI).Item("Shoe")) Then
            '            rep.Convertor.GetValue("Well_Casing_TableShoe", CDbl(dt.Rows(intI).Item("Shoe")), wellObject.WellDefn.WellUomType, newVal)
            '            sCasingInfo = sCasingInfo & String.Format("{0}{1} ", newVal.ToString("0.0"), "")
            '        Else
            '            sCasingInfo = sCasingInfo & String.Format("{0}{1} ", newVal.ToString("0.0"), "")
            '        End If

            '        CasingInfoPropList.Add(New BaseProperty.ValueObject(sCasingInfo, False, dt.Rows(intI)("FilterKey").ToString()))
            '    Next

            '    PropertyList.Add(New DoubleProperty("Test_Depth_TVD", "Test Depth TVD", Me, DepthTVDList))
            '    PropertyList.Add(New DoubleProperty("Casing_Info", "Casing Info", Me, CasingInfoPropList))


            '    SetReportFormat("Test_Depth_TVD", "0")
            '    SetKeyOverride("Test_Depth_TVD", BaseTableName & "Test_Depth")
            'End If

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "Seq"
                        bp.DisplayName = "Sequence"

                    Case "TestDateTime"
                        bp.DisplayName = "Integrity Test Date"

                    Case "CsgSetDateTime"
                        bp.DisplayName = "Casing Set Date"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Casing Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "CasingData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Casing_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "MultiWell"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the casing data multi well for a well"
        End Get
    End Property
End Class
