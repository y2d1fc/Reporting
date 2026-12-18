Imports RWebObjects.Conversion
Imports System.Data.SqlClient

Public Class FormationTopsMultiWell
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository)
        MyBase.New(rep)

        Dim wellObject As WellObject = rep.CurrentWell
        Dim plist As List(Of DatasetParameter)
        Dim sql As String
        plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
        RecordParameterList(plist)

        
        Try
            Dim g_UserSet As Integer = 1

            sql = <temp>
                      SELECT 
                        Well_Formation_Tops_Table.HoleID as 'FilterKey', 
                        Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as WellName,
                        LU_UserSet.UserSetName,
                        Well_Table.Rig_RT_above_Datum, 
                        tblSideTrack.WellID,
                        LU_Basins.Basin_Name, 
                        tblSideTrack.WellType, 
                        tblAdmin.FormationThicknessTVT, 
                        Well_Formation_Tops_Table.Seq, 
                        Depth_Prognosis_MD,
                        Depth_Prognosis_TVD,
                        Well_Formation_Tops_Table.Actual_Prognosis_MD, 
                        Well_Formation_Tops_Table.Actual_Prognosis_TVD, 
                        Well_Formation_Tops_Table.ThicknessMD, 
                        Well_Formation_Tops_Table.ThicknessTVT, 
                        Well_Formation_Tops_Table.Comments, 
                        LU_Formations.Formation_Name, 
                        Picks_Based_On,
                        LU_Formations.Preferred_name,   
                        LU_Formations.Old_name, 
                        LU_Formations.age_min, 
                        LU_Formations.age_max, 
                        LU_Formations.parent_unit, 
                        LU_Formations.Overlying_unit, 
                        LU_Formations.Underlying_unit, 
                        LU_Formations.Comments, 
                        LU_Formations.Status, 
                        CASE ISNULL(LU_Formations.currency, '0') 
                            WHEN '0' THEN 'No' 
                            ELSE 'Yes' 
                        END AS 'Currency',
                        LU_Well_Elevations.elevation_code as 'ElevationCodeActual',
                        LU_Well_Elevations.elevation_code as 'ElevationCodeDepth'
                      FROM 
                          ((((Well_Table Well_Table INNER JOIN tblSideTrack tblSideTrack ON
                              Well_Table.Seq = tblSideTrack.WellID)
                            INNER JOIN tblAdmin tblAdmin ON
                              Well_Table.DataSourceID = tblAdmin.SiteID)
                            INNER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON
                              tblSideTrack.HoleID = Well_Formation_Tops_Table.HoleId)
                            INNER JOIN LU_Formations LU_Formations ON
                              Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID)
                            INNER JOIN LU_Basins on LU_Basins.BasinID = LU_Formations.BasinID 
                            INNER JOIN LU_UserSet LU_UserSet ON
                              Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID
                            LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto
                      WHERE 
                          <%= createSQLFilter("Well_Formation_Tops_Table.HoleID") %> 
                          AND LU_UserSet.UserSetID = <%= g_UserSet %>
                      ORDER by sidetrack,welltype,Well_Formation_Tops_Table.Seq 
                  </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            Dim defaultActual_Prognosis_TVDProperty = Me.GenerateCustomDoubleProperty("Actual_Prognosis_TVD", "Actual Depth TVD", dt)

            'ADD default Filter
            Dim filterPropertyList2 As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = defaultActual_Prognosis_TVDProperty
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList2.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next
            Next
            'PropertyList.Add(New StringProperty("WellType", "WellType", Me, filterPropertyList2))
            PropertyList.Add(New StringProperty("WellName", "Well", Me, filterPropertyList2))

            Me.AddFilteredStringProperty("UserSetName", "User Set", dt)

            Me.AddFilteredStringProperty("Formation_Name", "Formation Name", dt)
            Me.AddFilteredStringProperty("Basin_Name", "Basin Name", dt)


            Me.AddFilteredDoubleProperty("Depth_Prognosis_MD", "Predicted Depth MD", dt)
            Me.AddFilteredDoubleProperty("Depth_Prognosis_TVD", "Predicted Depth TVD", dt)

            Dim depthtvdHeader = "Predicted Depth TVD" & wellObject.WellDefn.ElevationCode
            Dim depthTVDElevationValues As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) Then
                        Dim calcVal As Double = (CDbl(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) - wellObject.WellDefn.RigRtAboveDatum)
                        depthTVDElevationValues.Add(New BaseProperty.ValueObject(calcVal, False, lsi.BaseValues(i).BaseKey))
                    Else
                        depthTVDElevationValues.Add(New BaseProperty.ValueObject(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD")), True, lsi.BaseValues(i).BaseKey))
                    End If
                Next
            End If
            PropertyList.Add(New DoubleProperty("Depth_Prognosis_TVD_Calc", depthtvdHeader, Me, depthTVDElevationValues))
            SetLookupKey("Depth_Prognosis_TVD_Calc", "Depth_Prognosis_TVD")
            SetReportFormat("Depth_Prognosis_TVD_Calc", "0.0")

            Me.AddFilteredDoubleProperty("Actual_Prognosis_MD", "Actual Depth MD", dt)

            PropertyList.Add(defaultActual_Prognosis_TVDProperty)
            SetLookupKey("Actual_Prognosis_TVD")
            SetReportFormat("Actual_Prognosis_TVD", "0.0")

            Dim tvdHeader = "Actual Depth TVD" & wellObject.WellDefn.ElevationCode
            Dim TVDElevationValues As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                        Dim calcVal As Double = (CDbl(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) - wellObject.WellDefn.RigRtAboveDatum)
                        TVDElevationValues.Add(New BaseProperty.ValueObject(calcVal, False, lsi.BaseValues(i).BaseKey))
                    Else
                        TVDElevationValues.Add(New BaseProperty.ValueObject(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD")), True, lsi.BaseValues(i).BaseKey))
                    End If
                Next
            End If
            PropertyList.Add(New DoubleProperty("Actual_Prognosis_TVD_Calc", tvdHeader, Me, TVDElevationValues))
            SetLookupKey("Actual_Prognosis_TVD_Calc", "Actual_Prognosis_TVD")
            SetReportFormat("Actual_Prognosis_TVD_Calc", "0.0")

            Me.AddThicknessMDProperty(dt)
            Me.AddThicknessTVTProperty(dt)
            Me.AddActualBottomDepthMDProperty(dt)
            Me.AddActualBottomDepthTVDProperty(dt)
            Me.AddActualBottomDepthTVDCalcProperty(dt, wellObject.WellDefn)

            Me.AddFilteredStringProperty("Picks_Based_On", "Picks Based On", dt)

            'Custom property
            Dim DiffTValues_abs As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim diffTVDStr As String = String.Empty
                    If IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) OrElse IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                        DiffTValues_abs.Add(New BaseProperty.ValueObject(0, True, lsi.BaseValues(i).BaseKey))
                    Else
                        Dim diffTVD As Double = 0
                        If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) Then
                            diffTVD = Math.Abs(CDbl(dt.Rows(i).Item("Depth_Prognosis_TVD")))
                        End If
                        If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                            diffTVD = Math.Abs(diffTVD - CDbl(dt.Rows(i).Item("Actual_Prognosis_TVD")))
                        End If


                        DiffTValues_abs.Add(New BaseProperty.ValueObject(diffTVD, False, lsi.BaseValues(i).BaseKey))
                    End If
                Next
            End If

            PropertyList.Add(New DoubleProperty("Diff_TVT_Abs", "Difference TVT", Me, DiffTValues_abs))
            SetKeyOverride("Diff_TVT_Abs", BaseTableName + "ThicknessMD")
            SetReportFormat("Diff_TVT_Abs", "0.0")


            'Custom property
            Dim DiffTValues_code As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim diffTVDStr As String = String.Empty
                    If IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) OrElse IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                        DiffTValues_code.Add(New BaseProperty.ValueObject(diffTVDStr, False, lsi.BaseValues(i).BaseKey))
                    Else
                        Dim diffTVD As Double = 0
                        If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) Then
                            diffTVD = CDbl(dt.Rows(i).Item("Depth_Prognosis_TVD"))
                        End If
                        If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                            diffTVD = diffTVD - CDbl(dt.Rows(i).Item("Actual_Prognosis_TVD"))
                        End If

                        If diffTVD > 0 Then
                            diffTVDStr = "H"
                        Else
                            diffTVDStr = "L"
                        End If
                        DiffTValues_code.Add(New BaseProperty.ValueObject(diffTVDStr, False, lsi.BaseValues(i).BaseKey))
                    End If
                Next
            End If

            PropertyList.Add(New StringProperty("Diff_TVT_Code", "Diff TVT Code", Me, DiffTValues_code))

            'Custom property
            Dim DiffTValues_val As New List(Of BaseProperty.ValueObject)
            Dim DiffTValues_val_inverse As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim diffTVDStr As String = String.Empty
                    If IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) OrElse IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                        DiffTValues_val.Add(New BaseProperty.ValueObject(0, True, lsi.BaseValues(i).BaseKey))
                        DiffTValues_val_inverse.Add(New BaseProperty.ValueObject(0, True, lsi.BaseValues(i).BaseKey))
                    Else
                        Dim diffTVD As Double = 0
                        If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Depth_Prognosis_TVD"))) Then
                            diffTVD = CDbl(dt.Rows(i).Item("Depth_Prognosis_TVD"))
                        End If
                        If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                            diffTVD = diffTVD - CDbl(dt.Rows(i).Item("Actual_Prognosis_TVD"))
                        End If


                        DiffTValues_val.Add(New BaseProperty.ValueObject(diffTVD, False, lsi.BaseValues(i).BaseKey))
                        DiffTValues_val_inverse.Add(New BaseProperty.ValueObject(0 - diffTVD, False, lsi.BaseValues(i).BaseKey))
                    End If
                Next
            End If

            PropertyList.Add(New DoubleProperty("Diff_TVT_Value", "Diff TVT Value", Me, DiffTValues_val))
            SetKeyOverride("Diff_TVT_Value", BaseTableName + "ThicknessMD")
            SetReportFormat("Diff_TVT_Value", "0.0")

            PropertyList.Add(New DoubleProperty("Diff_TVT_Value_Inverse", "Diff TVT Value Inverse", Me, DiffTValues_val_inverse))
            SetKeyOverride("Diff_TVT_Value_Inverse", BaseTableName + "ThicknessMD")
            SetReportFormat("Diff_TVT_Value_Inverse", "0.0")

            '1706
            Me.AddFilteredStringProperty("Preferred_name", "Preferred Name", dt)
            Me.AddFilteredStringProperty("Old_name", "Old Name", dt)
            Me.AddFilteredStringProperty("age_min", "Age Min", dt)
            Me.AddFilteredStringProperty("age_max", "Age Max", dt)
            Me.AddFilteredStringProperty("parent_unit", "Parent Unit", dt)
            Me.AddFilteredStringProperty("Overlying_unit", "Overlying Unit", dt)
            Me.AddFilteredStringProperty("Underlying_unit", "Underlying Unit", dt)
            Me.AddFilteredStringProperty("Comments", "Comments", dt)
            Me.AddFilteredStringProperty("Status", "Status", dt)
            Me.AddFilteredStringProperty("Currency", "Currency", dt)
            Me.AddFilteredStringProperty("ElevationCodeActual", "Elevation Code Actual", dt)
            Me.AddFilteredStringProperty("ElevationCodeDepth", "Elevation Code Depth", dt)


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub AddThicknessMDProperty(ByVal dataTable As DataTable)
        Dim thicknessMDs = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                           Select value = row(dataTable.Columns("ThicknessMD"))
                           Select New BaseProperty.ValueObject(value, IsDBNull(value))
                           Into ToList()

        '//ARS-20120208
        Dim filterKey = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                           Select value = row(dataTable.Columns("FilterKey"))
                           Select New BaseProperty.ValueObject(value, IsDBNull(value))
                           Into ToList()

        For i As Integer = 0 To thicknessMDs.Count - 1
            Dim voThicknessMDs As BaseProperty.ValueObject = DirectCast(thicknessMDs(i), BaseProperty.ValueObject)
            Dim voFilterKey As BaseProperty.ValueObject = DirectCast(filterKey(i), BaseProperty.ValueObject)
            voThicknessMDs.BaseKey = voFilterKey.BaseValue.ToString()
        Next
        '//end of ARS-20120208

        Me.PropertyList.Add(New DoubleProperty("ThicknessMD", "Thickness MD", Me, thicknessMDs))
        Me.SetLookupKey("ThicknessMD")
        Me.SetReportFormat("ThicknessMD", "0.0")
    End Sub

    Private Sub AddThicknessTVTProperty(ByVal dataTable As DataTable)
        Dim thicknessTVTs = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                            Select value = row(dataTable.Columns("ThicknessTVT"))
                            Select New BaseProperty.ValueObject(value, IsDBNull(value))
                            Into ToList()
        '//ARS-20120208
        Dim filterKey = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                                   Select value = row(dataTable.Columns("FilterKey"))
                                   Select New BaseProperty.ValueObject(value, IsDBNull(value))
                                   Into ToList()

        For i As Integer = 0 To thicknessTVTs.Count - 1
            Dim voThicknessMDs As BaseProperty.ValueObject = DirectCast(thicknessTVTs(i), BaseProperty.ValueObject)
            Dim voFilterKey As BaseProperty.ValueObject = DirectCast(filterKey(i), BaseProperty.ValueObject)
            voThicknessMDs.BaseKey = voFilterKey.BaseValue.ToString()
        Next
        '//end of ARS-20120208

        Me.PropertyList.Add(New DoubleProperty("ThicknessTVT", "Thickness TVT", Me, thicknessTVTs))
        Me.SetLookupKey("ThicknessTVT")
        Me.SetReportFormat("ThicknessTVT", "0.0")
    End Sub

    Private Sub AddActualBottomDepthMDProperty(ByVal dataTable As DataTable)
        Dim propertyName = "Actual_Bottom_Depth_MD"
        Dim actualPrognosisName = "Actual_Prognosis_MD"
        Dim thicknessName = "ThicknessMD"

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = CNDbl(row(actualPrognosisName)) + CNDbl(row(thicknessName))
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()
        '//ARS-20120208
        Dim filterKey = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                   Select value = row(dataTable.Columns("FilterKey"))
                   Select New BaseProperty.ValueObject(value, IsDBNull(value))
                   Into ToList()

        For i As Integer = 0 To values.Count - 1
            Dim voThicknessMDs As BaseProperty.ValueObject = DirectCast(values(i), BaseProperty.ValueObject)
            Dim voFilterKey As BaseProperty.ValueObject = DirectCast(filterKey(i), BaseProperty.ValueObject)
            voThicknessMDs.BaseKey = voFilterKey.BaseValue.ToString()
        Next
        '//end of ARS-20120208

        Me.PropertyList.Add(New DoubleProperty(propertyName, "Actual Bottom Depth MD", Me, values))
        Me.SetLookupKey(propertyName, actualPrognosisName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddActualBottomDepthTVDProperty(ByVal dataTable As DataTable)
        Dim propertyName = "Actual_Bottom_Depth_TVD"
        Dim actualPrognosisName = "Actual_Prognosis_TVD"
        Dim thicknessName = "ThicknessTVT"

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = CNDbl(row(actualPrognosisName)) + CNDbl(row(thicknessName))
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

        '//ARS-20120208
        Dim filterKey = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
           Select value = row(dataTable.Columns("FilterKey"))
           Select New BaseProperty.ValueObject(value, IsDBNull(value))
           Into ToList()

        For i As Integer = 0 To values.Count - 1
            Dim voThicknessMDs As BaseProperty.ValueObject = DirectCast(values(i), BaseProperty.ValueObject)
            Dim voFilterKey As BaseProperty.ValueObject = DirectCast(filterKey(i), BaseProperty.ValueObject)
            voThicknessMDs.BaseKey = voFilterKey.BaseValue.ToString()
        Next
        '//end of ARS-20120208

        Me.PropertyList.Add(New DoubleProperty(propertyName, "Actual Bottom Depth TVD", Me, values))
        Me.SetLookupKey(propertyName, actualPrognosisName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddActualBottomDepthTVDCalcProperty(ByVal dataTable As DataTable, ByVal wellDefn As WellDefinition)
        Dim actualBottomDepthTVDCalcHeader = "Actual Bottom Depth TVD" & wellDefn.ElevationCode

        Dim actualPrognosisTVDColumn = dataTable.Columns("Actual_Prognosis_TVD")
        Dim thicknessTVTColumn = dataTable.Columns("ThicknessTVT")

        Dim actualBottomDepthTVDCalcs = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                                        Let actualPrognosisTVD = CNDbl(row(actualPrognosisTVDColumn))
                                        Let thicknessTVT = CNDbl(row(thicknessTVTColumn))
                                        Select value = actualPrognosisTVD - wellDefn.RigRtAboveDatum + thicknessTVT
                                        Select New BaseProperty.ValueObject(value, Not value.HasValue)
                                        Into ToList()
        '//ARS-20120208
        Dim filterKey = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
           Select value = row(dataTable.Columns("FilterKey"))
           Select New BaseProperty.ValueObject(value, IsDBNull(value))
           Into ToList()

        For i As Integer = 0 To actualBottomDepthTVDCalcs.Count - 1
            Dim voThicknessMDs As BaseProperty.ValueObject = DirectCast(actualBottomDepthTVDCalcs(i), BaseProperty.ValueObject)
            Dim voFilterKey As BaseProperty.ValueObject = DirectCast(filterKey(i), BaseProperty.ValueObject)
            voThicknessMDs.BaseKey = voFilterKey.BaseValue.ToString()
        Next
        '//end of ARS-20120208

        Me.PropertyList.Add(New DoubleProperty("Actual_Bottom_Depth_TVD_Calc", actualBottomDepthTVDCalcHeader, Me, actualBottomDepthTVDCalcs))
        SetLookupKey("Actual_Bottom_Depth_TVD_Calc", "Actual_Prognosis_TVD")
        SetReportFormat("Actual_Bottom_Depth_TVD_Calc", "0.0")
    End Sub

    'Public Overrides ReadOnly Property Lable() As String
    '    Get
    '        Return "Formation Tops"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property InternalName() As String
    '    Get
    '        Return "FormationTops"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property BaseTableName() As String
    '    Get
    '        Return "Well_Formation_Tops_Table"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Category() As String
    '    Get
    '        Return "MultiWells"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Description() As String
    '    Get
    '        Return "Contains the formation tops multi well for a well"
    '    End Get
    'End Property

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Formation Tops"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "Formation"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Formation_Tops_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "MultiWells"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline formation tops multi well for a well"
        End Get
    End Property
End Class
