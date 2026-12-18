Imports RWebObjects.Conversion
Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class FormationTops
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, Optional ByVal userSet As Integer = 0)
        MyBase.New(rep)

        Try
            'TODO find out how the userSet is determined, settin to 1 for the moment
            Dim g_UserSet As Integer = 2

            If userSet > 0 Then
                g_UserSet = userSet
            End If

            Dim sql = <temp>
                        SELECT 
                            Well_Table.Rig_RT_above_Datum, 
                            tblSideTrack.WellID,
                            LU_Basins.Basin_Name, 
                            tblSideTrack.HoleID, 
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
                            LU_UserSet.UserSetName,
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
                            END AS 'Currency'
                        FROM
                            ((((((Well_Table
                            INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID)
                            INNER JOIN tblAdmin ON Well_Table.DataSourceID = tblAdmin.SiteID)
                            INNER JOIN Well_Formation_Tops_Table ON tblSideTrack.HoleID = Well_Formation_Tops_Table.HoleId)
                            INNER JOIN LU_Formations ON Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID)
                            INNER JOIN LU_Basins ON LU_Basins.BasinID = LU_Formations.BasinID)
                            INNER JOIN LU_UserSet ON Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID)
                        WHERE 
                            Well_Formation_Tops_Table.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            LU_UserSet.UserSetID = <%= g_UserSet %>
                        ORDER BY 
                            sidetrack,
                            welltype,
                            Well_Formation_Tops_Table.Seq
                      </temp>.Value

            Dim dataTable = Me.Repository.GetDataTable(sql)

            Me.AddStringProperty("Formation_Name", "Formation Name", dataTable)
            Me.AddStringProperty("Basin_Name", "Basin Name", dataTable)

            Me.AddDoubleProperty("Depth_Prognosis_MD", "Predicted Depth MD", dataTable)
            Me.AddDoubleProperty("Depth_Prognosis_TVD", "Predicted Depth TVD", dataTable)
            Me.AddDepthPrognosisTVDCalcProperty(dataTable, wellDefn)

            Me.AddDoubleProperty("Actual_Prognosis_MD", "Actual Depth MD", dataTable)
            Me.AddDoubleProperty("Actual_Prognosis_TVD", "Actual Depth TVD", dataTable)
            Me.AddActualPrognosisTVDCalcProperty(dataTable, wellDefn)

            Me.AddDoubleProperty("ThicknessMD", "Thickness MD", dataTable)
            Me.AddDoubleProperty("ThicknessTVT", "Thickness TVT", dataTable)

            Me.AddActualBottomDepthMDProperty(dataTable)
            Me.AddActualBottomDepthTVDProperty(dataTable)
            Me.AddActualBottomDepthTVDCalcProperty(dataTable, wellDefn)

            Me.AddStringProperty("Picks_Based_On", "Picks Based On", dataTable)

            Me.AddDiffTVTAbsProperty(dataTable)
            Me.AddDiffTVTCodeProperty(dataTable)
            Me.AddDiffTVTValueProperty(dataTable)
            Me.AddDiffTVTValueInverseProperty(dataTable)

            Me.AddStringProperty("Preferred_name", "Preferred Name", dataTable)
            Me.AddStringProperty("Old_name", "Old Name", dataTable)

            Me.AddStringProperty("age_min", "Age Min", dataTable)
            Me.AddStringProperty("age_max", "Age Max", dataTable)

            Me.AddStringProperty("parent_unit", "Parent Unit", dataTable)
            Me.AddStringProperty("Overlying_unit", "Overlying Unit", dataTable)
            Me.AddStringProperty("Underlying_unit", "Underlying Unit", dataTable)

            Me.AddStringProperty("Comments", "Comments", dataTable)
            Me.AddStringProperty("Status", "Status", dataTable)
            Me.AddStringProperty("Currency", "Currency", dataTable)

            'store the parent class name in the property
            For Each bp As BaseProperty In Me.PropertyList
                bp.ParentName = Me.InternalName
            Next
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub AddDepthPrognosisTVDCalcProperty(ByVal dataTable As DataTable, ByVal wellDefinition As WellDefinition)
        Dim propertyName = "Depth_Prognosis_TVD_Calc"
        Dim depthPrognosisTVDName = "Depth_Prognosis_TVD"
        Dim header = "Predicted Depth TVD" & wellDefinition.ElevationCode

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = CNDbl(row(depthPrognosisTVDName)) - wellDefinition.RigRtAboveDatum
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, header, Me, values))
        Me.SetLookupKey(propertyName, depthPrognosisTVDName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddActualPrognosisTVDCalcProperty(ByVal dataTable As DataTable, ByVal wellDefinition As WellDefinition)
        Dim propertyName = "Actual_Prognosis_TVD_Calc"
        Dim actualPrognosisName = "Actual_Prognosis_TVD"
        Dim header = "Actual Depth TVD" & wellDefinition.ElevationCode

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = CNDbl(row(actualPrognosisName)) - wellDefinition.RigRtAboveDatum
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, header, Me, values))
        Me.SetLookupKey(propertyName, actualPrognosisName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddActualBottomDepthMDProperty(ByVal dataTable As DataTable)
        Dim propertyName = "Actual_Bottom_Depth_MD"
        Dim actualPrognosisName = "Actual_Prognosis_MD"
        Dim thicknessName = "ThicknessMD"

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = CNDbl(row(actualPrognosisName)) + CNDbl(row(thicknessName))
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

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

        Me.PropertyList.Add(New DoubleProperty(propertyName, "Actual Bottom Depth TVD", Me, values))
        Me.SetLookupKey(propertyName, actualPrognosisName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddActualBottomDepthTVDCalcProperty(ByVal dataTable As DataTable, ByVal wellDefinition As WellDefinition)
        Dim propertyName = "Actual_Bottom_Depth_TVD_Calc"
        Dim header = "Actual Bottom Depth TVD" & wellDefinition.ElevationCode

        Dim actualPrognosisTVDColumn = dataTable.Columns("Actual_Prognosis_TVD")
        Dim thicknessTVTColumn = dataTable.Columns("ThicknessTVT")

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select actualPrognosisTVD = CNDbl(row(actualPrognosisTVDColumn)),
                            thicknessTVT = CNDbl(row(thicknessTVTColumn))
                     Select value = actualPrognosisTVD - wellDefinition.RigRtAboveDatum + thicknessTVT
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, header, Me, values))
        Me.SetLookupKey(propertyName, "Actual_Prognosis_TVD")
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddDiffTVTAbsProperty(ByVal dataTable As DataTable)
        Dim propertyName = "Diff_TVT_Abs"

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select depthPrognosisTVD = CNDbl(row("Depth_Prognosis_TVD")),
                            actualPrognosisTVD = CNDbl(row("Actual_Prognosis_TVD"))
                     Select value = Conversion.Abs(If(actualPrognosisTVD, depthPrognosisTVD))
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, "Difference TVT", Me, values))
        Me.SetKeyOverride(propertyName, Me.BaseTableName + "ThicknessMD")
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Sub AddDiffTVTCodeProperty(ByVal dataTable As DataTable)
        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select depthPrognosisTVD = CNDbl(row("Depth_Prognosis_TVD")),
                            actualPrognosisTVD = CNDbl(row("Actual_Prognosis_TVD"))
                     Select value = Me.GetDiffTVTCode(depthPrognosisTVD, actualPrognosisTVD)
                     Select New BaseProperty.ValueObject(value, value IsNot Nothing)
                     Into ToList()

        Me.PropertyList.Add(New StringProperty("Diff_TVT_Code", "Diff TVT Code", Me, values))
    End Sub

    Private Function GetDiffTVTCode(ByVal depth As Double?, ByVal actual As Double?) As String
        If depth.HasValue OrElse actual.HasValue Then
            If depth.GetValueOrDefault(0.0) > actual.GetValueOrDefault(0.0) Then
                Return "H"
            Else
                Return "L"
            End If
        Else
            Return Nothing
        End If
    End Function

    Private Sub AddDiffTVTValueProperty(ByVal dataTable As DataTable)
        Dim propertyName = "Diff_TVT_Value"

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select depthPrognosisTVD = CNDbl(row("Depth_Prognosis_TVD")),
                            actualPrognosisTVD = CNDbl(row("Actual_Prognosis_TVD"))
                     Select value = Me.GetDiffTVTValue(depthPrognosisTVD, actualPrognosisTVD)
                     Select New BaseProperty.ValueObject(value, Not value.HasValue)
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, "Diff TVT Value", Me, values))
        Me.SetKeyOverride(propertyName, Me.BaseTableName + "ThicknessMD")
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Private Function GetDiffTVTValue(ByVal depth As Double?, ByVal actual As Double?) As Double?
        If depth.HasValue OrElse actual.HasValue Then
            Return depth.GetValueOrDefault(0.0) - actual.GetValueOrDefault(0.0)
        Else
            Return Nothing
        End If
    End Function

    Private Sub AddDiffTVTValueInverseProperty(ByVal dataTable As DataTable)
        Dim propertyName = "Diff_TVT_Value_Inverse"

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
             Select depthPrognosisTVD = CNDbl(row("Depth_Prognosis_TVD")),
                    actualPrognosisTVD = CNDbl(row("Actual_Prognosis_TVD"))
             Select value = Me.GetDiffTVTValue(depthPrognosisTVD, actualPrognosisTVD)
             Select New BaseProperty.ValueObject(-value, Not value.HasValue)
             Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, "Diff TVT Value Inverse", Me, values))
        Me.SetKeyOverride(propertyName, Me.BaseTableName + "ThicknessMD")
        Me.SetReportFormat(propertyName, "0.0")
    End Sub


    '//ARS-20111205
    '//ARS-20120314 moved from DgrGasSummary
    Const cFORMATION_NAME As String = "Formation_Name"
    Const cACTUAL_PROGNOSIS_MD As String = "Actual_Prognosis_MD"
    Const cACTUAL_PROGNOSIS_TVD As String = "Actual_Prognosis_TVD"

    'Add YFC 20131114
    Const cTHICKNESSTVT As String = "ThicknessTVT"

    Private Function getUnsortedFormationTopsDatatable() As DataTable
        Dim bpFTFormationName As BaseProperty = GetProperty(cFORMATION_NAME)
        Dim bpFTActualPrognosisMD As BaseProperty = GetProperty(cACTUAL_PROGNOSIS_MD)
        Dim bpFTActualPrognosisTVD As BaseProperty = GetProperty(cACTUAL_PROGNOSIS_TVD)

        'Add YFC 20131114
        Dim bpFTThicknessTVT As BaseProperty = GetProperty(cTHICKNESSTVT)




        'TODO: sort the objFormTops based on Actual_Prognosis_MD first
        Dim dt As DataTable = New DataTable()
        dt.Columns.Add("Id", System.Type.GetType("System.Int32"))
        dt.Columns.Add(cFORMATION_NAME, System.Type.GetType("System.String"))
        dt.Columns.Add(cACTUAL_PROGNOSIS_MD, System.Type.GetType("System.Double"))
        dt.Columns.Add(cACTUAL_PROGNOSIS_TVD, System.Type.GetType("System.Double"))

        'Add YFC 20131114
        dt.Columns.Add(cTHICKNESSTVT, System.Type.GetType("System.Double"))

        For i As Integer = 0 To bpFTFormationName.Count - 1
            Dim dr As DataRow = dt.Rows.Add()
            dr("Id") = i
            dr(cFORMATION_NAME) = bpFTFormationName.BaseValues(i).BaseValue.ToString()
            dr(cACTUAL_PROGNOSIS_MD) = CType(bpFTActualPrognosisMD.BaseValues(i).BaseValue, Double)
            dr(cACTUAL_PROGNOSIS_TVD) = CType(bpFTActualPrognosisTVD.BaseValues(i).BaseValue, Double)

            'Add YFC 20131114
            dr(cTHICKNESSTVT) = CType(bpFTThicknessTVT.BaseValues(i).BaseValue, Double)
        Next
        Return dt
    End Function

    Public Function GetSortedFormationTopsTVDSSDataview() As DataView
        Dim dt As DataTable = getUnsortedFormationTopsDatatable()
        Dim dv As DataView = dt.DefaultView
        dv.Sort = "Actual_Prognosis_TVD asc"

        Return dv
    End Function

    Public Function GetSortedFormationTopsDataview() As DataView

        '//ARS-20120318 moved to getUnsortedFormationTopsDatatable
        'Dim bpFTFormationName As BaseProperty = GetProperty(cFORMATION_NAME)
        'Dim bpFTActualPrognosisMD As BaseProperty = GetProperty(cACTUAL_PROGNOSIS_MD)

        ''TODO: sort the objFormTops based on Actual_Prognosis_MD first
        'Dim dt As DataTable = New DataTable()
        'dt.Columns.Add("Id", System.Type.GetType("System.Int32"))
        'dt.Columns.Add(cFORMATION_NAME, System.Type.GetType("System.String"))
        'dt.Columns.Add(cACTUAL_PROGNOSIS_MD, System.Type.GetType("System.Double"))

        'For i As Integer = 0 To bpFTFormationName.Count - 1
        '    Dim dr As DataRow = dt.Rows.Add()
        '    dr("Id") = i
        '    dr(cFORMATION_NAME) = bpFTFormationName.BaseValues(i).BaseValue.ToString()
        '    dr(cACTUAL_PROGNOSIS_MD) = CType(bpFTActualPrognosisMD.BaseValues(i).BaseValue, Double)
        'Next

        Dim dt As DataTable = getUnsortedFormationTopsDatatable()
        Dim dv As DataView = dt.DefaultView
        dv.Sort = "Actual_Prognosis_MD asc"

        'For i As Integer = 0 To dv.Count - 1
        '    Debug.Print(dv(i)(2).ToString())
        'Next
        Return dv
    End Function

    '//ARS-20111205
    '//ARS-20120314 moved from DgrGasSummary
    Public Function GetFormationNameByTopDepth(ByVal sortedFormationTops As DataView, ByVal voTopDepth As ValueObject) As String

        Dim strReturn As String = ""

        For i As Integer = 0 To sortedFormationTops.Count - 1
            If CType(voTopDepth.BaseValue, Double) >= CType(sortedFormationTops(i)(cACTUAL_PROGNOSIS_MD), Double) Then
                strReturn = sortedFormationTops(i)(cFORMATION_NAME).ToString()
            End If
        Next

        Return strReturn
    End Function

    '//ARS-20120314
    Public Function GetFormationNameByTopDepth(ByVal voTopDepth As ValueObject) As String
        Dim sortedFormationTops As DataView = GetSortedFormationTopsDataview()
        Return GetFormationNameByTopDepth(sortedFormationTops, voTopDepth)
    End Function

    '//ARS-20120314
    Public Function GetFormationNameByTopDepthMDRT(ByVal voTopDepth As ValueObject,
                                               ByRef voFromDepthMDRT As ValueObject, ByRef voToDepthMDRT As ValueObject,
                                               ByRef voFromDepthTVD As ValueObject, ByRef voToDepthTVD As ValueObject, ByRef voThicknessTVT As ValueObject) As String
        Dim sortedFormationTops As DataView = GetSortedFormationTopsDataview()
        getFormationIntervalMDRT(voTopDepth, voFromDepthMDRT, voToDepthMDRT, voFromDepthTVD, voToDepthTVD, voThicknessTVT)
        Return GetFormationNameByTopDepth(sortedFormationTops, voTopDepth)
    End Function

    ''//ARS-20120314
    'Public Function GetFormationNameByTopDepthMDRT(ByVal voTopDepth As ValueObject,
    '                                           ByRef voFromDepthMDRT As ValueObject, ByRef voToDepthMDRT As ValueObject) As String
    '    Dim sortedFormationTops As DataView = GetSortedFormationTopsDataview()
    '    getFormationIntervalMDRT(voTopDepth, voFromDepthMDRT, voToDepthMDRT)
    '    Return GetFormationNameByTopDepth(sortedFormationTops, voTopDepth)
    'End Function

    '//ARS-20120314
    Public Function GetFormationNameByTopDepthTVDSS(ByVal voTopDepth As ValueObject,
                                               ByRef voFromDepthTVDSS As ValueObject, ByRef voToDepthTVDSS As ValueObject) As String
        Dim sortedFormationTops As DataView = GetSortedFormationTopsTVDSSDataview()
        getFormationIntervalTVDSS(voTopDepth, voFromDepthTVDSS, voToDepthTVDSS)
        Return GetFormationNameByTopDepth(sortedFormationTops, voTopDepth)
    End Function

    '//ARS-20120314
    Private Sub getFormationIntervalMDRT(ByVal voTopDepth As ValueObject, ByRef voFromDepth As ValueObject, ByRef voToDepth As ValueObject, ByRef voFromDepthTVD As ValueObject, ByRef voToDepthTVD As ValueObject, ByRef voThicknessTVT As ValueObject)
        'get formation interval of TopDepth
        Dim sortedFormationTops As DataView = GetSortedFormationTopsDataview()
        Dim strFrom As String = String.Empty
        Dim strTo As String = String.Empty
        Dim strReturn As String = String.Empty

        Dim dblTopDepth As Double = CType(voTopDepth.BaseValue, Double)
        Dim dblDepthMD As Double = 0
        Dim dblDepthMD2 As Double = 0

        'Add YFC 20131114
        Dim dblDepthMDTVD As Double = 0
        Dim dblDepthMD2TVD As Double = 0
        Dim dblThicknessTVT As Double = 0

        For i As Integer = 0 To sortedFormationTops.Count - 1

            dblDepthMD = CType(sortedFormationTops(i)(cACTUAL_PROGNOSIS_MD), Double)
            If i + 1 <= sortedFormationTops.Count - 1 Then
                dblDepthMD2 = CType(sortedFormationTops(i + 1)(cACTUAL_PROGNOSIS_MD), Double)
            End If

            'Add YFC 20131114
            dblDepthMDTVD = CType(sortedFormationTops(i)(cACTUAL_PROGNOSIS_TVD), Double)
            If i + 1 <= sortedFormationTops.Count - 1 Then
                dblDepthMD2TVD = CType(sortedFormationTops(i + 1)(cACTUAL_PROGNOSIS_TVD), Double)
            End If

            dblThicknessTVT = CType(sortedFormationTops(i)(cTHICKNESSTVT), Double)

            If dblTopDepth < dblDepthMD And i = 0 Then
                'strFrom = "Seabed"
                'strTo = dblDepthMD.ToString()
                voFromDepth.BaseValue = 0
                voToDepth.BaseValue = dblDepthMD

                'Add YFC 20131114
                voFromDepthTVD.BaseValue = 0
                voToDepthTVD.BaseValue = dblDepthMDTVD
                voThicknessTVT.BaseValue = dblDepthMDTVD ' dblThicknessTVT
                Exit For
            ElseIf dblTopDepth >= dblDepthMD And dblTopDepth < dblDepthMD2 Then
                'strFrom = dblDepthMD.ToString()
                'strTo = dblDepthMD2.ToString()
                voFromDepth.BaseValue = dblDepthMD
                voToDepth.BaseValue = dblDepthMD2

                'Add YFC 20131114
                voFromDepthTVD.BaseValue = dblDepthMDTVD
                voToDepthTVD.BaseValue = dblDepthMD2TVD
                voThicknessTVT.BaseValue = dblThicknessTVT
                Exit For
            ElseIf dblTopDepth >= dblDepthMD2 And i = sortedFormationTops.Count - 1 Then
                'strFrom = dblDepthMD.ToString()
                'strTo = "unlimited"
                voFromDepth.BaseValue = dblDepthMD2
                voToDepth.BaseValue = 0

                'Add YFC 20131114
                voFromDepthTVD.BaseValue = dblDepthMD2TVD
                voToDepthTVD.BaseValue = 0
                voThicknessTVT.BaseValue = dblThicknessTVT
                Exit For
            End If
        Next

    End Sub

    ''//ARS-20120314
    'Private Sub getFormationIntervalMDRT(ByVal voTopDepth As ValueObject, ByRef voFromDepth As ValueObject, ByRef voToDepth As ValueObject)
    '    'get formation interval of TopDepth
    '    Dim sortedFormationTops As DataView = GetSortedFormationTopsDataview()
    '    Dim strFrom As String = String.Empty
    '    Dim strTo As String = String.Empty
    '    Dim strReturn As String = String.Empty

    '    Dim dblTopDepth As Double = CType(voTopDepth.BaseValue, Double)
    '    Dim dblDepthMD As Double = 0
    '    Dim dblDepthMD2 As Double = 0

    '    For i As Integer = 0 To sortedFormationTops.Count - 1

    '        dblDepthMD = CType(sortedFormationTops(i)(cACTUAL_PROGNOSIS_MD), Double)
    '        If i + 1 <= sortedFormationTops.Count - 1 Then
    '            dblDepthMD2 = CType(sortedFormationTops(i + 1)(cACTUAL_PROGNOSIS_MD), Double)
    '        End If


    '        If dblTopDepth <= dblDepthMD And i = 0 Then
    '            'strFrom = "Seabed"
    '            'strTo = dblDepthMD.ToString()
    '            voFromDepth.BaseValue = 0
    '            voToDepth.BaseValue = dblDepthMD
    '            Exit For
    '        ElseIf dblTopDepth > dblDepthMD And dblTopDepth <= dblDepthMD2 Then
    '            'strFrom = dblDepthMD.ToString()
    '            'strTo = dblDepthMD2.ToString()
    '            voFromDepth.BaseValue = dblDepthMD
    '            voToDepth.BaseValue = dblDepthMD2
    '            Exit For
    '        ElseIf dblTopDepth > dblDepthMD2 And i = sortedFormationTops.Count - 1 Then
    '            'strFrom = dblDepthMD.ToString()
    '            'strTo = "unlimited"
    '            voFromDepth.BaseValue = dblDepthMD2
    '            voToDepth.BaseValue = 0
    '            Exit For
    '        End If
    '    Next

    'End Sub

    '//ARS-20120314
    Private Sub getFormationIntervalTVDSS(ByVal voTopDepth As ValueObject, ByRef voFromDepth As ValueObject, ByRef voToDepth As ValueObject)
        'get formation interval of TopDepth
        Dim sortedFormationTops As DataView = GetSortedFormationTopsTVDSSDataview()
        Dim strFrom As String = String.Empty
        Dim strTo As String = String.Empty
        Dim strReturn As String = String.Empty

        Dim dblTopDepth As Double = CType(voTopDepth.BaseValue, Double)
        Dim dblDepthMD As Double = 0
        Dim dblDepthMD2 As Double = 0

        For i As Integer = 0 To sortedFormationTops.Count - 1

            dblDepthMD = CType(sortedFormationTops(i)(cACTUAL_PROGNOSIS_TVD), Double)
            If i + 1 <= sortedFormationTops.Count - 1 Then
                dblDepthMD2 = CType(sortedFormationTops(i + 1)(cACTUAL_PROGNOSIS_TVD), Double)
            End If


            If dblTopDepth <= dblDepthMD And i = 0 Then
                'strFrom = "Seabed"
                'strTo = dblDepthMD.ToString()
                voFromDepth.BaseValue = 0
                voToDepth.BaseValue = dblDepthMD
                Exit For
            ElseIf dblTopDepth > dblDepthMD And dblTopDepth <= dblDepthMD2 Then
                'strFrom = dblDepthMD.ToString()
                'strTo = dblDepthMD2.ToString()
                voFromDepth.BaseValue = dblDepthMD
                voToDepth.BaseValue = dblDepthMD2
                Exit For
            ElseIf dblTopDepth > dblDepthMD2 And i = sortedFormationTops.Count - 1 Then
                'strFrom = dblDepthMD.ToString()
                'strTo = "unlimited"
                voFromDepth.BaseValue = dblDepthMD2
                voToDepth.BaseValue = 0
                Exit For
            End If
        Next

    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Formation Tops"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "FormationTops"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Formation_Tops_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Formations"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the formation tops for a well"
        End Get
    End Property

End Class
