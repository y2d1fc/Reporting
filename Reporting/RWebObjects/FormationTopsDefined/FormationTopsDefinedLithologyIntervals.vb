Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class FormationTopsDefinedLithologyIntervals
    Inherits BaseClass

    Private _bitRecordCache As BitRecord
    Private objFormationTops As FormationTops
    Private _userSet As Integer
    Private _userSetName As String



    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter), ByVal dtWellsite As DataTable, ByVal bitRecordCache As BitRecord)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)
        _bitRecordCache = bitRecordCache

        ''//ARS-20120314
        'objFormationTops = New FormationTops(rep, wellDefn, userSet)
        '_userSet = userSet
        '_userSetName = userSetName

        Try
            'Ensure to set the filterKey for parameterised datasets

            '//ARS-20120314
            'add fields: FormationName, FormationIntervalMDRT, FormationIntervalTVDSS, Thickness
            Dim sql = <temp>
                        select distinct ee.UserSetId as 'FilterKey', 
		                        bb.Report_Date, 
                                aa.Top_Depth, 
                                aa.Bottom_Depth, 
                                aa.ROP_Min, 
                                aa.ROP_Max, 
                                aa.ROP_Average, 
                                aa.Top_Depth_TVD, 
		                        aa.Bottom_Depth_TVD,
                                aa.MRAuto 
                        from Interval_Table aa 
	                        inner join Morning_Report_Table bb on aa.mrauto = bb.mrauto
	                        inner join Well_Formation_Tops_Table cc on bb.holeid = cc.holeid
	                        inner join LU_Formations dd on cc.FormationID = dd.FormationID 
	                        inner join LU_UserSet ee on cc.UserSetID = ee.UserSetID
                        where  
                            bb.holeid = <%= SqlGUID(wellDefn.HoleId) %>
                            and <%= createSQLFilter("ee.UserSetID") %>
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateFormationsIntervalDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)
            SetReportFormat("Top_Depth", "0.0")
            SetReportFormat("Bottom_Depth", "0.0")
            SetReportFormat("ROP_Min", "0.0")
            SetReportFormat("ROP_Max", "0.0")
            SetReportFormat("ROP_Average", "0.0")
            SetReportFormat("Top_Depth_TVD", "0.0")
            SetReportFormat("Bottom_Depth_TVD", "0.0")


            'Custom properties
            Dim topDepth As BaseProperty = GetProperty("Top_Depth")
            Dim bottomDepth As BaseProperty = GetProperty("Bottom_Depth")
            Dim topDepthTVDSS As BaseProperty = GetProperty("Top_Depth_TVD")
            Dim bottomDepthTVDSS As BaseProperty = GetProperty("Bottom_Depth_TVD")
            Dim ropMin As BaseProperty = GetProperty("ROP_Min")
            Dim ropMax As BaseProperty = GetProperty("ROP_Max")
            Dim mRAuto As BaseProperty = GetProperty("MRAuto")


            Dim intervalPropList As New List(Of BaseProperty.ValueObject)
            Dim intervalTVDSSPropList As New List(Of BaseProperty.ValueObject)
            Dim intervalTVD_elevationCodePropList As New List(Of BaseProperty.ValueObject)
            Dim ropRangePropList As New List(Of BaseProperty.ValueObject)

            Dim descriptionPropList As New List(Of BaseProperty.ValueObject)
            Dim commentPropList As New List(Of BaseProperty.ValueObject)


            Dim tgMaxPropList As New List(Of BaseProperty.ValueObject)
            Dim tgMinPropList As New List(Of BaseProperty.ValueObject)
            Dim tgAvgPropList As New List(Of BaseProperty.ValueObject)

            Dim dblTgAvg As Double
            Dim dblTgMin As Double
            Dim dblTgMax As Double




            Dim bitMakerPropList As New List(Of BaseProperty.ValueObject)
            Dim bitNamePropList As New List(Of BaseProperty.ValueObject)
            Dim bitSizePropList As New List(Of BaseProperty.ValueObject)


            '//ARS-20120314 add custom properties
            Dim formationNamePropList As New List(Of BaseProperty.ValueObject)
            Dim formationFromDepthMDRTPropList As New List(Of BaseProperty.ValueObject)
            Dim formationToDepthMDRTPropList As New List(Of BaseProperty.ValueObject)
            Dim formationFromDepthTVDSSPropList As New List(Of BaseProperty.ValueObject)
            Dim formationToDepthTVDSSPropList As New List(Of BaseProperty.ValueObject)
            Dim thicknessTVDSSPropList As New List(Of BaseProperty.ValueObject)
            '//end of ARS-20120314

            Dim sQuery As String
            Const lebihBesarAtauSamaDengan = ">="
            Const lebihKecilAtauSamaDengan = "<="

            If dt.Rows.Count > 0 Then
                Dim lbl As String = rep.Convertor.GetLabel("Interval_TableTop_Depth", wellDefn.WellUomType)
                Dim roplbl As String = rep.Convertor.GetLabel("Interval_TableROP_Min", wellDefn.WellUomType)
                For i As Integer = 0 To dt.Rows.Count - 1
                    sQuery = <temp>
                        SELECT 
                            Descriptions, 
                            Comments
                        FROM 
                            Interval_Table 
                            INNER JOIN Morning_Report_Table ON Morning_Report_Table.MRAuto = Interval_Table.MRAuto 
                        WHERE 
                            Interval_Table.MRAuto = '<%= mRAuto.BaseValues(i).BaseValue %>'
                      </temp>.Value

                    Dim intervalDesc = Me.Repository.GetDataTable(sQuery)
                    Dim desc As String = String.Empty
                    Dim comm As String = String.Empty
                    If intervalDesc.Rows.Count > 0 Then
                        If Not IsDBNull(intervalDesc.Rows(0).Item(intervalDesc.Columns("Descriptions"))) Then
                            desc = CStr(intervalDesc.Rows(0).Item(intervalDesc.Columns("Descriptions")))
                        Else
                            desc = Nothing
                        End If

                        If Not IsDBNull(intervalDesc.Rows(0).Item(intervalDesc.Columns("Comments"))) Then
                            comm = CStr(intervalDesc.Rows(0).Item(intervalDesc.Columns("Comments")))
                        Else
                            comm = Nothing
                        End If
                    End If
                    descriptionPropList.Add(New BaseProperty.ValueObject(desc, False, topDepth.BaseValues(i).BaseKey))
                    commentPropList.Add(New BaseProperty.ValueObject(comm, False, topDepth.BaseValues(i).BaseKey))


                    Dim td As Double = 0
                    Dim bd As Double = 0
                    If Not topDepth.BaseValues(i).ValueIsNull Then
                        td = CDbl(topDepth.BaseValues(i).BaseValue)
                    End If
                    If Not bottomDepth.BaseValues(i).ValueIsNull Then
                        bd = CDbl(bottomDepth.BaseValues(i).BaseValue)
                    End If
                    Dim interval As String = String.Format("{0} to {1} {2} MDRT", td.ToString("0.0"), bd.ToString("0.0"), lbl)
                    intervalPropList.Add(New BaseProperty.ValueObject(interval, False, topDepth.BaseValues(i).BaseKey))

                    sQuery = <temp>
                                Select Top 1 
                                    Total_Gas
                                    , MinGas
                                    , MaxGas 
                                From Gas_Table 
                                Where Gas_Top_Depth <%= lebihBesarAtauSamaDengan %><%= td %> And Gas_Bottom_Depth <%= lebihKecilAtauSamaDengan %><%= bd %> 
                                    And Gas_Type = 'BG' And MRAuto = '<%= mRAuto.BaseValues(i).BaseValue %>'
                                Order By Gas_Top_Depth Desc
                             </temp>.Value

                    Dim Gas = Me.Repository.GetDataTable(sQuery)
                    If Gas.Rows.Count > 0 Then
                        If Not IsDBNull(Gas.Rows(0).Item(Gas.Columns("Total_Gas"))) Then
                            dblTgAvg = CDbl(Gas.Rows(0).Item(Gas.Columns("Total_Gas")))
                        Else
                            dblTgAvg = Nothing
                        End If

                        If Not IsDBNull(Gas.Rows(0).Item(Gas.Columns("MinGas"))) Then
                            dblTgMin = CDbl(Gas.Rows(0).Item(Gas.Columns("MinGas")))
                        Else
                            dblTgMin = Nothing
                        End If

                        If Not IsDBNull(Gas.Rows(0).Item(Gas.Columns("MaxGas"))) Then
                            dblTgMax = CDbl(Gas.Rows(0).Item(Gas.Columns("MaxGas")))
                        Else
                            dblTgMax = Nothing
                        End If
                    End If

                    tgAvgPropList.Add(New BaseProperty.ValueObject(dblTgAvg, False, topDepth.BaseValues(i).BaseKey))
                    tgMinPropList.Add(New BaseProperty.ValueObject(dblTgMin, False, topDepth.BaseValues(i).BaseKey))
                    tgMaxPropList.Add(New BaseProperty.ValueObject(dblTgMax, False, topDepth.BaseValues(i).BaseKey))



                    Dim bitMaker As String = String.Empty
                    Dim bitName As String = String.Empty
                    Dim bitSize As Double = 0
                    getBitInformation(td, bd, bitMaker, bitName, bitSize)
                    bitMakerPropList.Add(New BaseProperty.ValueObject(bitMaker, False, topDepth.BaseValues(i).BaseKey))
                    bitNamePropList.Add(New BaseProperty.ValueObject(bitName, False, topDepth.BaseValues(i).BaseKey))
                    bitSizePropList.Add(New BaseProperty.ValueObject(bitSize, False, topDepth.BaseValues(i).BaseKey))


                    Dim tdTVDSS As Double = 0
                    Dim bdTVDSS As Double = 0

                    Dim intervalTVDSS As String = String.Empty
                    Dim intervalTVD_elevationCode As String = String.Empty
                    If Not topDepthTVDSS.BaseValues(i).ValueIsNull Then
                        tdTVDSS = CDbl(topDepthTVDSS.BaseValues(i).BaseValue)
                        intervalTVDSS = String.Format("-{0}", tdTVDSS.ToString("0.0"))
                        intervalTVD_elevationCode = String.Format("-{0}", (tdTVDSS - wellDefn.RigRtAboveDatum).ToString("0.0"))
                    End If
                    If Not bottomDepthTVDSS.BaseValues(i).ValueIsNull Then
                        bdTVDSS = CDbl(bottomDepthTVDSS.BaseValues(i).BaseValue)
                        If Not String.IsNullOrEmpty(intervalTVDSS) Then
                            intervalTVDSS += " to "
                            intervalTVD_elevationCode += " to "
                        End If
                        intervalTVDSS += String.Format("-{0}", bdTVDSS.ToString("0.0"))
                        intervalTVD_elevationCode += String.Format("-{0}", (bdTVDSS - wellDefn.RigRtAboveDatum).ToString("0.0"))
                    End If
                    If Not String.IsNullOrEmpty(intervalTVDSS) Then
                        intervalTVDSS = String.Format("({0} {1} TVD {2})", intervalTVDSS, lbl, wellDefn.ElevationCode)
                        intervalTVD_elevationCode = String.Format("({0} {1} TVD {2})", intervalTVD_elevationCode, lbl, wellDefn.ElevationCode)

                        intervalTVDSSPropList.Add(New BaseProperty.ValueObject(intervalTVDSS, False, topDepth.BaseValues(i).BaseKey))
                        intervalTVD_elevationCodePropList.Add(New BaseProperty.ValueObject(intervalTVD_elevationCode, False, topDepth.BaseValues(i).BaseKey))

                    Else
                        intervalTVDSSPropList.Add(New BaseProperty.ValueObject(intervalTVDSS, True, topDepth.BaseValues(i).BaseKey))
                        intervalTVD_elevationCodePropList.Add(New BaseProperty.ValueObject(intervalTVD_elevationCode, False, topDepth.BaseValues(i).BaseKey))
                    End If

                    'ROP Range
                    Dim ropRange As String = String.Empty
                    If Not ropMin.BaseValues(i).ValueIsNull OrElse Not ropMax.BaseValues(i).ValueIsNull Then
                        If Not ropMin.BaseValues(i).ValueIsNull Then
                            Dim newROPVal As Double
                            rep.Convertor.GetValue(ropMin.LookupKey, CDbl(ropMin.BaseValues(i).BaseValue), wellDefn.WellUomType, newROPVal)
                            ropRange = newROPVal.ToString("0.0")
                        Else
                            ropRange = "?"
                        End If
                        ropRange = ropRange & " to "
                        If Not ropMax.BaseValues(i).ValueIsNull Then
                            Dim newROPMaxVal As Double
                            rep.Convertor.GetValue(ropMax.LookupKey, CDbl(ropMax.BaseValues(i).BaseValue), wellDefn.WellUomType, newROPMaxVal)
                            ropRange += newROPMaxVal.ToString("0.0")
                        Else
                            ropRange += "?"
                        End If
                        ropRange += " " & roplbl
                    End If
                    If Not String.IsNullOrEmpty(ropRange) Then
                        ropRangePropList.Add(New BaseProperty.ValueObject(ropRange, False, topDepth.BaseValues(i).BaseKey))
                    Else
                        ropRangePropList.Add(New BaseProperty.ValueObject(ropRange, True, topDepth.BaseValues(i).BaseKey))
                    End If



                    '//ARS-20120314
                    'FormationName
                    Dim voFromDepthMDRT As ValueObject = New ValueObject(0, False, topDepth.BaseValues(i).BaseKey)
                    Dim voToDepthMDRT As ValueObject = New ValueObject(0, False, topDepth.BaseValues(i).BaseKey)
                    Dim voFromDepthTVDSS As ValueObject = New ValueObject(0, False, topDepth.BaseValues(i).BaseKey)
                    Dim voToDepthTVDSS As ValueObject = New ValueObject(0, False, topDepth.BaseValues(i).BaseKey)
                    Dim voThicknessTVDSS As ValueObject = New ValueObject(0, False, topDepth.BaseValues(i).BaseKey)

                    Dim wellSite As Integer = CInt(topDepth.BaseValues(i).BaseKey)
                    objFormationTops = New FormationTops(rep, wellDefn, wellSite)

                    Dim formationName As String = objFormationTops.GetFormationNameByTopDepthMDRT(topDepth.BaseValues(i), voFromDepthMDRT, voToDepthMDRT, voFromDepthTVDSS, voToDepthTVDSS, voThicknessTVDSS)
                    formationNamePropList.Add(New ValueObject(formationName, False, topDepth.BaseValues(i).BaseKey))
                    formationFromDepthMDRTPropList.Add(voFromDepthMDRT)
                    formationToDepthMDRTPropList.Add(voToDepthMDRT)

                    'YFC 20131114
                    formationFromDepthTVDSSPropList.Add(voFromDepthTVDSS)
                    formationToDepthTVDSSPropList.Add(voToDepthTVDSS)
                    thicknessTVDSSPropList.Add(voThicknessTVDSS)

                    'For intI As Integer = 0 To dtWellsite.Rows.Count - 1
                    '    Dim wellSite As Integer = CInt(dtWellsite.Rows(intI)("UserSetID"))
                    '    objFormationTops = New FormationTops(rep, wellDefn, wellSite)

                    '    Dim formationName As String = objFormationTops.GetFormationNameByTopDepthMDRT(topDepth.BaseValues(i), voFromDepthMDRT, voToDepthMDRT, voFromDepthTVDSS, voToDepthTVDSS, voThicknessTVDSS)
                    '    formationNamePropList.Add(New ValueObject(formationName, False, topDepth.BaseValues(i).BaseKey))
                    '    formationFromDepthMDRTPropList.Add(voFromDepthMDRT)
                    '    formationToDepthMDRTPropList.Add(voToDepthMDRT)

                    '    'YFC 20131114
                    '    formationFromDepthTVDSSPropList.Add(voFromDepthTVDSS)
                    '    formationToDepthTVDSSPropList.Add(voToDepthTVDSS)
                    '    thicknessTVDSSPropList.Add(voThicknessTVDSS)
                    'Next

                    'Dim formationName As String = objFormationTops.GetFormationNameByTopDepthMDRT(topDepth.BaseValues(i), voFromDepthMDRT, voToDepthMDRT, voFromDepthTVDSS, voToDepthTVDSS, voThicknessTVDSS)
                    'formationNamePropList.Add(New ValueObject(formationName, False, topDepth.BaseValues(i).BaseKey))
                    'formationFromDepthMDRTPropList.Add(voFromDepthMDRT)
                    'formationToDepthMDRTPropList.Add(voToDepthMDRT)

                    ''YFC 20131114
                    'formationFromDepthTVDSSPropList.Add(voFromDepthTVDSS)
                    'formationToDepthTVDSSPropList.Add(voToDepthTVDSS)
                    'thicknessTVDSSPropList.Add(voThicknessTVDSS)

                    'objFormationTops.GetFormationNameByTopDepthTVDSS(topDepthTVDSS.BaseValues(i), voFromDepthTVDSS, voToDepthTVDSS)
                    'formationFromDepthTVDSSPropList.Add(voFromDepthTVDSS)
                    'formationToDepthTVDSSPropList.Add(voToDepthTVDSS)
                    'voThicknessTVDSS.BaseValue = CType(voToDepthTVDSS.BaseValue, Double) - CType(voFromDepthTVDSS.BaseValue, Double)
                    'thicknessTVDSSPropList.Add(voThicknessTVDSS)
                    ''//end of ARS-20120314
                Next

                PropertyList.Add(New StringProperty("Descriptions", "Descriptions", Me, descriptionPropList))
                SetLookupKey("Descriptions")
                PropertyList.Add(New StringProperty("Comments", "Comments", Me, commentPropList))
                SetLookupKey("Comments")

                PropertyList.Add(New DoubleProperty("Total_Gas", "TG Avg", Me, tgAvgPropList))
                SetKeyOverride("Total_Gas", "Gas_TableTotal_Gas")
                SetReportFormat("Total_Gas", "0.0")

                PropertyList.Add(New DoubleProperty("MinGas", "TG Min", Me, tgMinPropList))
                SetKeyOverride("MinGas", "Gas_TableMinGas")
                SetReportFormat("MinGas", "0.0")

                PropertyList.Add(New DoubleProperty("MaxGas", "TG Max", Me, tgMaxPropList))
                SetKeyOverride("MaxGas", "Gas_TableMaxGas")
                SetReportFormat("MaxGas", "0.0")



                PropertyList.Add(New StringProperty("IntervalDepth", "Interval", Me, intervalPropList))
                SetLookupKey("IntervalDepth")
                PropertyList.Add(New StringProperty("IntervalDepthTVDSS", "Interval TVDSS", Me, intervalTVDSSPropList))
                SetLookupKey("IntervalDepthTVDSS")

                PropertyList.Add(New StringProperty("IntervalDepthTVD_elevationCode", "Interval TVD" & wellDefn.ElevationCode, Me, intervalTVD_elevationCodePropList))
                SetLookupKey("IntervalDepthTVD_elevationCode")


                PropertyList.Add(New StringProperty("RopRange", "Rop Range", Me, ropRangePropList))
                SetLookupKey("RopRange")

                PropertyList.Add(New StringProperty("BitMaker", "Bit Maker", Me, bitMakerPropList))
                PropertyList.Add(New StringProperty("BitName", "Bit Name", Me, bitNamePropList))
                PropertyList.Add(New DoubleProperty("BitSize", "Bit Size", Me, bitSizePropList))
                SetKeyOverride("BitSize", "BitRunDataBitSize")

                '//ARS-20120314
                '- Formation Name
                PropertyList.Add(New StringProperty("FormationName", "Formation Name", Me, formationNamePropList))
                '- Formation Interval MDRT
                PropertyList.Add(New DoubleProperty("FormationFromDepthMDRT", "Form. From Depth MDRT", Me, formationFromDepthMDRTPropList))
                PropertyList.Add(New DoubleProperty("FormationToDepthMDRT", "Form. To Depth MDRT", Me, formationToDepthMDRTPropList))
                SetKeyOverride("FormationFromDepthMDRT", BaseTableName + "Top_Depth")
                SetKeyOverride("FormationToDepthMDRT", BaseTableName + "Top_Depth")
                SetReportFormat("FormationFromDepthMDRT", "0.0")
                SetReportFormat("FormationToDepthMDRT", "0.0")
                '- Formation Interval TVDSS
                PropertyList.Add(New DoubleProperty("FormationFromDepthTVDSS", "Form. From Depth TVDSS", Me, formationFromDepthTVDSSPropList))
                PropertyList.Add(New DoubleProperty("FormationToDepthTVDSS", "Form. To Depth TVDSS", Me, formationToDepthTVDSSPropList))
                PropertyList.Add(New DoubleProperty("ThicknessTVDSS", "Thickness TVDSS", Me, thicknessTVDSSPropList))
                SetKeyOverride("FormationFromDepthTVDSS", BaseTableName + "Top_Depth")
                SetKeyOverride("FormationToDepthTVDSS", BaseTableName + "Top_Depth")
                SetKeyOverride("ThicknessTVDSS", BaseTableName + "Top_Depth")
                SetReportFormat("FormationFromDepthTVDSS", "0.0")
                SetReportFormat("FormationToDepthTVDSS", "0.0")
                SetReportFormat("ThicknessTVDSS", "0.0")

                '//end of ARS-20120314
            End If


            'ADD default Filter
            Dim filterPropertyList As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = GetProperty("Top_Depth")
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next
            Next
            PropertyList.Add(New StringProperty("DGRLithologyFilter", "DGRLithologyFilter", Me, filterPropertyList))

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

            PropertyList.Remove(mRAuto)

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub getBitInformation(ByVal topDepth As Double, ByVal bottomDepth As Double, ByRef bitMaker As String, ByRef bitName As String, ByRef bitSize As Double)
        If Not _bitRecordCache Is Nothing Then
            Dim recCount As Integer = _bitRecordCache.PropertyList(0).BaseValues.Count
            Dim matchId As Integer = 0
            Dim found As Boolean = False
            For i As Integer = 0 To recCount - 1

                Dim depthIn As Double = CDbl(_bitRecordCache.GetProperty("DepthIn").BaseValues(i).BaseValue)
                Dim depthOutProp As BaseProperty
                If depthIn <= topDepth Then
                    depthOutProp = _bitRecordCache.GetProperty("DepthOut")

                    If depthOutProp.BaseValues(i).ValueIsNull Then
                        found = True
                    Else
                        Dim depthOut As Double = CDbl(_bitRecordCache.GetProperty("DepthOut").BaseValues(i).BaseValue)
                        If depthOut >= bottomDepth Then
                            found = True
                        End If
                    End If
                End If
                If found Then
                    matchId = i
                    Exit For
                End If

            Next

            If found Then
                bitMaker = CStr(BaseClass.CToString(_bitRecordCache.GetProperty("BitMaker").BaseValues(matchId).BaseValue))
                bitName = CStr(BaseClass.CToString(_bitRecordCache.GetProperty("BitName").BaseValues(matchId).BaseValue))
                bitSize = CDbl(BaseClass.CToDouble(_bitRecordCache.GetProperty("BitSize").BaseValues(matchId).BaseValue))
            End If

        End If


    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Formation Tops Defined Interval"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "FormationTopsDefinedInterval"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Interval_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Formation Top Defined"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the daily geological report lithology wellsite information for a well"
        End Get
    End Property
End Class
