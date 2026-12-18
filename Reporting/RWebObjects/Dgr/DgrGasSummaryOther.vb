Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DgrGasSummaryOther
    Inherits BaseClass

    Private objFormationTops As FormationTops

#Region "Original query"
    'Dim sql = <temp>
    '            SELECT  
    '                Gas_Table.MRAuto AS 'FilterKey',
    '                Morning_Report_Table.Report_Date,
    '                Gas_Table.Gas_Type, 
    '                Gas_Description,
    '                Gas_Top_Depth,
    '                Gas_Bottom_Depth,
    '                Total_Gas,
    '                C1,
    '                C2,
    '                C3,
    '                iC4,
    '                nC4,
    '                (ISNULL(ic5,0) + ISNULL(nC5,0)) AS 'C5',
    '                iC5,
    '                nC5,
    '                (ISNULL(C1,0) + ISNULL(C2,0)) / NULLIF(ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0),0) AS 'BH',
    '                (ISNULL(C2,0) + ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0))/NULLIF(ISNULL(C1,0) + ISNULL(C2,0) + ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0),0) * 100 AS 'WH',
    '                (ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0))/ NULLIF(ISNULL(C3,0),0) AS 'CH', 
    '                (ISNULL(c1,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C1_Percent', 
    '                (ISNULL(c2,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C2_Percent', 
    '                (ISNULL(c3,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C3_Percent', 
    '                ((ISNULL(iC4,0) + ISNULL(nC4,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C4_Percent', 
    '                ((ISNULL(iC5,0) + ISNULL(nC5,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C5_Percent', 
    '                ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0) AS 'Row_Total', 
    '                MinGas,
    '                MaxGas,
    '                MinC1,
    '                MaxC1,
    '                MinC2,
    '                MaxC2,
    '                MinC3,
    '                MaxC3, 
    '                Min_iC4,
    '                Max_iC4,
    '                Min_nC4,
    '                Max_nC4,
    '                Min_iC5,
    '                Max_iC5,
    '                Min_nC5,
    '                Max_nC5 
    '            FROM 
    '                Gas_Table  
    '                INNER JOIN Morning_Report_Table ON Morning_Report_Table.MRAuto = Gas_Table.MRAuto 
    '                INNER JOIN Gas_Types ON Gas_Table.Gas_Type = Gas_Types.Gas_Type 
    '            WHERE 
    '                <%= createSQLFilter("Gas_Table.MRAuto") %> 
    '            ORDER BY 
    '                Gas_Table.Gas_Type,
    '                Gas_Top_Depth
    '          </temp>.Value
#End Region

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)


        '//ARS-20111204
        objFormationTops = New FormationTops(rep, wellDefn)

        '//ARS-20111129
        'add these field:
        '- Thickness: calculation : bottom depth - top depth
        '- FormationName: take from formation tops actual MD
        '- %: max gas / 50
        '- Total_Gas_BG: take from BG based on depth --> using Total_Gas field as dummy 
        '- PK/BG: calculation  max gas / Total_Gas_BG   --> using Total_Gas field as dummy 

        Dim strTanda As String = "<>"

        Try
            ''Ensure to set the filterKey for parameterised datasets
            'Dim sql = <temp>
            '            SELECT  
            '                Gas_Table.MRAuto AS 'FilterKey',
            '                Morning_Report_Table.Report_Date,
            '                Gas_Table.Gas_Type, 
            '                Gas_Description,
            '                ISNULL(Gas_Top_Depth, 0) AS Gas_Top_Depth,
            '                ISNULL(Gas_Bottom_Depth, 0) AS Gas_Bottom_Depth,
            '                ISNULL(Total_Gas, 0) AS Total_Gas,
            '                C1,
            '                C2,
            '                C3,
            '                iC4,
            '                nC4,
            '                (ISNULL(ic5,0) + ISNULL(nC5,0)) AS 'C5',
            '                iC5,
            '                nC5,
            '                (ISNULL(C1,0) + ISNULL(C2,0)) / NULLIF(ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0),0) AS 'BH',
            '                (ISNULL(C2,0) + ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0))/NULLIF(ISNULL(C1,0) + ISNULL(C2,0) + ISNULL(C3,0) + ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0),0) * 100 AS 'WH',
            '                (ISNULL(IC4,0) + ISNULL(NC4,0) + ISNULL(IC5,0) + ISNULL(NC5,0))/ NULLIF(ISNULL(C3,0),0) AS 'CH', 
            '                (ISNULL(c1,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C1_Percent', 
            '                (ISNULL(c2,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C2_Percent', 
            '                (ISNULL(c3,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C3_Percent', 
            '                ((ISNULL(iC4,0) + ISNULL(nC4,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C4_Percent', 
            '                ((ISNULL(iC5,0) + ISNULL(nC5,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0),0)) * 100 AS 'C5_Percent', 
            '                ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0) AS 'Row_Total', 
            '                MinGas,
            '                MaxGas,
            '                'N/A' as FormationName,
            '                (ISNULL(MaxGas,0) / 50) AS 'Percentage', 
            '                Total_Gas as Total_Gas_BG,
            '                Morning_Report_Table.Mud_Weight,
            '                Morning_Report_Table.ECD_TD,
            '                MinC1,
            '                MaxC1,
            '                MinC2,
            '                MaxC2,
            '                MinC3,
            '                MaxC3, 
            '                Min_iC4,
            '                Max_iC4,
            '                Min_nC4,
            '                Max_nC4,
            '                Min_iC5,
            '                Max_iC5,
            '                Min_nC5,
            '                Max_nC5,
            '                Gas_Table.Remarks,
            '                CO2,
            '                MinCO2,
            '                MaxCO2,
            '                H2S,
            '                MinH2S,
            '                MaxH2S,
            '                He,
            '                H2,
            '                Argon,
            '                O2,
            '                N2,
            '                MinHe,
            '                MinH2,
            '                MinArgon,
            '                MinO2,
            '                MinN2,
            '                MaxHe,
            '                MaxH2,
            '                MaxArgon,
            '                MaxO2,
            '                MaxN2,
            '                ISNULL(O2,0)/NULLIF(ISNULL(N2,0),0) as O2_N2
            '            FROM 
            '                Gas_Table  
            '                INNER JOIN Morning_Report_Table ON Morning_Report_Table.MRAuto = Gas_Table.MRAuto 
            '                INNER JOIN Gas_Types ON Gas_Table.Gas_Type = Gas_Types.Gas_Type 
            '            WHERE 
            '                <%= createSQLFilter("Gas_Table.MRAuto") %>  AND Gas_Types.Gas_Type <%= strTanda %> 'BG' AND Gas_Types.Gas_Type <%= strTanda %> 'PK'
            '            ORDER BY 
            '                Gas_Table.Gas_Type,
            '                Gas_Top_Depth
            '          </temp>.Value

            'Dim dt = Me.Repository.GetDataTable(sql)

            Dim filterNull = " and isnull(Total_Gas,0) > 0 "
            Dim filter = createSQLFilter("a.MRAuto") & " and a.Gas_Type <> 'BG' and a.Gas_Type <> 'PK' " & filterNull
            Dim dt = Me.Repository.GetGasSummary(Me.Repository, filter, "DgrGasSummary")

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)




            'Set default report format if required
            SetReportFormat("Gas_Top_Depth", "0")
            SetReportFormat("Total_Gas", "0.00")
            SetReportFormat("MinGas", "0.00")
            SetReportFormat("MaxGas", "0.00")

            SetReportFormat("C1_Percent", "0.00")
            SetReportFormat("C2_Percent", "0.00")
            SetReportFormat("C3_Percent", "0.00")
            SetReportFormat("C4_Percent", "0.00")
            SetReportFormat("C5_Percent", "0.00")

            SetReportFormat("BH", "0.00")
            SetReportFormat("WH", "0.00")
            SetReportFormat("CH", "0.00")
            SetReportFormat("C5", "0")

            '//ARS-20111201
            SetReportFormat("Mud_Weight", "0.00")
            SetReportFormat("ECD_TD", "0.00")
            SetReportFormat("Percentage", "0.00")
            SetReportFormat("Total_Gas_BG", "0.00")

            SetKeyOverride("Mud_Weight", "Morning_Report_TableMud_Weight")
            SetKeyOverride("ECD_TD", "Morning_Report_TableECD_TD")
            SetKeyOverride("Thickness", BaseTableName & "Gas_Bottom_Depth")
            SetKeyOverride("Percentage", BaseTableName & "MaxGas")
            SetKeyOverride("Total_Gas_BG", BaseTableName & "Total_Gas")
            '//end of ARS-20111201

            'SetReportFormat("CO2", "0.00")
            'SetKeyOverride("CO2", "Gas_TableCO2")

            'SetReportFormat("MinCO2", "0.00")
            'SetKeyOverride("MinCO2", "Gas_TableMinCO2")

            'SetReportFormat("MaxCO2", "0.00")
            'SetKeyOverride("MaxCO2", "Gas_TableMaxCO2")

            'SetReportFormat("H2S", "0.00")
            'SetKeyOverride("H2S", "Gas_TableH2S")

            'SetReportFormat("MinH2S", "0.00")
            'SetKeyOverride("MinH2S", "Gas_TableMinH2S")

            'SetReportFormat("MaxH2S", "0.00")
            'SetKeyOverride("MaxH2S", "Gas_TableMaxH2S")


            '//ARS-20111201 - test populate dummy column Formation Name with other value
            LoadCustomData(rep, wellDefn, dt)
            getTotalGas(dt)


            SetKeyOverride("C5", BaseTableName & "IC5")

            'ADD default Filter
            Dim filterPropertyList As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = GetProperty("Gas_Top_Depth")
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next
            Next
            PropertyList.Add(New StringProperty("DGRGasSummaryFilter", "DGRGasSummaryFilter", Me, filterPropertyList))



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Row Total"
                        bp.DisplayName = "Total Hydrocarbons"
                    Case "MinGas"
                        bp.DisplayName = "Min Gas"

                    Case "MaxGas"
                        bp.DisplayName = "Max Gas"

                End Select


                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

#Region "Custom Field"

    '//ARS-20111205
    Const cGAS_TYPE As String = "Gas_Type"
    Const cGAS_TOP_DEPTH As String = "Gas_Top_Depth"
    Const cGAS_BOTTOM_DEPTH As String = "Gas_Bottom_Depth"
    Const cTOTAL_GAS As String = "Total_Gas"
    Const cFORMATION_NAME As String = "Formation_Name"
    Const cACTUAL_PROGNOSIS_MD As String = "Actual_Prognosis_MD"


    '//ARS-20111205
    Private Function getBGTableDataview() As DataView
        Dim bpGasType As BaseProperty = GetProperty(cGAS_TYPE)
        Dim bpGasTopDepth As BaseProperty = GetProperty(cGAS_TOP_DEPTH)
        'Dim bpGasBottomDepth As BaseProperty = GetProperty(cGAS_BOTTOM_DEPTH)
        Dim bpTotalGas As BaseProperty = GetProperty(cTOTAL_GAS)

        Dim dt As DataTable = New DataTable()
        dt.Columns.Add(cGAS_TOP_DEPTH, System.Type.GetType("System.Double"))
        'dt.Columns.Add(cGAS_BOTTOM_DEPTH, System.Type.GetType("System.Double"))
        dt.Columns.Add(cTOTAL_GAS, System.Type.GetType("System.Double"))

        For i As Integer = 0 To bpGasType.BaseValues.Count - 1
            If bpGasType.BaseValues(i).BaseValue.ToString() = "BG" Then
                Dim dr As DataRow = dt.Rows.Add()
                dr(cGAS_TOP_DEPTH) = bpGasTopDepth.BaseValues(i).BaseValue
                'dr(cGAS_BOTTOM_DEPTH) = bpGasBottomDepth.BaseValues(i).BaseValue
                dr(cTOTAL_GAS) = bpTotalGas.BaseValues(i).BaseValue
            End If
        Next

        Dim dv As DataView = dt.DefaultView
        dv.Sort = "Gas_Top_Depth asc"

        Return dv
    End Function


    Private Sub getTotalGas(ByVal dt As DataTable)
        Dim hasil As Double = 0
        Dim strTanda1 = "<="
        Dim strTanda2 = ">="

        'For Each row As DataRow In dt.Rows
        Dim bpGasTopDepth As BaseProperty = GetProperty("Gas_Top_Depth")

        For i As Integer = 0 To bpGasTopDepth.Count - 1
            Dim voGasTopDepth As ValueObject = bpGasTopDepth.BaseValues(i)

            Dim sql = <temp>
                            SELECT TOP 1  
                                Gas_Table.MRAuto AS 'FilterKey',
                                Total_Gas as Total_Gas_BG
                            FROM 
                                Gas_Table  
                                INNER JOIN Morning_Report_Table ON Morning_Report_Table.MRAuto = Gas_Table.MRAuto 
                                INNER JOIN Gas_Types ON Gas_Table.Gas_Type = Gas_Types.Gas_Type 
                            WHERE 
                                <%= createSQLFilter("Gas_Table.MRAuto") %>  AND Gas_Types.Gas_Type = 'BG' AND ISNULL(Gas_Top_Depth, 0) <%= strTanda1 %><%= voGasTopDepth.BaseValue %> 
                                AND    ISNULL(Gas_Bottom_Depth, 0) <%= strTanda2 %><%= voGasTopDepth.BaseValue %>
                            ORDER BY 
                                Gas_Table.Gas_Type,
                                Gas_Top_Depth
                          </temp>.Value

            Dim dt1 = Me.Repository.GetDataTable(sql)

            If dt1.Rows.Count > 0 Then
                Dim voTotalGasBG As ValueObject = GetProperty("Total_Gas_BG").BaseValues(i)
                voTotalGasBG.BaseValue = CType(dt1.Rows(0)("Total_Gas_BG"), Double)
            End If



            ''get total_gas_BG based on Gas_Top_Depth and Gas_Bottom_Depth
            'Dim voGasBottomDepth As ValueObject = GetProperty("Gas_Bottom_Depth").BaseValues(i)
            'Dim voTotalGasBG As ValueObject = GetProperty("Total_Gas_BG").BaseValues(i)
            'voTotalGasBG.BaseValue = getTotalGasBGByDepth(sortedBGTable, voGasTopDepth, voGasBottomDepth)

            ''(ISNULL(MaxGas ,0) / NULLIF(ISNULL(Total_Gas,0),0)) AS 'PK_BG',
            'If CType(voTotalGasBG.BaseValue, Double) <> 0 Then
            '    GetProperty("PK_BG").BaseValues(i).BaseValue = CType(GetProperty("MaxGas").BaseValues(i).BaseValue, Double) / CType(voTotalGasBG.BaseValue, Double)
            'End If
        Next
        'Next


        'Dim sql = <temp>
        '                SELECT  
        '                    Gas_Table.MRAuto AS 'FilterKey',
        '                    Total_Gas as Total_Gas_BG
        '                FROM 
        '                    Gas_Table  
        '                    INNER JOIN Morning_Report_Table ON Morning_Report_Table.MRAuto = Gas_Table.MRAuto 
        '                    INNER JOIN Gas_Types ON Gas_Table.Gas_Type = Gas_Types.Gas_Type 
        '                WHERE 
        '                    <%= createSQLFilter("Gas_Table.MRAuto") %> AND HoleID = '<%= Me.WellDefn.HoleId %>' 
        '                ORDER BY 
        '                    Gas_Table.Gas_Type,
        '                    Gas_Top_Depth
        '              </temp>.Value

        'Dim dt = Me.Repository.GetDataTable(sql)


    End Sub

    '//ARS-20120314 moved to FormationTops
    ''//ARS-20111205
    'Private Function getSortedFormationTopsDataview() As DataView

    '    Dim bpFTFormationName As BaseProperty = objFormationTops.GetProperty(cFORMATION_NAME)
    '    Dim bpFTActualPrognosisMD As BaseProperty = objFormationTops.GetProperty(cACTUAL_PROGNOSIS_MD)

    '    'TODO: sort the objFormTops based on Actual_Prognosis_MD first
    '    Dim dt As DataTable = New DataTable()
    '    dt.Columns.Add("Id", System.Type.GetType("System.Int32"))
    '    dt.Columns.Add(cFORMATION_NAME, System.Type.GetType("System.String"))
    '    dt.Columns.Add(cACTUAL_PROGNOSIS_MD, System.Type.GetType("System.Double"))

    '    For i As Integer = 0 To bpFTFormationName.Count - 1
    '        Dim dr As DataRow = dt.Rows.Add()
    '        dr("Id") = i
    '        dr(cFORMATION_NAME) = bpFTFormationName.BaseValues(i).BaseValue.ToString()
    '        dr(cACTUAL_PROGNOSIS_MD) = CType(bpFTActualPrognosisMD.BaseValues(i).BaseValue, Double)
    '    Next

    '    Dim dv As DataView = dt.DefaultView
    '    dv.Sort = "Actual_Prognosis_MD asc"

    '    'For i As Integer = 0 To dv.Count - 1
    '    '    Debug.Print(dv(i)(2).ToString())
    '    'Next
    '    Return dv
    'End Function

    '//ARS-20111205
    Private Function getTotalGasBGByDepth(ByVal sortedBGTable As DataView, ByVal gtdPK As ValueObject, ByVal gbdPK As ValueObject) As Double
        Dim dblReturn As Double = 0

        For i As Integer = 0 To sortedBGTable.Count - 1
            If CType(gtdPK.BaseValue, Double) >= CType(sortedBGTable(i)(cGAS_TOP_DEPTH), Double) And
                CType(gbdPK.BaseValue, Double) <= CType(sortedBGTable(i)(cGAS_BOTTOM_DEPTH), Double) Then
                dblReturn = CType(sortedBGTable(i)(cTOTAL_GAS), Double)
                Exit For
            End If
        Next
        Return dblReturn
    End Function

    ''//ARS-20111205
    '//ARS-20120314 moved to FormationTops
    'Private Function getFormationNameByGasTopDepth(ByVal sortedFormationTops As DataView, ByVal gtd As ValueObject) As String

    '    Dim strReturn As String = ""

    '    For i As Integer = 0 To sortedFormationTops.Count - 1
    '        If CType(gtd.BaseValue, Double) >= CType(sortedFormationTops(i)(cACTUAL_PROGNOSIS_MD), Double) Then
    '            strReturn = sortedFormationTops(i)(cFORMATION_NAME).ToString()
    '        End If
    '    Next

    '    Return strReturn
    'End Function

    '//ARS-20111201
    Private Sub LoadCustomData(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal dt As DataTable)
        If dt.Rows.Count > 0 Then

            Dim sortedFormationTops As DataView = objFormationTops.GetSortedFormationTopsDataview()
            Dim sortedBGTable As DataView = getBGTableDataview()

            For Each row As DataRow In dt.Rows
                Dim key As String = String.Empty
                If dt.Columns("FilterKey") IsNot Nothing Then
                    key = row.Item("FilterKey").ToString
                End If

                Dim bpGasTopDepth As BaseProperty = GetProperty("Gas_Top_Depth")

                For i As Integer = 0 To bpGasTopDepth.Count - 1
                    'get formation name based on Gas_Top_Depth
                    Dim voFormationName As ValueObject = GetProperty("FormationName").BaseValues(i)
                    Dim voGasTopDepth As ValueObject = GetProperty("Gas_Top_Depth").BaseValues(i)
                    voFormationName.BaseValue = objFormationTops.getFormationNameByTopDepth(sortedFormationTops, voGasTopDepth)

                    ''get total_gas_BG based on Gas_Top_Depth and Gas_Bottom_Depth
                    'Dim voGasBottomDepth As ValueObject = GetProperty("Gas_Bottom_Depth").BaseValues(i)
                    'Dim voTotalGasBG As ValueObject = GetProperty("Total_Gas_BG").BaseValues(i)
                    'voTotalGasBG.BaseValue = getTotalGasBGByDepth(sortedBGTable, voGasTopDepth, voGasBottomDepth)

                    ''(ISNULL(MaxGas ,0) / NULLIF(ISNULL(Total_Gas,0),0)) AS 'PK_BG',
                    'If CType(voTotalGasBG.BaseValue, Double) <> 0 Then
                    '    GetProperty("PK_BG").BaseValues(i).BaseValue = CType(GetProperty("MaxGas").BaseValues(i).BaseValue, Double) / CType(voTotalGasBG.BaseValue, Double)
                    'End If
                Next
            Next
        End If
    End Sub

#End Region

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR Gas Summary Other"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRGasSummaryOther"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Gas_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Daily Geological Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the daily geological report gas summary other for a well"
        End Get
    End Property
End Class
