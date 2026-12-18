Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DgrGasInorganicSummaryBackgroundOnly
    Inherits BaseClass

    Private objFormationTops As FormationTops

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        objFormationTops = New FormationTops(rep, wellDefn)

        Try
            Dim filterNull = " and (isnull(CO2,0) > 0 or isnull(H2S,0) > 0 or isnull(He,0) > 0 or isnull(H2,0) > 0 or isnull(Argon,0) > 0 or isnull(O2,0) > 0 or isnull(N2,0) > 0) "
            Dim filter = createSQLFilter("a.MRAuto") & " and a.Gas_Type = 'BG'" & filterNull
            Dim dt = Me.Repository.GetGasSummary(Me.Repository, filter, "DgrGasInorganicSummary")

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Set default report format if required
            SetReportFormat("Gas_Top_Depth", "0")
            SetReportFormat("Gas_Bottom_Depth", "0")
            SetReportFormat("Total_Gas", "0.00")


            SetReportFormat("CO2", "0.00")
            SetKeyOverride("CO2", "Gas_TableCO2")

            SetReportFormat("MinCO2", "0.00")
            SetKeyOverride("MinCO2", "Gas_TableMinCO2")

            SetReportFormat("MaxCO2", "0.00")
            SetKeyOverride("MaxCO2", "Gas_TableMaxCO2")

            SetReportFormat("H2S", "0.00")
            SetKeyOverride("H2S", "Gas_TableH2S")

            SetReportFormat("MinH2S", "0.00")
            SetKeyOverride("MinH2S", "Gas_TableMinH2S")

            SetReportFormat("MaxH2S", "0.00")
            SetKeyOverride("MaxH2S", "Gas_TableMaxH2S")

            SetReportFormat("He", "0.00")
            SetKeyOverride("He", "Gas_TableHe")

            SetReportFormat("MinHe", "0.00")
            SetKeyOverride("MinHe", "Gas_TableMinHe")

            SetReportFormat("MaxHe", "0.00")
            SetKeyOverride("MaxHe", "Gas_TableMaxHe")

            SetReportFormat("H2", "0.00")
            SetKeyOverride("H2", "Gas_TableH2")

            SetReportFormat("MinH2", "0.00")
            SetKeyOverride("MinH2", "Gas_TableMinH2")

            SetReportFormat("MaxH2", "0.00")
            SetKeyOverride("MaxH2", "Gas_TableMaxH2")

            SetReportFormat("Argon", "0.00")
            SetKeyOverride("Argon", "Gas_TableArgon")

            SetReportFormat("MinArgon", "0.00")
            SetKeyOverride("MinArgon", "Gas_TableMinArgon")

            SetReportFormat("MaxArgon", "0.00")
            SetKeyOverride("MaxArgon", "Gas_TableMaxArgon")

            SetReportFormat("O2", "0.00")
            SetKeyOverride("O2", "Gas_TableO2")

            SetReportFormat("MinO2", "0.00")
            SetKeyOverride("MinO2", "Gas_TableMinO2")

            SetReportFormat("MaxO2", "0.00")
            SetKeyOverride("MaxO2", "Gas_TableMaxO2")

            SetReportFormat("N2", "0.00")
            SetKeyOverride("N2", "Gas_TableN2")

            SetReportFormat("MinN2", "0.00")
            SetKeyOverride("MinN2", "Gas_TableMinN2")

            SetReportFormat("MaxN2", "0.00")
            SetKeyOverride("MaxN2", "Gas_TableMaxN2")


            '//ARS-20111201 - test populate dummy column Formation Name with other value
            LoadCustomData(rep, wellDefn, dt)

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
                    Case "O2_N2"
                        bp.DisplayName = "O2 N2"
                End Select


                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

#Region "Custom Field"

    '//ARS-20111201
    Private Sub LoadCustomData(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal dt As DataTable)
        If dt.Rows.Count > 0 Then

            Dim sortedFormationTops As DataView = objFormationTops.GetSortedFormationTopsDataview()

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
                    voFormationName.BaseValue = objFormationTops.GetFormationNameByTopDepth(sortedFormationTops, voGasTopDepth)
                Next
            Next
        End If
    End Sub

#End Region

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR Gas Inorganic Summary Background Only"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRGasInorganicSummaryBackgroundOnly"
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
            Return "Contains the daily geological report gas inorganic summary background only for a well"
        End Get
    End Property
End Class
