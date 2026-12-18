Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DgrGasInorganicCO2BackgroundOnly
    Inherits BaseClass

    Private objFormationTops As FormationTops
    Private _LookUpKey As String

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter), ByVal pGasType As String, ByVal pLookUpKey As String)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        objFormationTops = New FormationTops(rep, wellDefn)
        _LookUpKey = pLookUpKey

        Try
            Dim filterNull = " and (isnull(" & pLookUpKey & ",0) > 0 or isnull(Min" & pLookUpKey & " ,0) > 0 or isnull(Max" & pLookUpKey & ",0) > 0) "
            Dim filter = createSQLFilter("a.MRAuto") & " and a.Gas_Type = 'BG'" & filterNull
            Dim dt = Me.Repository.GetGasSummary(Me.Repository, filter, pGasType)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Set default report format if required
            SetReportFormat("Gas_Top_Depth", "0")
            SetReportFormat("Gas_Bottom_Depth", "0")
            SetReportFormat("Total_Gas", "0.00")


            SetReportFormat("Avg", "0.00")
            SetKeyOverride("Avg", "Gas_Table" & pLookUpKey)

            SetReportFormat("Min", "0.00")
            SetKeyOverride("Min", "Gas_TableMin" & pLookUpKey)

            SetReportFormat("Max", "0.00")
            SetKeyOverride("Max", "Gas_TableMax" & pLookUpKey)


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
            Return "DGR Gas Inorganic " & _LookUpKey & " Background Only"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRGasInorganic" & _LookUpKey & "BackgroundOnly"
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
            Return "Contains the daily geological report gas inorganic " & _LookUpKey & " background only for a well"
        End Get
    End Property
End Class

