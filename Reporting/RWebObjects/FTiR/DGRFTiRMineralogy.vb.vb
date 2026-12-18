Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DGRFTiRMineralogy
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim geominMethod As New FTIRMethod()
            Dim dt As DataTable = geominMethod.GetGeominDGRDataTable(Me.Repository, SqlGUID(rep.CurrentWell.WellDefn.HoleId), "Mineralogy")

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Const cFromDepth As String = "FromDepth"
            Const cToDepth As String = "ToDepth"
            Const cIllite As String = "Illite"
            Const cChlorite As String = "Chlorite"
            Const cKaolin As String = "Kaolin"
            Const cSmectite As String = "Smectite"
            Const cQuartz As String = "Quartz"
            Const cPlagioclase As String = "Plagioclase"
            Const cKfeldspar As String = "Kfeldspar"
            Const cApatite As String = "Apatite"
            Const cCalcite As String = "Calcite"
            Const cDolomite As String = "Dolomite"
            Const cSiderite As String = "Siderite"
            Const cAcidInsolube As String = "AcidInsolube"

            SetReportFormat(cFromDepth, "0.00")
            SetKeyOverride(cFromDepth, "FTiR_OtherFromDepth")

            SetReportFormat(cToDepth, "0.00")
            SetKeyOverride(cToDepth, "FTiR_OtherToDepth")

            SetReportFormat(cIllite, "0.00")
            SetReportFormat(cChlorite, "0.00")
            SetReportFormat(cKaolin, "0.00")
            SetReportFormat(cSmectite, "0.00")
            SetReportFormat(cQuartz, "0.00")
            SetReportFormat(cPlagioclase, "0.00")
            SetReportFormat(cKfeldspar, "0.00")
            SetReportFormat(cApatite, "0.00")
            SetReportFormat(cCalcite, "0.00")
            SetReportFormat(cDolomite, "0.00")
            SetReportFormat(cSiderite, "0.00")
            SetReportFormat(cAcidInsolube, "0.00")

            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR GeoMin Mineralogy Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRGeoMinMineralogyData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_FTiR"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Daily Geological Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the GeoMin Mineralogy Data for a well"
        End Get
    End Property
End Class

'Public Class OrderAlias
'    Public ColumnName As String
'    Public Aliass As String
'    Public Value As Double
'End Class

