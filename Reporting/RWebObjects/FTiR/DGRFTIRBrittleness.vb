Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DGRFTIRBrittleness
    Inherits BaseClass


    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim geominMethod As New FTIRMethod()
            Dim dt As DataTable = geominMethod.GetGeominDGRDataTable(Me.Repository, SqlGUID(rep.CurrentWell.WellDefn.HoleId), "Brittleness")

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Const cFromDepth As String = "FromDepth"
            Const cToDepth As String = "ToDepth"
            Const cBrittlenessJarvis As String = "BrittlenessJarvis"
            Const cGasStorageCapacity As String = "GasStorageCapacity"


            SetReportFormat(cFromDepth, "0.00")
            SetKeyOverride(cFromDepth, "FTiR_OtherFromDepth")

            SetReportFormat(cToDepth, "0.00")
            SetKeyOverride(cToDepth, "FTiR_OtherToDepth")

            SetReportFormat(cBrittlenessJarvis, "0.00")
            SetReportFormat(cGasStorageCapacity, "0.00")
            
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR GeoMin Brittleness Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRGeoMinBrittlenessData"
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
            Return "Contains the GeoMin Brittleness Data for a well"
        End Get
    End Property
End Class
