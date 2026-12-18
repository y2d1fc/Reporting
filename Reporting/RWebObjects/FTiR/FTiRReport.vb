Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty


Public Class FTiRReport
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository)
        MyBase.New(rep)

        Try
            Dim wellObject As WellObject = rep.CurrentWell
            'Dim plist As List(Of DatasetParameter)
            Dim sql As String
            'plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId)
            'RecordParameterList(plist)

            'sql = <temp>
            '          Select 
            '          HoleId as 'FilterKey',
            '          Introduction,
            '          Mineralogy,
            '          MineralogyTable,
            '          MineralogyChart,
            '          MineralogyPlots,
            '          Organics,
            '          OrganicsTable,
            '          OrganicsChart,
            '          OrganicsPlots,
            '          Brittleness,
            '          BrittlenessTable,
            '          BrittlenessChart,
            '          BrittlenessPlots,
            '          Summary
            '        From FTiR_Report
            '        Where <%= createSQLFilter("HoleId") %>
            '      </temp>.Value

            'sql = <temp>
            '          Select 
            '          Introduction,
            '          Mineralogy,
            '          MineralogyTable,
            '          MineralogyChart,
            '          MineralogyPlots,
            '          Organics,
            '          OrganicsTable,
            '          OrganicsChart,
            '          OrganicsPlots,
            '          Brittleness,
            '          BrittlenessTable,
            '          BrittlenessChart,
            '          BrittlenessPlots,
            '             Methodology,
            '             ThermalMaturity,    
            '          Summary
            '        From FTiR_Report
            '        Where HoleId = <%= SqlGUID(wellObject.WellDefn.HoleId) %>
            '      </temp>.Value

            sql = <temp>
                      Select 
                         Introduction,
	                     Mineralogy,
	                     MineralogyTable,
	                     MineralogyChart,
	                     MineralogyPlots,
	                     Organics,
	                     OrganicsTable,
	                     OrganicsChart,
	                     OrganicsPlots,
	                     Brittleness,
	                     BrittlenessTable,
	                     Methodology,
                         ThermalMaturity,
                         Results,    
                         Conclusions,
	                     Summary
                    From FTiR_Report
                    Where HoleId = <%= SqlGUID(wellObject.WellDefn.HoleId) %>
                  </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "GeoMin Report Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "FTiRReportData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "FTiR_Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "GeoMin"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the GeoMin Report Data for a well"
        End Get
    End Property
End Class
