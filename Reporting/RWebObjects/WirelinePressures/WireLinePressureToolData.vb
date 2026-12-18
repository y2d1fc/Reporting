Imports System.Data.SqlClient

Public Class WirelinePressureToolData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        SELECT 
                            WPH.WRAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite,
                            Wireline_Run_Table.Run_number,
                            Tool_Type,
                            Probe_Type,
                            Probe_Diameter,
                            Quartz_Gauge_Type,
                            Tool_Configuration,
                            Strain_Gauge_Type,
                            Engineers, 
                            Witnesses, 
                            ContractorName,
                            WPH.Comments
                        FROM 
                            Wireline_Pressure_Header_Table AS WPH
                            INNER JOIN Wireline_Run_Table ON Wireline_Run_Table.WRAuto = WPH.WRAuto
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN LU_ContractorTypeLink CTL ON Wireline_Header_Table.ContractorTypeLinkID = CTL.ContractorTypeLinkID
                            INNER JOIN LU_MasterContractors CMC ON CTL.ContractorID = CMC.ContractorID
                        WHERE 
                            <%= Me.createSQLFilter("WPH.WRAuto") %> AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Probe_Diameter", "0.0")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Tool Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineToolTable"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Pressure_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Pressures"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line pressure tool data for a well"
        End Get
    End Property
End Class
