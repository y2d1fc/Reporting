Imports System.Data.SqlClient

Public Class LWDPressureToolData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        	SELECT 
                            LWD.LWDHeader_ID AS 'FilterKey', 
                            'None' as Suite,
                            convert(nvarchar(10),LWD.RunNo) as Run_number,
                            Tool_Type,
                            Probe_Type,
                            Probe_Diameter,
                            Quartz_Gauge_Type,
                            Tool_Configuration,
                            Strain_Gauge_Type,
                            Engineers, 
                            Witnesses, 
                            ContractorName,
                            LWD.Comments
                        FROM 
                            LWD_HEADER AS LWD
                            INNER JOIN LWD_Pressure_Header_Table WPT ON LWD.LWDHeader_ID = WPT.WRAuto 
                            INNER JOIN tblSideTrack ON LWD.Hole_ID = tblSideTrack.HoleID
                            INNER JOIN LU_MasterContractors CMC ON LWD.ServiceCo_ID = CMC.ContractorID
                        WHERE 
                            <%= Me.createSQLFilter("LWD.LWDHeader_ID") %> AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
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
            Return "LWD Tool Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDToolTable"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Pressure_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "LWD Pressures"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD pressure tool data for a well"
        End Get
    End Property
End Class
