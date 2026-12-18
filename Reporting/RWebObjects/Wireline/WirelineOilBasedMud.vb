Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WirelineOilBasedMud
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole ID
            Dim sql = <temp>
                        SELECT 
                            Wireline_Mud_Table.WHAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite, 
                            Date_Mud_Check, 
                            Mud_Type, 
                            Mud_Name, 
                            Mud_Weight, 
                            Mud_Fluid_Loss, 
                            Electrical_Stability,
                            Ester_Water_Ratio, 
                            WP_Salinity, 
                            WP_CaCL2, 
                            Sample_From, 
                            Date_Time_Circ_Stopped, 
                            Circ_Time 
                        FROM 
                            Wireline_Mud_Table 
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = Wireline_Mud_Table.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("Wireline_Mud_Table.WHAuto") %> AND 
                            Mud_Type = 'O' AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Wireline_Mud_Table.WHAuto, 
                            Date_Mud_Check
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Date_Time_Circ_Stopped", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Circ_Time", "0.00")
            SetReportFormat("MudWeight", "0.00")

            SetReportFormat("WP_CaCl2", "0")
            SetReportFormat("Mud_Fluid_Loss", "0.00")
            SetReportFormat("Electrical_Stability", "0.00")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WP Salinity"
                        bp.DisplayName = "Water Phase Salinity"
                    Case "WP CaCL2"
                        bp.DisplayName = "Water Phase CaCl2"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Oil Based Mud"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineOilBasedMud"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Mud_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline Oil Based mud data for a well"
        End Get
    End Property
End Class
