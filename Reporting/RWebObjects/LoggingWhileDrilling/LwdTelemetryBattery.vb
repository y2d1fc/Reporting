Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdTelemetryBattery
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql =
                <temp>
                    SELECT 
                        LWD_TELEMETRY.LWDHeader_ID AS 'FilterKey',
                        LWD_HEADER.RunNo,  
                        ToolPower,
                        ToolBatteryType,
                        ToolBatteryAh_In,
                        ToolBatteryAh_Out,
                        ToolMemoryIn,
                        StartTimeDelay,
                        MinFlowRate,
                        ExpectedFlowRate,
                        PressureDrop,
                        ChokeSize,
                        MaxExpectedROP 
                    FROM 
                        LWD_TELEMETRY 
                        INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = LWD_TELEMETRY.LWDHeader_ID 
                    WHERE 
                        <%= createSQLFilter("LWD_TELEMETRY.LWDHeader_ID") %>
                </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("ToolBatteryAh_In", "0.0")
            SetReportFormat("ToolBatteryAh_Out", "0.0")
            SetReportFormat("MinFlowRate", "0")
            SetReportFormat("ExpectedFlowRate", "0")
            SetReportFormat("PressureDrop", "0")
            SetReportFormat("ChokeSize", "0.00")
            SetReportFormat("MaxExpectedROP", "0.0")





            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "ToolPower"
                        bp.DisplayName = "Tool Power"

                    Case "ToolBatteryType"
                        bp.DisplayName = "Tool Battery Type"

                    Case "ToolBatteryAh In"
                        bp.DisplayName = "Tool Power In"

                    Case "ToolBatteryAh Out"
                        bp.DisplayName = "Tool Power Out"
                    Case "ToolMemoryIn"
                        bp.DisplayName = "Tool Memory In"

                    Case "StartTimeDelay"
                        bp.DisplayName = "Start Time Delay"
                    Case "MinFlowRate"
                        bp.DisplayName = "Min Flow Rate"

                    Case "ExpectedFlowRate"
                        bp.DisplayName = "Expected Flow Rate"
                    Case "PressureDrop"
                        bp.DisplayName = "Pressure Drop"

                    Case "ChokeSize"
                        bp.DisplayName = "Choke Size"
                    Case "MaxExpectedROP"
                        bp.DisplayName = "Max Expected ROP"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Telemetry Battery"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDTelemetryBattery"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_TELEMETRY"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD telemetry battery data for a well"
        End Get
    End Property
End Class
