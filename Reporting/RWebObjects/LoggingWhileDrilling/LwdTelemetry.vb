Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdTelemetry
    Inherits BaseClass

    'case when PulserPowerType is null then 'Battery And Turbine' when PulserPowerType = 0 then 'Battery' else 'Turbine' end as PulserPowerType,
    '                        case when ToolPower is null then 'Battery And Turbine' when ToolPower = 0 then 'Battery' else 'Turbine' end as ToolPower,

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
                            LWD_TELEMETRY.LWDHeader_ID AS 'FilterKey',
                            LWD_HEADER.RunNo, 
                            TelemetryType_Desc,
                            PulserPowerType,
                            ToolPower,
                            PulserFreq,
                            TelemetryRate,
                            PulserAh_In,
                            PulserAh_Out 
                        FROM 
                            LWD_TELEMETRY 
                            LEFT OUTER JOIN LU_LWD_TELEMETRYTYPES ON LWD_TELEMETRY.TelemetryType_ID = LU_LWD_TELEMETRYTYPES.TelemetryType_ID 
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = LWD_TELEMETRY.LWDHeader_ID 
                        WHERE 
                            <%= createSQLFilter("LWD_TELEMETRY.LWDHeader_ID") %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("PulserFreq", "0.00")
            SetReportFormat("TelemetryRate", "0.00")
            SetReportFormat("PulserAh_In", "0.00")
            SetReportFormat("PulserAh_Out", "0.00")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "TelemetryType Desc"
                        bp.DisplayName = "Telemetry Type"

                    Case "PulserPowerType"
                        bp.DisplayName = "Pulser Power"

                    Case "ToolPower"
                        bp.DisplayName = "Tool Power"

                    Case "PulserFreq"
                        bp.DisplayName = "Pulser Frequency"

                    Case "TelemetryRate"
                        bp.DisplayName = "Telemetry Rate"
                    Case "PulserAh In"
                        bp.DisplayName = "Pulser Power In"
                    Case "PulserAh Out"
                        bp.DisplayName = "Pulser Power Out"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Telemetry"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDTelemetry"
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
            Return "Contains the LWD telemetry data for a well"
        End Get
    End Property
End Class
