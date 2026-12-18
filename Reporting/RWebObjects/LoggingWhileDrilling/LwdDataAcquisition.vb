Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdDataAcquisition
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        '//ARS-20120117
        '//added these 2 lines in query:
        '1. Meas.ToolMeasType_Desc
        '2. INNER JOIN LU_LWD_TOOL_MEASTYPES AS Meas ON TS.ToolMeasType_ID = Meas.ToolMeasType_ID

        Try
            Dim sql = <temp>
                        SELECT 
                            T.LWDHeader_ID AS 'FilterKey',
                            LWD_HEADER.RunNo, 
                            T.ToolDescription,
                            DA.LoggingType,
                            DA.LoggingMode,
                            DA.Start_Interval,
                            DA.End_Interval,
                            DA.Comments,
                            DQ.Data_Quality_Desc,
                            TM.ToolMnemonic,
                            Meas.ToolMeasType_Desc
                        FROM 
                            LWD_DATA_ACQUISITION AS DA 
                            INNER JOIN LWD_TOOLS AS T ON DA.Tool_ID = T.Tool_ID
                            LEFT OUTER JOIN LU_LWD_DATAQUALITY AS DQ ON DA.Data_Quality = DQ.Data_Quality_Id
                            INNER JOIN LU_LWD_TOOL_SPECS AS TS ON T.LU_Tool_ID = TS.ToolSpec_ID
                            INNER JOIN LU_LWD_TOOL_MNEMONICS AS TM ON TS.ToolMnemonic_Id = TM.ToolMnemonic_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = T.LWDHeader_ID 
                            INNER JOIN LU_LWD_TOOL_MEASTYPES AS Meas ON TS.ToolMeasType_ID = Meas.ToolMeasType_ID
                        WHERE 
                            <%= createSQLFilter("T.LWDHeader_ID") %>
                        ORDER BY 
                            DA.LoggingType,
                            DA.LoggingMode,
                            ToolData_ID
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Start_Interval", "0.00")
            SetReportFormat("End_Interval", "0.00")


            'Custom properties
            Dim loggingType As BaseProperty = GetProperty("LoggingType")
            Dim loggingMode As BaseProperty = GetProperty("LoggingMode")

            Dim startInt As BaseProperty = GetProperty("Start_Interval")
            Dim endInt As BaseProperty = GetProperty("End_Interval")


            Dim logTypePropList As New List(Of BaseProperty.ValueObject)
            Dim logModePropList As New List(Of BaseProperty.ValueObject)
            Dim intervalPropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim logTypeStr As String = "Real Time"
                    If Not loggingType.BaseValues(i).ValueIsNull Then
                        If CBool(loggingType.BaseValues(i).BaseValue) Then
                            logTypeStr = "Recorded"
                        End If
                    End If
                    logTypePropList.Add(New BaseProperty.ValueObject(logTypeStr, False, loggingType.BaseValues(i).BaseKey))

                    Dim logModeStr As String = "Drilling"
                    If Not loggingMode.BaseValues(i).ValueIsNull Then
                        If CBool(loggingMode.BaseValues(i).BaseValue) Then
                            'logTypeStr = "Wiping"  //ARS-20120117
                            logModeStr = "Wiping"
                        End If
                    End If
                    logModePropList.Add(New BaseProperty.ValueObject(logModeStr, False, loggingMode.BaseValues(i).BaseKey))


                    Dim interval As Double = 0
                    If Not startInt.BaseValues(i).ValueIsNull AndAlso Not endInt.BaseValues(i).ValueIsNull Then
                        interval = CDbl(endInt.BaseValues(i).BaseValue) - CDbl(startInt.BaseValues(i).BaseValue)
                        intervalPropList.Add(New BaseProperty.ValueObject(interval, False, startInt.BaseValues(i).BaseKey))
                    Else
                        intervalPropList.Add(New BaseProperty.ValueObject(interval, True, startInt.BaseValues(i).BaseKey))
                    End If


                Next

                PropertyList.Add(New StringProperty("LogType", "Log Type", Me, logTypePropList))
                PropertyList.Add(New StringProperty("LogMode", "Log Mode", Me, logModePropList))
                PropertyList.Add(New DoubleProperty("Interval", "Interval", Me, intervalPropList))

            End If

            SetReportFormat("Interval", "0.00")
            SetKeyOverride("Interval", BaseTableName + "Start_Interval")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "LoggingType"
                        bp.DisplayName = "Logging Type"

                    Case "LoggingMode"
                        bp.DisplayName = "Logging Mode"

                    Case "ToolMnemonic"
                        bp.DisplayName = "Tool Mnemonic"

                    Case "ToolMeasType Desc"
                        bp.DisplayName = "Tool Type"

                    Case "ToolDescription"
                        bp.DisplayName = "Tool Description"

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Data Acquisition"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDDataAcquisition"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_DATA_ACQUISITION"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD Data Acquisition data for a well"
        End Get
    End Property
End Class
