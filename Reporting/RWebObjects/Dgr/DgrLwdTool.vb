Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DgrLwdTool
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT DISTINCT 
                            T.LWDHeader_ID AS 'FilterKey', 
                            LWD_HEADER.RunNo, 
                            T.ToolSN, 
                            T.DataRate, 
                            T.DataDensity, 
                            T.DistanceToBit, 
                            LL.LLSourceID,
                            Meas.ToolMeasType_Desc, 
                            Mnem.ToolMnemonic,
                            T.ToolMN,
                            Mnem.ToolMnemonic + ' (' + TS.ToolSpec_Desc + ') ' as Tool_Name,
                            T.Max_ROP,
                            LC.LWDClassDescription, 
                            LSC.LWDSubClassDescription, 
                            T.ToolDescription 
                        FROM 
                            LWD_TOOLS AS T 
                            LEFT JOIN LU_LWDClass LC ON T.LWDClassId = LC.LWDClassId
	                        LEFT JOIN LU_LWDSubClass LSC ON T.LWDClassId = LSC.LWDClassId AND T.LWDSubClassId = LSC.LWDSubClassId
                            INNER JOIN LU_LWD_TOOL_SPECS AS TS ON T.LU_Tool_ID = TS.ToolSpec_ID
                            LEFT OUTER JOIN Lessons_Learnt AS LL ON T.Tool_ID = LL.LLSourceID
                            INNER JOIN LU_LWD_TOOL_MEASTYPES AS Meas ON TS.ToolMeasType_ID = Meas.ToolMeasType_ID
                            INNER JOIN LU_LWD_TOOL_MNEMONICS AS Mnem ON TS.ToolMnemonic_Id = Mnem.ToolMnemonic_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = T.LWDHeader_ID 
                        WHERE 
                            <%= createSQLFilter("T.LWDHeader_ID") %>  AND
                            T.Hole_ID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                        ORDER BY
                            LWD_HEADER.RunNo
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("DistanceToBit", "0.00")
            SetReportFormat("DataRate", "0.00")
            SetReportFormat("DataDensity", "0.00")

            SetLookupKey("Max_ROP")
            SetReportFormat("Max_ROP", "0.00")





            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "ToolSN"
                        bp.DisplayName = "Tool Serial #"
                    Case "ToolMN"
                        bp.DisplayName = "Model #"
                    Case "Tool_Name"
                        bp.DisplayName = "Tool Name"
                    Case "DataRate"
                        bp.DisplayName = "Data Rate"

                    Case "DataDensity"
                        bp.DisplayName = "Data Density"

                    Case "DistanceToBit"
                        bp.DisplayName = "Distance To Bit"
                    Case "ToolMeasType Desc"
                        bp.DisplayName = "Tool Type"
                    Case "ToolMnemonic"
                        bp.DisplayName = "Tool Mnemonic"

                    Case "LWDClassDescription"
                        bp.DisplayName = "LWD Class Description"
                    Case "LWDSubClassDescription"
                        bp.DisplayName = "LWD Sub Class Description"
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
            Return "DGR LWD Tool"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRLWDTool"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_TOOLS"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "DGR Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the DGR LWD tool data for a well"
        End Get
    End Property

End Class
