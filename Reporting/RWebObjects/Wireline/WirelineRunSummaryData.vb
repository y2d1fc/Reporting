Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WirelineRunSummaryData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim sql = <temp>
                        SELECT 
                            Wireline_Run_Table.WHAuto AS 'FilterKey',
                            Wireline_Header_Table.Suite, 
                            Run_Number,
                            Log_From_Depth,
                            Log_To_Depth,
                            Repeat_From_Depth,
                            Repeat_to_Depth, 
                            Wireline_Run_Table.Comments,
                            Tool_String,
                            Date_Time_On_Bottom,
                            A.WirelineClassDescription,
                            B.WirelineSubClassDescription
                        FROM 
                            Wireline_Run_Table 
                            LEFT JOIN LU_WirelineClass A ON  Wireline_Run_Table.WirelineRunClassId = A.WirelineClassId
                            LEFT JOIN  LU_WirelineSubClass B ON  Wireline_Run_Table.WirelineRunClassId = B.WirelineClassId AND Wireline_Run_Table.WirelineRunSubClassId = B.WirelineSubClassId
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("Wireline_Run_Table.WHAuto") %> AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Wireline_Run_Table.WHAuto, 
                            Run_Number, 
                            Date_Time_On_Bottom
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Log_From_Depth", "0.0")
            SetReportFormat("Log_To_Depth", "0.0")
            SetReportFormat("Repeat_From_Depth", "0.0")
            SetReportFormat("Repeat_To_Depth", "0.0")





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
            Return "Wireline Run Summary Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineRunSummaryData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline Run Summary data for a well"
        End Get
    End Property
End Class
