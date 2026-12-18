Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SideWallCoreShotSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            SWC_Shot_Table.WRAuto, 
                            SWC_Shot_Table.SWC_Number, 
                            SWC_Shot_Table.SWC_Depth, 
                            SWC_Shot_Table.Shot_Type, 
                            SWC_Shot_Table.Result, 
                            SWC_Shot_Table.Comments, 
                            SWC_Shot_Table.Summary, 
                            Wireline_Run_Table.Run_Number, 
                            Wireline_Run_Table.Run_Date, 
                            Wireline_Run_Table.Tool_String, 
                            Wireline_Header_Table.Suite, 
                            tblSideTrack.WellID, 
                            tblSideTrack.WellType 
                        FROM 
                            SWC_Shot_Table 
                            INNER JOIN Wireline_Run_Table ON SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto
                            INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleId = tblSideTrack.HoleId 
                        WHERE 
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Suite,
                            Run_Number,
                            SWC_Number
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("SWC_Depth", "0.0")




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
            Return "Side Wall Core Shot Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SideWallCoreShotSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "SWC_Shot_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Side Wall Core Shot Summary for a well"
        End Get
    End Property
End Class
