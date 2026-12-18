Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class RotaryCoringSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            tblMcores.WRAuto,
                            tblMcores.coreno,
                            tblMcores.core_depth,
                            tblMcores.summary,
                            tblMcores.rec_length, 
                            tblMcores.rec_quality,
                            tblMcores.comments,
                            Wireline_Run_Table.Run_Number, 
                            Wireline_Run_Table.Run_Date,
                            Wireline_Run_Table.Tool_String,
                            Wireline_Header_Table.Suite, 
                            tblSideTrack.WellID,
                            tblSideTrack.WellType
                        FROM 
                            tblMcores AS tblMcores 
                            INNER JOIN Wireline_Run_Table ON tblMcores.WRAuto = Wireline_Run_Table.WRAuto
                            INNER JOIN Wireline_Header_Table AS Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto
                            INNER JOIN tblSideTrack AS tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN Well_Table AS Well_Table ON tblSideTrack.WellID = Well_Table.Seq
                        WHERE 
                            tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Suite,
                            Run_Number,
                            coreno
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("core_depth", "0.0")
            SetReportFormat("rec_length", "0.00")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "coreno"
                        bp.DisplayName = "Core #"
                    Case "rec length"
                        bp.DisplayName = "Recovered Length"

                    Case "rec quality"
                        bp.DisplayName = "Core Quality"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Rotary Coring Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "RotaryCoringSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "tblMcores"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Rotary Coring Summary for a well"
        End Get
    End Property
End Class
