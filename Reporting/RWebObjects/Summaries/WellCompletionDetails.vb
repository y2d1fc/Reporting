Imports System.Data.SqlClient

Public Class WellCompletionDetails
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        '20130128 YFC
        'Add Field PlugName Field

        Try
            Dim sql = <temp>
                        SELECT 
                            PTAuto, 
                            HoleID, 
                            Seq, 
                            Plug_Number,
                            Plug_Name, 
                            Bottom, 
                            Top_Plug, 
                            Comments     
                        FROM 
                            Well_Abandonment_Plug_Table 
                        WHERE 
                            HoleId = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Seq ASC
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Top_Plug", "0.00")
            SetReportFormat("Bottom", "0.00")





            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Seq"
                        bp.DisplayName = "Sequence"

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Completion Details"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellCompletionDetails"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Abandonment_Plug_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the completion details for a well"
        End Get
    End Property

End Class
