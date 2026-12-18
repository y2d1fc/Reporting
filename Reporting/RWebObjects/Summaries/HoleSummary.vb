Imports System.Data.SqlClient

Public Class HoleSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)
        Try
            Dim sql = <temp>
                        SELECT 
                            WellType,
                            WCAuto, 
                            Well_Casing_Table.HoleID, 
                            Well_Casing_Table.Seq, 
                            String, 
                            Shoe, 
                            Weight, 
                            Casing_ID, 
                            Casing_OD, 
                            Hole_Size, 
                            Shoe_Depth_TVDRT, 
                            Casing_Grade, 
                            Casing_Thread, 
                            Hole_Depth, 
                            Hole_Depth_TVDRT, 
                            Integrity_Test, 
                            Test_Type_Code, 
                            Test_Depth, 
                            Test_Depth_TVDRT as Test_Depth_TVD,
                            TestDateTime, 
                            CsgSetDateTime,
                            Hole_Comments
                        FROM 
                            Well_Casing_Table,
                            tblSidetrack 
                        WHERE 
                            tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            tblSidetrack.HoleID = Well_Casing_Table.HoleID
                        ORDER BY 
                            ko_depth,
                            Well_Casing_Table.Seq 
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Hole_Size", "0.0000")
            SetReportFormat("Hole_Depth", "0.0")
            SetReportFormat("Hole_Depth_TVDRT", "0.0")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "Seq"
                        bp.DisplayName = "Sequence"

                    Case "TestDateTime"
                        bp.DisplayName = "Integrity Test Date"

                    Case "CsgSetDateTime"
                        bp.DisplayName = "Casing Set Date"


                End Select


                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Hole Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "HoleSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Casing_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the hole summary for a well"
        End Get
    End Property

End Class
