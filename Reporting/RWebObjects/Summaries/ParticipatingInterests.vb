Imports System.Data.SqlClient

Public Class ParticipatingInterests
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            WellType,
                            Partner, 
                            Block_Interest, 
                            Participating_Interest 
                        FROM 
                            Well_Partner_Table, 
                            tblSidetrack
                        WHERE  
                            tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND  
                            tblSidetrack.HoleID = Well_Partner_Table.HoleID
                        ORDER BY 
                            ko_depth, 
                            Participating_Interest DESC
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Participating Interests"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "ParticipatingInterests"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Partner_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the participating interests details for a well"
        End Get
    End Property


End Class
