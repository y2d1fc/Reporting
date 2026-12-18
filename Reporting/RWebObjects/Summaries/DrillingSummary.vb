Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DrillingSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)

        Try
            'Ensure to set the filterKey for parameterised datasets
            Dim sql = <temp>
                        SELECT 
                            Drilling_Summary 
                        FROM  
                            Well_Table 
                        WHERE 
                            Seq = <%= SqlGUID(wellDefn.WellId) %>
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)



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
            Return "Drilling Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DrillingSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Drilling Summary for a well"
        End Get
    End Property
End Class
