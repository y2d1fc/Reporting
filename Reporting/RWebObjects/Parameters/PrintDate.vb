Imports System.Data.SqlClient

Public Class PrintDate
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            Convert(DateTime, GetDate()) as 'PrintDate' 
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
            Return "Print Date"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "PrintDate"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Parameters"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains get print date"
        End Get
    End Property
End Class
