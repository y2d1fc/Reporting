Imports System.Data.SqlClient

Public Class DrillingSupervisor
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        Select Distinct A.FName as FirstName, A.SName as SurName, A.FName + ' ' + A.SName as FullName, isnull(B.PositionDesc,'') as PositionDesc, B.PositionType  From People A
                        Inner Join LU_Positions B on A.PositionID = B.PositionID 
                        Where B.PositionType =  'Drilling Supervisor' 
                          And A.WellID  = <%= SqlGUID(wellDefn.WellId) %>
                        Order By A.SName ASC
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
            'Throw New Exception("database error", ex)
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Function createDisplayName(ByVal colName As String) As String
        Return colName.Replace("_", " ")
    End Function

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "People"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "Personnel"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the drilling supervisor"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "DrillingSupervisor"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Drilling Supervisor"
        End Get
    End Property
End Class
