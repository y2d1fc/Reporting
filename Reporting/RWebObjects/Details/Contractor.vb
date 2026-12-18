Imports System.Data.SqlClient

Public Class Contractor
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        Select 
                            C.ContractorName, 
                            D.ContractorType, 
                            A.Equipment_Name, 
                            A.Equipment_Number, 
                            ISNULL(C.Address1, '') as Address 
                        from Contractors_Table A 
	                        inner join LU_ContractorTypeLink B on A.ContractorTypeLinkID = B.ContractorTypeLinkID  
	                        left join LU_MasterContractors C on B.ContractorID = C.ContractorID 
	                        left join LU_ContractorTypes D on B.ContractorTypeID = D.ContractorTypeID 
                        Where A.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY A.Seq ASC 
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "Contractors_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the contractor data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "ContractorData"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Contractor Data"
        End Get
    End Property
End Class
