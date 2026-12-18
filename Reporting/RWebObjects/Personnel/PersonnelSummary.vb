Imports System.Data.SqlClient

Public Class PersonnelSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            People.SName AS 'Family_Name', 
                            People.FName AS 'Given_Names', 
                            LU_MasterContractors_From_People.Comments AS 'Contractor_Comments',
                            LU_MasterContractors_From_People.ContractorName, 
                            LU_MasterContractors_From_People.Address1, 
                            LU_MasterContractors_From_People.Address2,
                            LU_MasterContractors_From_People.Address3, 
                            LU_MasterContractors_From_People.Country,
                            LU_MasterContractors_From_People.PostCode, 
                            LU_MasterContractors_From_People.State, 
                            People.Date_Off, 
                            People.Date_On,
                            People.Comments, 
                            LU_Positions.PositionDesc, 
                            LU_Positions.PositionType
                        FROM 
                            Well_Table 
                            INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID 
                            INNER JOIN People ON Well_Table.Seq = People.WellID 
                            LEFT OUTER JOIN LU_MasterContractors AS LU_MasterContractors_From_People ON LU_MasterContractors_From_People.ContractorID = People.ContractorID
                            LEFT OUTER JOIN LU_Positions ON LU_Positions.PositionID = People.PositionID 
                        WHERE
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY
                            People.SName, 
                            People.FName
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "ContractorName"
                        bp.DisplayName = "Contractor Name"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Personnel Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "People"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "People"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Personnel"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the personnel details for a well"
        End Get
    End Property


End Class
