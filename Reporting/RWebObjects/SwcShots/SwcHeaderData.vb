Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SwcHeaderData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//ARS-20120116
            '//add this line into query
            'ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND
            Dim sql = <temp>
                        SELECT 
                            WR.WRAuto AS 'FilterKey', 
                            WR.Run_Number, 
                            WR.Run_Date, 
                            WH.Suite, 
                            WH.Engineers, 
                            WH.Witnesses, 
                            WH.Bit_Size,
                            W.Well, 
                            W.Contract_Operator, 
                            MC.ContractorName, 
                            ST.WellType 
                        FROM 
                            Wireline_Run_Table AS WR 
                            INNER JOIN Wireline_Header_Table AS WH ON WR.WHAuto = WH.WHAuto
                            INNER JOIN tblSideTrack AS ST ON WH.HoleID = ST.HoleID
                            INNER JOIN LU_ContractorTypeLink AS CTL ON WH.ContractorTypeLinkID = CTL.ContractorTypeLinkID
                            INNER JOIN Well_Table AS W ON ST.WellID = W.Seq
                            INNER JOIN LU_MasterContractors AS MC ON CTL.ContractorID = MC.ContractorID
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            <%= createSQLFilter("WR.WRAuto") %> AND
                            WR.WRAuto IN (Select Distinct BB.WRAuto From SWC_Shot_Table BB Where BB.WRAuto  IN <%= createSQLFilter("", True) %>) 
                    </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("Bit_Size", "0.000")
            SetKeyOverride("Bit_Size", "Wireline_Header_TableBit_Size")

            ''Custom properties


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
            Return "SWC Shots Header Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SWCShotsHeaderData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "SWC Shots"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the SWC Shots header data for a well"
        End Get
    End Property
End Class
