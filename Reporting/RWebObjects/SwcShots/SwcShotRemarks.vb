Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SwcShotRemarks
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        SELECT  
                            R.WRAuto AS 'FilterKey', 
                            R.Comments
                        FROM 
                            Wireline_Run_Table R
                            INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto 
                            INNER JOIN tblSideTrack AS ST ON B.HoleID = ST.HoleID
                        WHERE 
                            <%= createSQLFilter("R.WRAuto") %> AND ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND R.WRAuto IN (Select Distinct BB.WRAuto From SWC_Shot_Table BB Where BB.WRAuto  IN <%= createSQLFilter("", True) %>)  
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
            Return "SWC Shot Remarks"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SWCShotsRemarksData"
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
            Return "Contains the SWC Shots remarks for a well"
        End Get
    End Property
End Class
