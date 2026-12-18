Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class CasingDataMultiWell
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository)
        MyBase.New(rep)

        Try
            Dim wellObject As WellObject = rep.CurrentWell
            Dim plist As List(Of DatasetParameter)
            Dim sql As String
            plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
            RecordParameterList(plist)

            sql = <temp>
                        SELECT 
                            tblSideTrack.HoleID AS 'FilterKey',
                            Wireline_Header_Table.Suite, 
                            Well_Casing_Table.String, 
                            Well_Casing_Table.Shoe, 
                            Well_Casing_Table.Weight, 
                            Well_Casing_Table.Casing_ID, 
                            Well_Casing_Table.Casing_OD, 
                            Well_Casing_Table.Hole_Size, 
                            Well_Casing_Table.Shoe_Depth_TVDRT, 
                            Well_Table.Seq 
                        FROM 
                            Well_Casing_Table 
                            INNER JOIN tblSideTrack AS tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID  And Wireline_Header_Table.Seq = Well_Casing_Table.Seq
                            INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq
                        WHERE 
                            <%= createSQLFilter("tblSidetrack.HoleID") %> AND 
                            Well_Casing_Table.Shoe &lt;= ISNULL(Wireline_Header_Table.Drillers_Shoe_Depth, 0) 
                          ORDER BY
                            Wireline_Header_Table.WHAuto
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Shoe", "0.0")
            SetReportFormat("Shoe_Depth_TVDRT", "0.0")
            SetReportFormat("Casing_OD", "0.000")
            SetReportFormat("Casing_ID", "0.0000")
            SetReportFormat("Weight", "0.00")
            SetReportFormat("Hole_Size", "0.0000")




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
            Return "Casing Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "CasingData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Casing_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "MultiWells"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline casing data for a well"
        End Get
    End Property
End Class
