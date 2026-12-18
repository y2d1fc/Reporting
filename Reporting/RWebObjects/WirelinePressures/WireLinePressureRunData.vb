Imports System.Data.SqlClient

Public Class WirelinePressureRunData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        SELECT 
                            WRAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite, 
                            Run_Number,
                            Tool_String,
                            Run_Date,
                            Date_Time_On_Bottom
                        FROM 
                            Wireline_Run_Table 
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= Me.createSQLFilter("WRAuto") %> AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Run_Date", "dd-MMM-yyyy HH:mm:ss")
            SetReportFormat("Date_Time_On_Bottom", "dd-MMM-yyyy HH:mm:ss")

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
            Return "Wireline Run Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineRunTable"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Pressures"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line pressure run data for a well"
        End Get
    End Property
End Class
