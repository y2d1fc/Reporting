Imports System.Data.SqlClient

Public Class LWDPressureRunData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        SELECT 
                            A.LWDHeader_ID AS 'FilterKey', 
                            'None' as Suite, 
                            RunNo as Run_Number,
                            ToolString_Desc as Tool_String,
                            ServiceDate,
                            DateTimeIn,
                            DateTimeOut
                        FROM 
                            LWD_HEADER A
                            INNER JOIN tblSideTrack B ON A.Hole_ID = B.HoleID
                            INNER JOIN LWD_TIME_DATA C ON A.LWDHeader_ID = C.LWDHeader_ID
                        WHERE 
                            <%= Me.createSQLFilter("A.LWDHeader_ID") %> AND B.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("ServiceDate", "dd-MMM-yyyy HH:mm:ss")
            SetReportFormat("DateTimeIn", "dd-MMM-yyyy HH:mm:ss")
            SetReportFormat("DateTimeOut", "dd-MMM-yyyy HH:mm:ss")
            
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
            Return "LWD Run Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDRunTable"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "LWD Pressures"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD pressure run data for a well"
        End Get
    End Property
End Class
