Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class RotarySwcData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim sql = <temp>
                        SELECT 
                            R.WRAuto AS 'FilterKey',
                            Wireline_Header_Table.Suite,
                            R.Run_number, 
                            C.coreno,
                            C.core_depth,
                            C.coring_time,
                            C.bit_travel,
                            C.pc_cut,
                            C.cut_length, 
                            C.rec_length,
                            C.rec_quality,
                            C.sep_disk,
                            C.sep_disk_type,
                            C.comments 
                        FROM 
                            tblMcores AS C 
                            INNER JOIN Wireline_Run_Table AS R ON C.WRAuto = R.WRAuto
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("R.WRAuto") %>  AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            R.WRAuto, 
                            C.coreno
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("core_depth", "0.0")
            SetReportFormat("coring_time", "0.0")

            SetReportFormat("bit_travel", "0.00")
            SetReportFormat("pc_cut", "0.00")
            SetReportFormat("cut_length", "0.00")
            SetReportFormat("rec_length", "0.00")




            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "coreno"
                        bp.DisplayName = "Core #"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Rotary SWC Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "RotarySWCData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "tblMcores"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Rotary SWC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Rotary SWC data for a well"
        End Get
    End Property
End Class
