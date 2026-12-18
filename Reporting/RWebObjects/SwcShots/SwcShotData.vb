Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SwcShotData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        SELECT  
                            R.WRAuto AS 'FilterKey', 
                            ST.Shot_Number,
                            ST.SWC_Number,
                            ST.SWC_Depth,
                            ST.Bullet_Type,
                            ST.Ring_Size, 
                            ST.Charge_Size,
                            ST.GR,
                            ST.Sonic_Delta_t,
                            ST.Caliper_Size,
                            ST.Expected_Lithology,
                            ST.Shot_Type,
                            ST.Tension_Pull,
                            ST.Result,
                            ST.Recovery_Length,
                            ST.Recovery_Quality,
                            ST.Comments,
                            R.Run_Number 
                        FROM 
                            SWC_Shot_Table AS ST 
                            INNER JOIN Wireline_Run_Table AS R ON ST.WRAuto = R.WRAuto
                            INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto 
                            INNER JOIN tblSideTrack AS SW ON B.HoleID = SW.HoleID
                        WHERE 
                            <%= createSQLFilter("R.WRAuto") %> AND SW.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            R.WRAuto, 
                            ST.Shot_Number
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("SWC_Depth", "0.00")
            SetReportFormat("Charge_Size", "0.00")
            SetReportFormat("GR", "0.0")
            SetReportFormat("Sonic_Delta_t", "0.0")
            SetReportFormat("Caliper_Size", "0.0")
            SetReportFormat("Tension_Pull", "0.0")

            SetReportFormat("Recovery_Length", "0.00")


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
            Return "SWC Shot Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SWCShotsShotData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "SWC_Shot_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "SWC Shots"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the SWC Shots data for a well"
        End Get
    End Property
End Class
