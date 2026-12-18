Imports System.Data.SqlClient

Public Class WirelineSampleHydrocarbonGas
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
                            GS.SampleNo,
                            GS.vol,
                            GS.density,
                            GS.c1,
                            GS.c2,
                            GS.c3,
                            GS.ic4,
                            GS.nc4,
                            GS.ic5,
                            GS.nc5,
                            GS.c6plus,
                            GS.co2,
                            GS.h2s,
                            GS.comments,
                            WST.WSAuto,
                            tblWLSTCodes.STDesc AS 'Sample_Type'
                        FROM 
                            Wireline_Pressure_Data_Table AS WPD 
                            INNER JOIN Wireline_Run_Table AS R ON WPD.WRAuto = R.WRAuto 
                            INNER JOIN Wireline_Sample_Table AS WST ON WST.WPDAuto = WPD.WPDAuto 
                            INNER JOIN tblWLGSamples AS GS ON GS.WSAuto = WST.WSAuto 
                            INNER JOIN tblWLSTCodes ON tblWLSTCodes.STAuto = GS.Sample_type 
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("R.WRAuto") %> AND 
                            WST.WSAuto IN (
                                SELECT 
                                    WSAuto   
                                FROM 
                                    Wireline_Pressure_Data_Table AS WPD, 
                                    Wireline_Run_Table AS R2, 
                                    Wireline_Sample_Table AS WST  
                                WHERE
                                    R2.WRAuto = R.WRAuto AND 
                                    WPD.WRAuto = R2.WRAuto AND 
                                    WST.WPDAuto = WPD.WPDAuto  
                            )  AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            R.WRAuto, 
                            GS.SampleNo ASC
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("vol", "0.00")
            SetReportFormat("density", "0.00")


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
            Return "Wireline Sample Hydrocarbon Gas"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineSampleHydrocarbonGas"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "tblWLGSamples"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Sampling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line hydrocarbon gas sampling header data for a well"
        End Get
    End Property
End Class
