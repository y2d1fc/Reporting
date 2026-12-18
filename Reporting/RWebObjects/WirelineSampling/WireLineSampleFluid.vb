Imports System.Data.SqlClient

Public Class WirelineSampleFluid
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
                            WS.SampleNo,
                            WS.vol,
                            WS.density,
                            WS.colour,
                            WS.fluor,
                            WS.NO3,
                            WS.pH,
                            WS.Cl, 
                            WS.K,
                            WS.tracer,
                            WS.Rw,
                            WS.RwTemp,
                            WS.comments,
                            WST.WSAuto,
                            tblWLSTCodes.STDesc AS 'Sample_Type' 
                        FROM 
                            Wireline_Pressure_Data_Table AS WPD 
                            INNER JOIN Wireline_Run_Table AS R ON WPD.WRAuto = R.WRAuto 
                            INNER JOIN Wireline_Sample_Table AS WST ON WST.WPDAuto = WPD.WPDAuto 
                            INNER JOIN tblWLWSamples AS WS ON WS.WSAuto = WST.WSAuto 
                            INNER JOIN tblWLSTCodes ON tblWLSTCodes.STAuto = WS.Sample_type 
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
                            ) AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            R.WRAuto, 
                            WS.SampleNo ASC
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("vol", "0.00")
            SetReportFormat("density", "0.00")
            SetReportFormat("Cl", "0.00")


            SetReportFormat("K", "0.00")

            SetReportFormat("pH", "0.00")
            SetReportFormat("NO3", "0.00")
            SetReportFormat("Rw", "0.000")
            SetReportFormat("RwTemp", "0.00")



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "SampleNo"
                        bp.DisplayName = "Sample #"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Sample Fluid"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineSampleFluid"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "tblWLWSamples"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Sampling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line fluid sampling header data for a well"
        End Get
    End Property
End Class
