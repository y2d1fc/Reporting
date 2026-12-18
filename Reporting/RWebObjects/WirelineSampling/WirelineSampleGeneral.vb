Imports System.Data.SqlClient

Public Class WirelineSampleGeneral
    Inherits BaseClass


    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim rt As Double = wellDefn.RigRtAboveDatum

            Dim sql = <temp>
                SELECT DISTINCT
                    R.WRAuto AS 'FilterKey', 
                    Well_Table.Well,
                    Well_Table.Water_Depth,
                    Well_Table.Rig_RT_above_Datum, 
                    Well_Table.GL_Elevation, 
                    Wireline_Header_Table.Bit_Size,
                    Wireline_Header_Table.Drillers_Depth,
                    Wireline_Header_Table.Loggers_Depth,
                    Wireline_Header_Table.Suite,
                    R.Run_number,
                    R.Tool_String
                FROM
                    Wireline_Pressure_Data_Table AS WPD 
                    INNER JOIN Wireline_Run_Table AS R ON WPD.WRAuto = R.WRAuto 
                    INNER JOIN Wireline_Sample_Table AS WST ON WST.WPDAuto = WPD.WPDAuto 
                    INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto 
                    INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                    INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq 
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
              </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetLookupKeyFull("Rig_RT_above_Datum", "Well_Table")
            SetReportFormat("Rig_RT_above_Datum", "0.0")
            SetLookupKeyFull("GL_Elevation", "Well_Table")
            SetReportFormat("GL_Elevation", "0.0")
            SetLookupKeyFull("Water_Depth", "Well_Table")
            SetReportFormat("Water_Depth", "0.0")
            SetLookupKeyFull("Bit_Size", "Wireline_Header_Table")
            SetReportFormat("Bit_Size", "0.0")
            SetLookupKeyFull("Loggers_Depth", "Wireline_Header_Table")
            SetReportFormat("Loggers_Depth", "0.0")
            SetLookupKeyFull("Drillers_Depth", "Wireline_Header_Table")
            SetReportFormat("Drillers_Depth", "0.0")
            
            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Loggers_Depth"
                        bp.DisplayName = "Loggers Depth"
                End Select
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Sample General"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineSampleGeneral"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Pressure_Data_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline Sampling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the wire line sampling general data for a well"
        End Get
    End Property
End Class
