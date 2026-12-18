Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class RotarySwcGeneral
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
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
                            Wireline_Header_Table
                            INNER JOIN Wireline_Run_Table AS R ON Wireline_Header_Table.WHAuto = R.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq      
                        WHERE
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND
                            <%= createSQLFilter("R.WRAuto") %>
                        ORDER BY 
                            Wireline_Header_Table.Dates, 
                            Wireline_Header_Table.Suite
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

            SetReportFormat("Bit_Size", "0.0")
            SetReportFormat("Loggers_Depth", "0.0")
            SetReportFormat("Drillers_Depth", "0.0")
            
            


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Rotary SWC General"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "RotarySWCGeneral"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Rotary SWC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Rotary SWC General for a well"
        End Get
    End Property
End Class
