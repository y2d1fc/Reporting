Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

'//YFC 20120427
Public Class WirelineHornerHeader
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT  DISTINCT
                            Wireline_Run_Table.WMAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite, 
                            Wireline_Mud_Table.Date_Mud_Check, 
                            Wireline_Mud_Table.Date_Time_Circ_Stopped, 
                            Wireline_Mud_Table.Circ_Time,
                            Wireline_Mud_Table.WHAuto 
                        FROM 
                            Wireline_Run_Table 
                            RIGHT JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto
                            INNER JOIN Wireline_Mud_Table ON Wireline_Run_Table.WMAuto = Wireline_Mud_Table.WMAuto
                        WHERE Wireline_Header_Table.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Date_Mud_Check
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Circ_Time", "0.00")
            SetLookupKeyFull("Circ_Time", "Wireline_Mud_Table")

            SetReportFormat("Date_Time_Circ_Stopped", "dd-MMM-yyyy HH:mm")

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
            Return "Wireline Horner Header"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineHornerHeader"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "WirelineTemperature"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline temperature data for a well"
        End Get
    End Property
End Class
