Option Strict On

Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WirelineOperationsData
    Inherits BaseClass


    Private Function createDT() As DataTable
        Dim dt As DataTable = New DataTable()
        Dim dc As DataColumn
        'Dim dr As DataRow

        dc = New DataColumn("FilterKey")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        dc = New DataColumn("Suite")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Event_Date_Time_From")
        dc.DataType = System.Type.GetType("System.DateTime")
        dt.Columns.Add(dc)

        dc = New DataColumn("Event_Time_From")
        dc.DataType = System.Type.GetType("System.DateTime")
        dt.Columns.Add(dc)

        dc = New DataColumn("Event_Time_To")
        dc.DataType = System.Type.GetType("System.DateTime")
        dt.Columns.Add(dc)

        dc = New DataColumn("Elapsed_Time")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Cuml_Time")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("OpsEvent")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Run_Number")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Tool_String")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Seq")
        dc.DataType = System.Type.GetType("System.Int32")
        dt.Columns.Add(dc)

        dc = New DataColumn("Event_Description")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Log_Description")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        Return dt
    End Function

    Private Function addRow(ByVal intI As Integer, ByVal dtRows As DataTable, ByVal cummulative As Double, ByVal dt As DataTable) As DataTable
        Dim dr As DataRow
        dr = dt.NewRow()
        dr("FilterKey") = dtRows.Rows(intI)("FilterKey")
        dr("Suite") = dtRows.Rows(intI)("Suite")
        dr("Event_Date_Time_From") = dtRows.Rows(intI)("Event_Date_Time_From")
        dr("Event_Time_From") = dtRows.Rows(intI)("Event_Time_From")
        dr("Event_Time_To") = dtRows.Rows(intI)("Event_Time_To")
        dr("Elapsed_Time") = dtRows.Rows(intI)("Elapsed_Time")
        dr("Cuml_Time") = cummulative
        dr("OpsEvent") = dtRows.Rows(intI)("OpsEvent")
        dr("Run_Number") = dtRows.Rows(intI)("Run_Number")
        dr("Tool_String") = dtRows.Rows(intI)("Tool_String")
        dr("Seq") = dtRows.Rows(intI)("Seq")
        dr("Event_Description") = dtRows.Rows(intI)("Event_Description")
        dr("Log_Description") = dtRows.Rows(intI)("Log_Description")

        dt.Rows.Add(dr)

        Return dt
    End Function

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim sql = <temp>
                        SELECT 
                            Wireline_Run_Table.WHAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite, 
                            Wireline_Ops_Table.Event_Date_Time_From,
                            Wireline_Ops_Table.Event_Time_From,
                            Wireline_Ops_Table.Event_Time_To, 
                            Wireline_Ops_Table.Elapsed_Time,
                            Round(Wireline_Ops_Table.Elapsed_Time/3600, 2) as Time,
                            Wireline_Ops_Table.Event_Description AS OpsEvent,  
                            Wireline_Run_Table.Run_Number,
                            Wireline_Run_Table.Tool_String, 
                            Wireline_Run_Table.Seq, 
                            Wireline_Event_Codes.Event_Description,
                            Wireline_Log_Codes.Log_Description
                        FROM
                            Wireline_Ops_Table 
                            INNER JOIN Wireline_Run_Table ON Wireline_Ops_Table.WRAuto = Wireline_Run_Table.WRAuto
                            INNER JOIN Wireline_Event_Codes ON Wireline_Ops_Table.WEAuto = Wireline_Event_Codes.WEAuto
                            INNER JOIN Wireline_Log_Codes ON Wireline_Event_Codes.LCAuto = Wireline_Log_Codes.LCAuto
                            INNER JOIN Wireline_Header_Table on Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("Wireline_Run_Table.WHAuto") %>  AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Wireline_Run_Table.WHAuto,  
                            Wireline_Run_Table.Run_Number, 
                            Wireline_Ops_Table.Event_Date_Time_From,
                            Wireline_Ops_Table.Event_Time_From,
                            Wireline_Ops_Table.Event_Time_To
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            Dim dtCreateDT As DataTable = createDT()
            Dim suite As String = ""
            Dim run As String = ""
            Dim dblCummulative As Double = 0
            For intI As Integer = 0 To dt.Rows.Count - 1
                If suite <> dt.Rows(intI)("Suite").ToString.Trim Then
                    suite = dt.Rows(intI)("Suite").ToString.Trim
                    run = dt.Rows(intI)("Run_Number").ToString.Trim
                    dblCummulative = 0
                    dblCummulative = CDbl(dt.Rows(intI)("Time"))
                Else
                    If run <> dt.Rows(intI)("Run_Number").ToString.Trim Then
                        run = dt.Rows(intI)("Run_Number").ToString.Trim
                        dblCummulative = 0
                        dblCummulative = CDbl(dt.Rows(intI)("Time"))
                    Else
                        dblCummulative += CDbl(dt.Rows(intI)("Time"))
                    End If
                End If

                dtCreateDT = addRow(intI, dt, dblCummulative, dtCreateDT)
            Next

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtCreateDT)

            'loop thru and populate data for the default properties
            LoadData(dtCreateDT)

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)




            SetReportFormat("Event_Time_From", "HH.mm")
            SetReportFormat("Event_Time_To", "HH.mm")
            SetReportFormat("Elapsed_Time", "0.00")

            ''Custom properties
            'Dim eventDateTimeFromProp As BaseProperty = GetProperty("Event_Date_Time_From")
            'Dim eventTimeFromProp As BaseProperty = GetProperty("Event_Time_From")
            'Dim elapsedTimeProp As BaseProperty = GetProperty("Elapsed_Time")
            'Dim runNoProp As BaseProperty = GetProperty("Run_Number")
            'Dim cumulativeDbl = New Dictionary(Of String, Double)

            'Dim cumulativePropList(0 To dt.Rows.Count - 1) As BaseProperty.ValueObject

            'If dt.Rows.Count > 0 Then

            '    ' Force Cuml_Time to be evaluated in time order
            '    For Each i In Enumerable.Range(0, dt.Rows.Count).OrderBy(Function(j) CDate(eventDateTimeFromProp.BaseValues(j).BaseValue).Ticks + CDate(eventTimeFromProp.BaseValues(j).BaseValue).Ticks)
            '        Dim currentRun = CStr(BaseClass.CToString(runNoProp.BaseValues(i).BaseValue))

            '        If Not cumulativeDbl.ContainsKey(currentRun) Then cumulativeDbl(currentRun) = 0.0
            '        cumulativeDbl(currentRun) += CDbl(elapsedTimeProp.BaseValues(i).GetValueOrDefault(0.0))

            '        cumulativePropList(i) = New BaseProperty.ValueObject(cumulativeDbl(currentRun), False, elapsedTimeProp.BaseValues(i).BaseKey)
            '    Next
            '    PropertyList.Add(New DoubleProperty("Cuml_Time", "Cuml_Time", Me, cumulativePropList.ToList))

            'End If
            'SetKeyOverride("Cuml_Time", elapsedTimeProp.LookupKey)
            SetReportFormat("Cuml_Time", "0.00")



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "OpsEvent"
                        bp.DisplayName = "Ops Event"
                    Case "Seq"
                        bp.DisplayName = "Sequence"

                    Case "Cuml_Time"
                        bp.DisplayName = "Cumulative Time"


                End Select

                bp.ParentName = CStr(InternalName)
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Operations Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineOperationsData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Ops_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline operations data for a well"
        End Get
    End Property
End Class
