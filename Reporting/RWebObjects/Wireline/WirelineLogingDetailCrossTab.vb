Imports System.Data.SqlClient

Public Class WirelineLogingDetailCrossTab
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT
	                        Wireline_Header_Table."WHAuto" AS 'FilterKey'	
	                        , Wireline_Log_Codes."Log_Description"
	                        , Wireline_Event_Codes."Event_Description" 
	                        , Wireline_Run_Table."Run_Number"
	                        , Sum(Round(Wireline_Ops_Table."Elapsed_Time"/3600, 2)) AS 'Time'
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                            AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
                        GROUP BY 
	                        Wireline_Header_Table."WHAuto"  
	                        , Wireline_Log_Codes."Log_Description"
	                        , Wireline_Event_Codes."Event_Description" 
	                        , Wireline_Run_Table."Run_Number" 	
                        ORDER By FilterKey 
	                  </temp>.Value


            Dim sqlColoumn = <temp>
                        SELECT DISTINCT
	                        Wireline_Run_Table."Run_Number"
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                            AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %>          
                        ORDER By 
                            Wireline_Run_Table."Run_Number" ASC
                      </temp>.Value

            Dim sqlRow = <temp>
                        SELECT DISTINCT
	                        Wireline_Header_Table."WHAuto" AS 'FilterKey'	
	                        , Wireline_Log_Codes."Log_Description"
	                        , Wireline_Event_Codes."Event_Description" 
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                            AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
                        ORDER BY 
	                        Wireline_Header_Table."WHAuto"  
	                        , Wireline_Log_Codes."Log_Description"
	                        , Wireline_Event_Codes."Event_Description"      
                      </temp>.Value

            Dim dtColoumn As New DataTable
            dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

            Dim dtRow As New DataTable
            dtRow = Me.Repository.GetDataTable(sqlRow)

            Dim dtAsli As New DataTable
            dtAsli = Me.Repository.GetDataTable(sql)


            Dim dtCrossTab As New DataTable
            If dtAsli.Rows.Count > 0 Then
                dtCrossTab = crossTab(dtAsli, dtColoumn, dtRow)
            End If


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtCrossTab)

            'loop thru and populate data for the default properties
            LoadData(dtCrossTab)

            'SetReportFormat("SubTotal", "0.00")
            'SetReportFormat("Total", "0.00")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Function crossTab(ByVal dtAsli As DataTable, ByVal dtColoumn As DataTable, ByVal dtRow As DataTable) As DataTable
        Dim dtCrossTab As DataTable
        Dim dcCrossTab As DataColumn
        Dim drCrossTab As DataRow

        Dim strCol0 As String
        Dim strCol1 As String
        Dim strCol2 As String
        Dim strFilter As String

        dtCrossTab = New DataTable("dtCrossTab")
        strCol0 = String.Empty
        strCol1 = String.Empty
        strFilter = String.Empty

        'Initial Create First Coloumn Not Name
        dcCrossTab = New DataColumn("FilterKey")
        dcCrossTab.DataType = System.Type.GetType("System.Guid")
        dtCrossTab.Columns.Add(dcCrossTab)

        dcCrossTab = New DataColumn("Class")
        dcCrossTab.DataType = System.Type.GetType("System.String")
        dtCrossTab.Columns.Add(dcCrossTab)

        dcCrossTab = New DataColumn("SubClass")
        dcCrossTab.DataType = System.Type.GetType("System.String")
        dtCrossTab.Columns.Add(dcCrossTab)



        For i As Integer = 0 To dtColoumn.Rows.Count - 1
            If strCol0 <> dtColoumn.Rows(i)(0).ToString() Then
                strCol0 = dtColoumn.Rows(i)(0).ToString
                dcCrossTab = New DataColumn(strCol0)
                dtCrossTab.Columns.Add(dcCrossTab)
            End If
        Next

        dcCrossTab = New DataColumn("Total")
        dtCrossTab.Columns.Add(dcCrossTab)

        strCol0 = String.Empty
        strCol1 = String.Empty
        strCol2 = String.Empty

        Dim blnFlagWriteClass As Boolean = False

        For i As Integer = 0 To dtRow.Rows.Count - 1
            strCol2 = dtRow.Rows(i)(2).ToString 'SubClass

            If strCol0 = String.Empty Then
                strCol0 = dtRow.Rows(i)(0).ToString 'Filter
                strCol1 = dtRow.Rows(i)(1).ToString 'Class
            ElseIf strCol0 <> dtRow.Rows(i)(0).ToString Then
                drCrossTab = dtCrossTab.NewRow
                drCrossTab("FilterKey") = strCol0
                drCrossTab("Class") = ""
                drCrossTab("SubClass") = "Subtotal"

                For j As Integer = 3 To dtCrossTab.Columns.Count - 2
                    drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
                Next

                drCrossTab("Total") = "0.00"
                dtCrossTab.Rows.Add(drCrossTab)



                drCrossTab = dtCrossTab.NewRow
                drCrossTab("FilterKey") = strCol0
                drCrossTab("Class") = "Total"
                drCrossTab("SubClass") = ""

                For j As Integer = 3 To dtCrossTab.Columns.Count - 2
                    drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
                Next

                drCrossTab("Total") = "0.00"
                dtCrossTab.Rows.Add(drCrossTab)

                strCol0 = dtRow.Rows(i)(0).ToString
                strCol1 = dtRow.Rows(i)(1).ToString
            Else
                If strCol1 <> dtRow.Rows(i)(1).ToString Then
                    drCrossTab = dtCrossTab.NewRow
                    drCrossTab("FilterKey") = strCol0
                    drCrossTab("Class") = ""
                    drCrossTab("SubClass") = "Subtotal"

                    For j As Integer = 3 To dtCrossTab.Columns.Count - 2
                        drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
                    Next

                    drCrossTab("Total") = "0.00"
                    dtCrossTab.Rows.Add(drCrossTab)

                    strCol1 = dtRow.Rows(i)(1).ToString
                End If
            End If

            drCrossTab = dtCrossTab.NewRow
            drCrossTab("FilterKey") = strCol0
            drCrossTab("Class") = strCol1
            drCrossTab("SubClass") = strCol2

            For j As Integer = 3 To dtCrossTab.Columns.Count - 2
                drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
            Next

            drCrossTab("Total") = "0.00"
            dtCrossTab.Rows.Add(drCrossTab)
            
        Next

        'Add Sub Total
        drCrossTab = dtCrossTab.NewRow
        drCrossTab("FilterKey") = strCol0
        drCrossTab("Class") = ""
        drCrossTab("SubClass") = "Subtotal"

        For j As Integer = 3 To dtCrossTab.Columns.Count - 2
            drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
        Next

        drCrossTab("Total") = "0.00"
        dtCrossTab.Rows.Add(drCrossTab)

        'Add Grand Total
        drCrossTab = dtCrossTab.NewRow
        drCrossTab("FilterKey") = strCol0
        drCrossTab("Class") = "Total"
        drCrossTab("SubClass") = ""

        For j As Integer = 3 To dtCrossTab.Columns.Count - 2
            drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
        Next

        drCrossTab("Total") = "0.00"
        dtCrossTab.Rows.Add(drCrossTab)

        strFilter = String.Empty
        strCol0 = String.Empty
        strCol1 = String.Empty
        strCol2 = String.Empty

        Dim dblValue As Double = 0
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            strFilter = dtCrossTab.Rows(i)(0).ToString() 'Filter
            strCol0 = dtCrossTab.Rows(i)(1).ToString() 'Class
            strCol1 = dtCrossTab.Rows(i)(2).ToString() 'Sub Class  
            For j As Integer = 3 To dtCrossTab.Columns.Count - 2
                strCol2 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

                For k As Integer = 0 To dtAsli.Rows.Count - 1
                    If strFilter = dtAsli.Rows(k)(0).ToString And strCol0 = dtAsli.Rows(k)(1).ToString And strCol1 = dtAsli.Rows(k)(2).ToString And strCol2 = dtAsli.Rows(k)(3).ToString Then
                        dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(4).ToString)
                        dtCrossTab.Rows(i)(strCol2) = dblValue.ToString("0.00")
                        dtCrossTab.AcceptChanges()
                    End If
                Next
            Next
        Next

        Dim sumRow As Double
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            sumRow = 0
            For j As Integer = 3 To dtCrossTab.Columns.Count - 1
                If j < dtCrossTab.Columns.Count - 1 Then
                    sumRow += System.Convert.ToDouble(dtCrossTab.Rows(i)(j).ToString)
                Else
                    dtCrossTab.Rows(i)("Total") = sumRow.ToString("0.00")
                    dtCrossTab.AcceptChanges()
                End If
            Next
        Next

        Dim sumSubCol As Double 'SubTotal
        Dim sumCol As Double 'Total
        For i As Integer = 3 To dtCrossTab.Columns.Count - 1
            sumSubCol = 0
            sumCol = 0
            For j As Integer = 0 To dtCrossTab.Rows.Count - 1
                If j < dtCrossTab.Rows.Count - 1 Then
                    sumCol += System.Convert.ToDouble(dtCrossTab.Rows(j)(i).ToString)
                    If dtCrossTab.Rows(j)(2).ToString = "Subtotal" Then
                        dtCrossTab.Rows(j)(i) = sumSubCol.ToString("0.00")
                        dtCrossTab.AcceptChanges()

                        sumSubCol = 0
                    ElseIf dtCrossTab.Rows(j)(1).ToString = "Total" Then
                        dtCrossTab.Rows(j)(i) = sumCol.ToString("0.00")
                        dtCrossTab.AcceptChanges()

                        sumCol = 0
                    Else
                        sumSubCol += System.Convert.ToDouble(dtCrossTab.Rows(j)(i).ToString)
                    End If
                Else
                    dtCrossTab.Rows(j)(i) = sumCol.ToString("0.00")
                    dtCrossTab.AcceptChanges()
                End If
            Next
        Next

        strCol1 = String.Empty
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            If i = 0 Then
                dtCrossTab.Rows(i)(1) = dtCrossTab.Rows(i)(1).ToString
                dtCrossTab.AcceptChanges()
            Else
                If dtCrossTab.Rows(i)(2).ToString = "Subtotal" Then
                    blnFlagWriteClass = True
                    strCol1 = dtCrossTab.Rows(i + 1)(1).ToString
                ElseIf dtCrossTab.Rows(i)(1).ToString = "Total" Then
                    blnFlagWriteClass = True
                    If i < dtCrossTab.Rows.Count - 1 Then
                        strCol1 = dtCrossTab.Rows(i + 1)(1).ToString
                    End If

                Else
                    If blnFlagWriteClass = True Then
                        dtCrossTab.Rows(i)(1) = strCol1
                        dtCrossTab.AcceptChanges()
                        blnFlagWriteClass = False
                    Else
                        dtCrossTab.Rows(i)(1) = ""
                        dtCrossTab.AcceptChanges()
                    End If
                End If
            End If
        Next

        Return dtCrossTab


    End Function

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Logging Detail Crosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineLoggingDetailCrossTab"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains get Wireline Logging Detail Crosstab"
        End Get
    End Property
End Class
