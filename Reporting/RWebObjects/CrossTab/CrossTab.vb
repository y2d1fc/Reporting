Imports System.Data.SqlClient

Public Class CrossTab
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
                            O.LWDHeader_ID AS 'FilterKey',
                            C.Class_Name, 
                            SC.SubClass_Name, 
                            CONVERT(NUMERIC(19,2),CONVERT(NUMERIC(19,2), SUM(DATEDIFF(MI, O.DateTimeStart, O.DateTimeEnd)))/60) AS 'Hours'
                       FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                        WHERE 
                            <%= createSQLFilter("O.LWDHeader_ID") %>
                        GROUP BY 
                            O.LWDHeader_ID ,                      
							C.Class_Name,                              
							SC.SubClass_Name
                        ORDER BY 
                            FilterKey                  
                      </temp>.Value


            Dim sqlColoumn = <temp>
                        SELECT DISTINCT
                            C.Class_Name 
                        FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                        WHERE 
                            <%= createSQLFilter("O.LWDHeader_ID") %>
                        ORDER BY 
                            C.Class_Name                
                      </temp>.Value

            Dim dtColoumn As New DataTable
            dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

            Dim dtAsli As New DataTable
            dtAsli = Me.Repository.GetDataTable(sql)

            Dim dtCrossTab As New DataTable
            dtCrossTab = crossTab(dtAsli, dtColoumn)


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtCrossTab)

            'loop thru and populate data for the default properties
            LoadData(dtCrossTab)

            SetReportFormat("Total", "0.0")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Function crossTab(ByVal dtAsli As DataTable, ByVal dtColoumn As DataTable) As DataTable
        Dim dtCrossTab As DataTable
        Dim dcCrossTab As DataColumn
        Dim drCrossTab As DataRow

        Dim dtIndex As DataTable
        Dim dcIndex As DataColumn
        Dim drIndex As DataRow

        Dim intFindIndex() As System.Data.DataRow

        Dim intNoUrut As Integer
        Dim strCol0 As String
        Dim strCol1 As String
        Dim strFilter As String
        Dim ArrValue() As Double
        Dim ArrTotalColoumn() As Double
        Dim intArray As Integer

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

        'Initial Create 2 Coloumn from dtIndex (NoUrut and Class)
        dtIndex = New DataTable("dtIndex")

        dcIndex = New DataColumn("NoUrut")
        dcIndex.DataType = System.Type.GetType("System.Int32")
        dtIndex.Columns.Add(dcIndex)

        dcIndex = New DataColumn("Class")
        dcIndex.DataType = System.Type.GetType("System.String")
        dtIndex.Columns.Add(dcIndex)

        intNoUrut = 0
        For i As Integer = 0 To dtColoumn.Rows.Count - 1
            If strCol0 <> dtColoumn.Rows(i)(0).ToString Then
                strCol0 = dtColoumn.Rows(i)(0).ToString
                dcCrossTab = New DataColumn(strCol0)
                dtCrossTab.Columns.Add(dcCrossTab)

                drIndex = dtIndex.NewRow()
                drIndex("NoUrut") = intNoUrut
                drIndex("Class") = strCol0.ToString
                dtIndex.Rows.Add(drIndex)

                intNoUrut += 1
            End If
        Next

        dcCrossTab = New DataColumn("Total")
        dcCrossTab.DataType = System.Type.GetType("System.Double")
        dtCrossTab.Columns.Add(dcCrossTab)

        strCol0 = String.Empty
        strCol1 = String.Empty

        ReDim ArrValue(dtAsli.Rows.Count)
        ReDim ArrTotalColoumn(dtCrossTab.Columns.Count)

        intArray = 0

        For i As Integer = 0 To dtAsli.Rows.Count - 1
            If strCol0 = String.Empty Then
                strFilter = dtAsli.Rows(i)(0).ToString
                strCol1 = dtAsli.Rows(i)(2).ToString
                strCol0 = dtAsli.Rows(i)(1).ToString
                ArrValue(intArray) = System.Convert.ToDouble(dtAsli.Rows(i)(3).ToString())

            ElseIf (strFilter = dtAsli.Rows(i)(0).ToString) And (strCol1 <> dtAsli.Rows(i)(1).ToString) Then
                drCrossTab = dtCrossTab.NewRow
                drCrossTab("FilterKey") = strFilter
                drCrossTab("Class") = strCol1

                For j As Integer = 2 To dtCrossTab.Columns.Count - 2
                    drCrossTab(dtCrossTab.Columns(j).ColumnName) = ArrValue(j - 2).ToString("0.0")
                    ArrTotalColoumn(j - 2) += System.Convert.ToDouble(ArrValue(j - 2).ToString("0.0"))
                Next

                dtCrossTab.Rows.Add(drCrossTab)

                ReDim ArrValue(dtAsli.Rows.Count)
                intArray = 0
                strCol1 = dtAsli.Rows(i)(2).ToString
                strCol0 = dtAsli.Rows(i)(1).ToString
                strFilter = dtAsli.Rows(i)(0).ToString
                intFindIndex = dtIndex.Select("Class = '" + strCol0.ToString() + "'")
                intArray = System.Convert.ToInt32(intFindIndex(0).ItemArray(0).ToString())

                ArrValue(intArray) = System.Convert.ToDouble(dtAsli.Rows(i)(3).ToString())

            ElseIf (strFilter <> dtAsli.Rows(i)(0).ToString) And (strCol1 <> dtAsli.Rows(i)(1).ToString) Then
                drCrossTab = dtCrossTab.NewRow
                drCrossTab("FilterKey") = strFilter
                drCrossTab("Class") = strCol1

                For j As Integer = 2 To dtCrossTab.Columns.Count - 2
                    drCrossTab(dtCrossTab.Columns(j).ColumnName) = ArrValue(j - 2).ToString("0.0")
                    ArrTotalColoumn(j - 2) += System.Convert.ToDouble(ArrValue(j - 2).ToString("0.0"))
                Next

                dtCrossTab.Rows.Add(drCrossTab)

                drCrossTab = dtCrossTab.NewRow()
                drCrossTab("FilterKey") = strFilter
                drCrossTab("Class") = "Total"

                For k As Integer = 2 To dtCrossTab.Columns.Count - 2
                    drCrossTab(dtCrossTab.Columns(k).ColumnName) = ArrTotalColoumn(k - 2).ToString("0.0")
                Next

                dtCrossTab.Rows.Add(drCrossTab)


                ReDim ArrValue(dtAsli.Rows.Count)
                intArray = 0
                strCol1 = dtAsli.Rows(i)(2).ToString
                strCol0 = dtAsli.Rows(i)(1).ToString
                strFilter = dtAsli.Rows(i)(0).ToString
                intFindIndex = dtIndex.Select("Class = '" + strCol0.ToString() + "'")
                intArray = System.Convert.ToInt32(intFindIndex(0).ItemArray(0).ToString())

                ArrValue(intArray) = System.Convert.ToDouble(dtAsli.Rows(i)(3).ToString())
                ReDim ArrTotalColoumn(dtCrossTab.Columns.Count)


                'ElseIf strCol1 <> dtAsli.Rows(i)(1).ToString Then
                '    drCrossTab = dtCrossTab.NewRow
                '    drCrossTab("FilterKey") = strFilter
                '    drCrossTab("Class") = strCol1

                '    For j As Integer = 2 To dtCrossTab.Columns.Count - 2
                '        drCrossTab(dtCrossTab.Columns(j).ColumnName) = ArrValue(j - 1).ToString("0.0")
                '        ArrTotalColoumn(j - 1) += System.Convert.ToDouble(ArrValue(j - 1).ToString("0.0"))
                '    Next

                '    dtCrossTab.Rows.Add(drCrossTab)

                '    ReDim ArrValue(dtAsli.Rows.Count)
                '    intArray = 0
                '    strCol1 = dtAsli.Rows(i)(2).ToString
                '    strCol0 = dtAsli.Rows(i)(1).ToString
                '    intFindIndex = dtIndex.Select("Class = '" + strCol1.ToString() + "'")
                '    intArray = System.Convert.ToInt32(intFindIndex(0).ItemArray(0).ToString())

                '    ArrValue(intArray) = System.Convert.ToDouble(dtAsli.Rows(i)(3).ToString())
            End If

        Next

        'Record Terakhir...
        drCrossTab = dtCrossTab.NewRow
        drCrossTab("FilterKey") = strFilter
        drCrossTab("Class") = strCol1

        For j As Integer = 2 To dtCrossTab.Columns.Count - 2
            drCrossTab(dtCrossTab.Columns(j).ColumnName) = ArrValue(j - 2).ToString("0.0")
            ArrTotalColoumn(j - 2) += System.Convert.ToDouble(ArrValue(j - 2).ToString("0.0"))
        Next

        dtCrossTab.Rows.Add(drCrossTab)

        'Total Coloumn
        drCrossTab = dtCrossTab.NewRow()
        drCrossTab("FilterKey") = strFilter
        drCrossTab("Class") = "Total"

        For i As Integer = 2 To dtCrossTab.Columns.Count - 2
            drCrossTab(dtCrossTab.Columns(i).ColumnName) = ArrTotalColoumn(i - 2).ToString("0.0")
        Next

        dtCrossTab.Rows.Add(drCrossTab)

        Dim totalRow As Double
        totalRow = 0
        For l As Integer = 0 To dtCrossTab.Rows.Count - 1
            For m As Integer = 2 To dtCrossTab.Columns.Count - 2
                totalRow += System.Convert.ToDouble(dtCrossTab.Rows(l)(m).ToString)
            Next
            dtCrossTab.Rows(l)("Total") = System.Convert.ToDouble(totalRow.ToString("0.0"))
            totalRow = 0
        Next

        Return dtCrossTab

    End Function

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Crosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDCrosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Parameters"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains get LWD Crosstab"
        End Get
    End Property
End Class
