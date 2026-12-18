Imports System.Data.SqlClient

Public Class LWDCrosstab
    Inherits BaseClass

    Private Function CreateDataCrossTab(ByVal rep As DataRepository, Optional ByVal RunNo As String = Nothing) As DataTable
        Dim sql As String = String.Empty
        Dim sqlRow As String = String.Empty
        Dim sqlColoumn As String = String.Empty
        Dim sqlLooping As String = String.Empty

        If RunNo Is Nothing Then
            sql = <temp>
                        SELECT 
                            O.LWDHeader_ID AS 'FilterKey',
                            C.Class_Name, 
                            SC.SubClass_Name, 
                            SUM(ROUND(CONVERT(NUMERIC(19,2), CONVERT(NUMERIC(19,2), DATEDIFF(MI, O.DateTimeStart, O.DateTimeEnd))/60),2)) AS 'Hours'
                       FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                        WHERE 
                            <%= createSQLFilter("O.LWDHeader_ID") %>
                        GROUP BY 
                            O.LWDHeader_ID ,                      
							C.Class_Name,                              
							SC.SubClass_Name
                        ORDER BY 
                            FilterKey                  
                      </temp>.Value

            sqlColoumn = <temp>
                            SELECT 
                                Class_Name 
                            FROM LU_LWD_CLASS 
                            ORDER BY  Class_Name 
                        </temp>.Value

            sqlRow = <temp>
                        SELECT DISTINCT
                            O.LWDHeader_ID AS 'FilterKey',
                            SC.SubClass_Name
                        FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                        WHERE 
                            <%= createSQLFilter("O.LWDHeader_ID") %>
                        ORDER BY 
                            O.LWDHeader_ID, 
                            SC.SubClass_Name            
                      </temp>.Value


            sqlLooping = <temp>
                            SELECT DISTINCT
                                O.LWDHeader_ID AS 'FilterKey'
                           FROM 
                                LU_LWD_SUBCLASS AS SC 
                                INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                                INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                                INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                            WHERE 
                                <%= createSQLFilter("O.LWDHeader_ID") %>
                            ORDER BY 
                                FilterKey  
                         </temp>.Value
        Else
            sql = <temp>
                        SELECT 
                            O.LWDHeader_ID AS 'FilterKey',
                            C.Class_Name, 
                            SC.SubClass_Name, 
                            SUM(ROUND(CONVERT(NUMERIC(19,2), CONVERT(NUMERIC(19,2), DATEDIFF(MI, O.DateTimeStart, O.DateTimeEnd))/60),2)) AS 'Hours'
                       FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                        WHERE 
                            O.LWDHeader_ID = <%= SqlGUID(RunNo) %> 
                        GROUP BY 
                            O.LWDHeader_ID ,                      
							C.Class_Name,                              
							SC.SubClass_Name
                        ORDER BY 
                            FilterKey                  
                      </temp>.Value

            sqlColoumn = <temp>
                            SELECT 
                                Class_Name 
                            FROM LU_LWD_CLASS 
                            ORDER BY  Class_Name 
                        </temp>.Value

            sqlRow = <temp>
                        SELECT DISTINCT
                            O.LWDHeader_ID AS 'FilterKey',
                            SC.SubClass_Name
                        FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                        WHERE 
                            O.LWDHeader_ID = <%= SqlGUID(RunNo) %> 
                        ORDER BY 
                            O.LWDHeader_ID, 
                            SC.SubClass_Name            
                      </temp>.Value


            sqlLooping = <temp>
                            SELECT DISTINCT
                                O.LWDHeader_ID AS 'FilterKey'
                           FROM 
                                LU_LWD_SUBCLASS AS SC 
                                INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                                INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                                INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                            WHERE 
                                O.LWDHeader_ID = <%= SqlGUID(RunNo) %> 
                            ORDER BY 
                                FilterKey  
                         </temp>.Value
        End If




        Dim dtColoumn As New DataTable
        dtColoumn = rep.GetDataTable(sqlColoumn)

        Dim dtRow As New DataTable
        dtRow = rep.GetDataTable(sqlRow)

        Dim dtLooping As New DataTable
        dtLooping = rep.GetDataTable(sqlLooping)

        Dim dtAsli As New DataTable
        dtAsli = rep.GetDataTable(sql)

        For intI As Integer = 0 To dtLooping.Rows.Count - 1
            Dim sqlMaster = <temp>
                            SELECT 
                                Class_Name 
                            FROM LU_LWD_CLASS 
                            WHERE NOT Class_Name IN 
                            (
                                SELECT DISTINCT
                                    C.Class_Name
                               FROM 
                                    LU_LWD_SUBCLASS AS SC 
                                    INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                                    INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                                    INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                                WHERE 
                                    O.LWDHeader_ID = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
                            ) 
                            ORDER BY Class_Name
                        </temp>.Value

            Dim dtMaster As New DataTable
            dtMaster = rep.GetDataTable(sqlMaster)

            Dim dr As DataRow
            For intJ As Integer = 0 To dtMaster.Rows.Count - 1
                dr = dtAsli.NewRow()

                dr("FilterKey") = dtLooping.Rows(intI)(0).ToString()
                dr("Class_Name") = dtMaster.Rows(intJ)(0).ToString()
                dr("SubClass_Name") = String.Empty
                dr("Hours") = 0

                dtAsli.Rows.Add(dr)
            Next
        Next

        Dim dtCrossTab As New DataTable
        If dtAsli.Rows.Count > 0 Then
            dtCrossTab = crossTab(dtAsli, dtColoumn, dtRow)
        End If

        Return dtCrossTab
    End Function

    Public Sub New(ByVal rep As DataRepository, ByRef dtCrossTab As DataTable, ByVal runNo As String, Optional ByVal bFrom As Boolean = False)
        dtCrossTab = CreateDataCrossTab(rep, runNo)
    End Sub

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            Dim dtCrossTab As New DataTable
            dtCrossTab = CreateDataCrossTab(rep)

            '     Dim sql = <temp>
            '                 SELECT 
            '                     O.LWDHeader_ID AS 'FilterKey',
            '                     C.Class_Name, 
            '                     SC.SubClass_Name, 
            '                     SUM(ROUND(CONVERT(NUMERIC(19,2), CONVERT(NUMERIC(19,2), DATEDIFF(MI, O.DateTimeStart, O.DateTimeEnd))/60),2)) AS 'Hours'
            '                FROM 
            '                     LU_LWD_SUBCLASS AS SC 
            '                     INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
            '                     INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
            '                 WHERE 
            '                     <%= createSQLFilter("O.LWDHeader_ID") %>
            '                 GROUP BY 
            '                     O.LWDHeader_ID ,                      
            'C.Class_Name,                              
            'SC.SubClass_Name
            '                 ORDER BY 
            '                     FilterKey                  
            '               </temp>.Value




            '     Dim sqlColoumn = <temp>
            '                     SELECT 
            '                         Class_Name 
            '                     FROM LU_LWD_CLASS 
            '                     ORDER BY  Class_Name 
            '                 </temp>.Value

            '     'Dim sqlColoumn = <temp>
            '     '            SELECT DISTINCT
            '     '                C.Class_Name 
            '     '            FROM 
            '     '                LU_LWD_SUBCLASS AS SC 
            '     '                INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
            '     '                INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
            '     '            WHERE 
            '     '                <%= createSQLFilter("O.LWDHeader_ID") %>
            '     '            ORDER BY 
            '     '                C.Class_Name                
            '     '          </temp>.Value

            '     Dim sqlRow = <temp>
            '                 SELECT DISTINCT
            '                     O.LWDHeader_ID AS 'FilterKey',
            '                     SC.SubClass_Name
            '                 FROM 
            '                     LU_LWD_SUBCLASS AS SC 
            '                     INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
            '                     INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
            '                 WHERE 
            '                     <%= createSQLFilter("O.LWDHeader_ID") %>
            '                 ORDER BY 
            '                     O.LWDHeader_ID, 
            '                     SC.SubClass_Name            
            '               </temp>.Value


            '     Dim sqlLooping = <temp>
            '                     SELECT DISTINCT
            '                         O.LWDHeader_ID AS 'FilterKey'
            '                    FROM 
            '                         LU_LWD_SUBCLASS AS SC 
            '                         INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
            '                         INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
            '                     WHERE 
            '                         <%= createSQLFilter("O.LWDHeader_ID") %>
            '                     ORDER BY 
            '                         FilterKey  
            '                  </temp>.Value

            '     Dim dtColoumn As New DataTable
            '     dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

            '     Dim dtRow As New DataTable
            '     dtRow = Me.Repository.GetDataTable(sqlRow)

            '     Dim dtLooping As New DataTable
            '     dtLooping = Me.Repository.GetDataTable(sqlLooping)

            '     Dim dtAsli As New DataTable
            '     dtAsli = Me.Repository.GetDataTable(sql)

            '     For intI As Integer = 0 To dtLooping.Rows.Count - 1
            '         Dim sqlMaster = <temp>
            '                     SELECT 
            '                         Class_Name 
            '                     FROM LU_LWD_CLASS 
            '                     WHERE NOT Class_Name IN 
            '                     (
            '                         SELECT DISTINCT
            '                             C.Class_Name
            '                        FROM 
            '                             LU_LWD_SUBCLASS AS SC 
            '                             INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
            '                             INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
            '                         WHERE 
            '                             O.LWDHeader_ID = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
            '                     ) 
            '                     ORDER BY Class_Name
            '                 </temp>.Value

            '         Dim dtMaster As New DataTable
            '         dtMaster = Me.Repository.GetDataTable(sqlMaster)

            '         Dim dr As DataRow
            '         For intJ As Integer = 0 To dtMaster.Rows.Count - 1
            '             dr = dtAsli.NewRow()

            '             dr("FilterKey") = dtLooping.Rows(intI)(0).ToString()
            '             dr("Class_Name") = dtMaster.Rows(intJ)(0).ToString()
            '             dr("SubClass_Name") = String.Empty
            '             dr("Hours") = 0

            '             dtAsli.Rows.Add(dr)
            '         Next
            '     Next

            '     Dim dtCrossTab As New DataTable
            '     If dtAsli.Rows.Count > 0 Then
            '         dtCrossTab = crossTab(dtAsli, dtColoumn, dtRow)
            '     End If


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtCrossTab)

            'loop thru and populate data for the default properties
            LoadData(dtCrossTab)

            'SetReportFormat("Total", "0.0")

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

        For i As Integer = 0 To dtRow.Rows.Count - 1
            strCol1 = dtRow.Rows(i)(1).ToString

            If strCol0 = String.Empty Then
                strCol0 = dtRow.Rows(i)(0).ToString
            ElseIf strCol0 <> dtRow.Rows(i)(0).ToString Then
                drCrossTab = dtCrossTab.NewRow
                drCrossTab("FilterKey") = strCol0
                drCrossTab("Class") = "Total"

                For j As Integer = 2 To dtCrossTab.Columns.Count - 2
                    drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
                Next

                drCrossTab("Total") = "0.00"
                dtCrossTab.Rows.Add(drCrossTab)

                strCol0 = dtRow.Rows(i)(0).ToString
            End If

            drCrossTab = dtCrossTab.NewRow
            drCrossTab("FilterKey") = strCol0
            drCrossTab("Class") = strCol1

            For j As Integer = 2 To dtCrossTab.Columns.Count - 2
                drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
            Next

            drCrossTab("Total") = "0.00"
            dtCrossTab.Rows.Add(drCrossTab)
        Next

        drCrossTab = dtCrossTab.NewRow
        drCrossTab("FilterKey") = strCol0
        drCrossTab("Class") = "Total"

        For j As Integer = 2 To dtCrossTab.Columns.Count - 2
            drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
        Next

        drCrossTab("Total") = "0.00"
        dtCrossTab.Rows.Add(drCrossTab)

        strFilter = String.Empty
        strCol0 = String.Empty
        strCol1 = String.Empty

        Dim dblValue As Double = 0
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            strFilter = dtCrossTab.Rows(i)(0).ToString() 'Filter
            strCol0 = dtCrossTab.Rows(i)(1).ToString() 'Class
            For j As Integer = 2 To dtCrossTab.Columns.Count - 2
                strCol1 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

                For k As Integer = 0 To dtAsli.Rows.Count - 1
                    If strFilter = dtAsli.Rows(k)(0).ToString And strCol0 = dtAsli.Rows(k)(2).ToString And strCol1 = dtAsli.Rows(k)(1).ToString Then
                        dblValue = System.Convert.ToDouble(IIf(dtAsli.Rows(k)(3).ToString = String.Empty, 0, dtAsli.Rows(k)(3).ToString)) 'YFC 20130318
                        dtCrossTab.Rows(i)(strCol1) = dblValue.ToString("0.00")
                        dtCrossTab.AcceptChanges()
                    End If
                Next
            Next
        Next

        Dim sumRow As Double
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            sumRow = 0
            For j As Integer = 2 To dtCrossTab.Columns.Count - 1
                If j < dtCrossTab.Columns.Count - 1 Then
                    sumRow += System.Convert.ToDouble(dtCrossTab.Rows(i)(j).ToString)
                Else
                    dtCrossTab.Rows(i)("Total") = sumRow.ToString("0.00")
                    dtCrossTab.AcceptChanges()
                End If
            Next
        Next

        Dim sumCol As Double
        For i As Integer = 2 To dtCrossTab.Columns.Count - 1
            sumCol = 0
            For j As Integer = 0 To dtCrossTab.Rows.Count - 1
                If j < dtCrossTab.Rows.Count - 1 Then
                    sumCol += System.Convert.ToDouble(dtCrossTab.Rows(j)(i).ToString)
                    If dtCrossTab.Rows(j)(1).ToString = "Total" Then
                        dtCrossTab.Rows(j)(i) = sumCol.ToString("0.00")
                        dtCrossTab.AcceptChanges()
                        sumCol = 0
                    End If
                Else
                    dtCrossTab.Rows(j)(i) = sumCol.ToString("0.00")
                    dtCrossTab.AcceptChanges()
                End If
            Next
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
            Return "LWDCrossTab"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "LoggingWhileDrilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains get LWD Crosstab"
        End Get
    End Property
End Class
