Imports System.Data.SqlClient

Public Class LessonLearnByCategoryCrossTab
    Inherits BaseClass

    Private Function createDT() As DataTable
        Dim dt As DataTable = New DataTable()
        Dim dc As DataColumn
        'Dim dr As DataRow

        dc = New DataColumn("FilterKey")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatMainName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatMinorName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Well")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)


        Return dt
    End Function

    Public Shared Function addRow(ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, ByVal parentWell As String) As DataTable
        Dim dr As DataRow
        dr = dt.NewRow()
        dr("FilterKey") = dtSource.Rows(rows)("FilterKey")
        dr("CatMainName") = dtSource.Rows(rows)("CatMainName")
        dr("CatMinorName") = dtSource.Rows(rows)("CatMinorName")
        dr("Well") = parentWell 'dtSource.Rows(rows)("Well")

        dt.Rows.Add(dr)

        Return dt
    End Function

    Public Sub New(ByVal rep As DataRepository)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)

        Try
            Dim wellObject As WellObject = rep.CurrentWell
            Dim plist As List(Of DatasetParameter)
            Dim sql, sqlColoumn, sqlRow, sqlAsli As String

            plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
            RecordParameterList(plist)

            If wellObject.WellDefn.QueryLessonLearned Is Nothing Then
                sqlAsli = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey'                          
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
                            , LU_Cat_Primary.CatName   
							, Count(*) as [Jumlah]   
                        FROM ((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                        
						Group By tblSideTrack.HoleID                           
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
                            , LU_Cat_Primary.CatName  
                        ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
	                  </temp>.Value


                sqlColoumn = <temp>
                        SELECT DISTINCT                          
							LU_Cat_Primary.CatName 
						FROM ((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                            
						ORDER BY LU_Cat_Primary.CatName ASC 
                      </temp>.Value

                sqlRow = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey'                          
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID    
						FROM ((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>     
                        ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
                      </temp>.Value
            Else
                sqlAsli = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey'                          
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
                            , LU_Cat_Primary.CatName   
							, Count(*) as [Jumlah]  
                        FROM ((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= wellObject.WellDefn.QueryLessonLearned %>                         
						Group By tblSideTrack.HoleID                           
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
                            , LU_Cat_Primary.CatName  
                        ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
	                  </temp>.Value


                sqlColoumn = <temp>
                        SELECT DISTINCT                          
							LU_Cat_Primary.CatName 
						FROM ((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= wellObject.WellDefn.QueryLessonLearned %>                              
						ORDER BY LU_Cat_Primary.CatName ASC 
                      </temp>.Value

                sqlRow = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey'                          
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID  
						FROM ((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= wellObject.WellDefn.QueryLessonLearned %>      
                        ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
                      </temp>.Value
            End If
            
            Dim dtColoumn As New DataTable
            dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

            Dim dtRow As New DataTable
            dtRow = Me.Repository.GetDataTable(sqlRow)

            Dim dtCreateDT As DataTable = createDT()
            Dim dtHasil As DataTable = Me.Repository.GetParentWell(dtRow, dtCreateDT, InternalName)

            
            Dim dtAsli As New DataTable
            dtAsli = Me.Repository.GetDataTable(sqlAsli)

            Dim dtCrossTab As New DataTable
            If dtAsli.Rows.Count > 0 Then
                dtCrossTab = crossTab(dtAsli, dtColoumn, dtHasil)
            End If


            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtCrossTab)

            'loop thru and populate data for the default properties
            LoadData(dtCrossTab)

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

        Dim strCol0 As String 'Filter
        Dim strCol1 As String 'SecondaryCategory
        Dim strCol2 As String 'TertiaryCategory
        Dim strCol3 As String 'Well
        Dim strCol4 As String 'Jumlah

        'Dim intCountCol As Integer 'Jumlah Coloum Selain SecondaryCategory, TertiaryCategory dan Well


        dtCrossTab = New DataTable("dtCrossTab")
        strCol0 = String.Empty

        'Initial Create First Coloumn Not Name
        dcCrossTab = New DataColumn("FilterKey")
        dcCrossTab.DataType = System.Type.GetType("System.Guid")
        dtCrossTab.Columns.Add(dcCrossTab)

        dcCrossTab = New DataColumn("SecondaryCategory")
        dcCrossTab.DataType = System.Type.GetType("System.String")
        dtCrossTab.Columns.Add(dcCrossTab)

        dcCrossTab = New DataColumn("TertiaryCategory")
        dcCrossTab.DataType = System.Type.GetType("System.String")
        dtCrossTab.Columns.Add(dcCrossTab)

        dcCrossTab = New DataColumn("Well")
        dcCrossTab.DataType = System.Type.GetType("System.String")
        dtCrossTab.Columns.Add(dcCrossTab)



        For i As Integer = 0 To dtColoumn.Rows.Count - 1
            If strCol0 <> dtColoumn.Rows(i)(0).ToString() Then
                strCol0 = dtColoumn.Rows(i)(0).ToString
                dcCrossTab = New DataColumn(strCol0)
                dcCrossTab.DataType = System.Type.GetType("System.Double")
                dtCrossTab.Columns.Add(dcCrossTab)
            End If
        Next


        strCol0 = String.Empty
        strCol1 = String.Empty
        strCol2 = String.Empty
        strCol3 = String.Empty

        Dim blnFlagWriteClass As Boolean = False

        Dim strColName1 As String
        Dim strColName2 As String
        Dim strColName3 As String

        strColName1 = String.Empty
        strColName2 = String.Empty
        strColName3 = String.Empty

        For i As Integer = 0 To dtRow.Rows.Count - 1
            strCol0 = dtRow.Rows(i)(0).ToString 'Filter
            strCol1 = dtRow.Rows(i)(1).ToString 'MainName
            strCol2 = dtRow.Rows(i)(2).ToString 'MinorName
            strCol3 = dtRow.Rows(i)(3).ToString 'Well

            drCrossTab = dtCrossTab.NewRow
            drCrossTab("FilterKey") = strCol0

            drCrossTab("SecondaryCategory") = strCol1
            drCrossTab("TertiaryCategory") = strCol2
            drCrossTab("Well") = strCol3

            'intCountCol = 0
            For j As Integer = 4 To dtCrossTab.Columns.Count - 1
                drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
                'intCountCol += 1
            Next

            dtCrossTab.Rows.Add(drCrossTab)
        Next

        strCol0 = String.Empty
        strCol1 = String.Empty
        strCol2 = String.Empty
        strCol3 = String.Empty
        strCol4 = String.Empty

        Dim dblValue As Double = 0
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            strCol0 = dtCrossTab.Rows(i)(0).ToString() 'Filter
            strCol1 = dtCrossTab.Rows(i)(1).ToString() 'MainName
            strCol2 = dtCrossTab.Rows(i)(2).ToString() 'MinorName  

            Dim wellName() As String = Split(dtCrossTab.Rows(i)(3).ToString(), "|")
            strCol3 = wellName(wellName.Count - 1).ToString() 'Well 

            For j As Integer = 4 To dtCrossTab.Columns.Count - 1
                strCol4 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

                For k As Integer = 0 To dtAsli.Rows.Count - 1
                    If strCol0 = dtAsli.Rows(k)(0).ToString And strCol1 = dtAsli.Rows(k)(1).ToString And strCol2 = dtAsli.Rows(k)(2).ToString And strCol3 = dtAsli.Rows(k)(3).ToString And strCol4 = dtAsli.Rows(k)(4).ToString Then
                        dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(5).ToString)
                        dtCrossTab.Rows(i)(strCol4) = dblValue.ToString("0.00")
                        dtCrossTab.AcceptChanges()
                    End If
                Next
            Next

            dtCrossTab.Rows(i)(3) = Replace(dtCrossTab.Rows(i)(3).ToString(), "|", " ")
        Next

        Return dtCrossTab 'StringKosongDataTable(dtCrossTab)
    End Function

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "MultiWell"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "View Lesson By Category Crosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "LessonByCategoryCrossTab"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Lesson By Category Crosstab"
        End Get
    End Property


    'Remark YFC 20131121 
    'Versi 39 sebelumnya (Query nya menggunakan Multi Well)

    'Private Function createDT() As DataTable
    '    Dim dt As DataTable = New DataTable()
    '    Dim dc As DataColumn

    '    dc = New DataColumn("CatMainName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatMinorName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Well")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)


    '    Return dt
    'End Function

    'Public Shared Function addRow(ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, ByVal parentWell As String) As DataTable
    '    Dim dr As DataRow
    '    dr = dt.NewRow()
    '    dr("CatMainName") = dtSource.Rows(rows)("CatMainName")
    '    dr("CatMinorName") = dtSource.Rows(rows)("CatMinorName")
    '    dr("Well") = parentWell 'dtSource.Rows(rows)("Well")

    '    dt.Rows.Add(dr)

    '    Return dt
    'End Function

    'Public Sub New(ByVal rep As DataRepository)
    '    'get data connection
    '    'execute query
    '    'parse the datatable and populate class properties
    '    MyBase.New(rep)

    '    Try
    '        Dim wellDefn As WellDefinition = rep.CurrentWell.WellDefn
    '        Dim sql, sqlColoumn, sqlRow, sqlAsli As String

    '        'For intI As Integer = 0 To plist.Count - 1
    '        '    For intJ As Integer = 0 To wellDefn.HoleIdMulti.Count - 1
    '        '        If plist(intI).ParameterKey.Trim = wellDefn.HoleIdMulti(intJ).Trim Then
    '        '            plist(intI).Include = True
    '        '            Exit For
    '        '        End If
    '        '    Next
    '        'Next

    '        ', tblSideTrack.Sidetrack
    '        '                , tblSideTrack.ParentHoleId
    '        '                , tblSideTrack.WellID 

    '        If wellDefn.QueryLessonLearned Is Nothing Then
    '            sqlAsli = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , LU_Cat_Primary.CatName   
    '			, Count(*) as [Jumlah]                         
    '		FROM ((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>                        
    '		Group By tblSideTrack.HoleID                           
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '                        , LU_Cat_Primary.CatName  
    '                    ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '               </temp>.Value


    '            sqlColoumn = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Primary.CatName 
    '		FROM ((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>                            
    '		ORDER BY LU_Cat_Primary.CatName ASC 
    '                  </temp>.Value

    '            sqlRow = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , tblSideTrack.Sidetrack
    '                        , tblSideTrack.ParentHoleId
    '                        , tblSideTrack.WellID 
    '                    FROM ((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>     
    '                    ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '                  </temp>.Value
    '        Else
    '            sqlAsli = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , LU_Cat_Primary.CatName   
    '			, Count(*) as [Jumlah]                         
    '		FROM ((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  AND <%= wellDefn.QueryLessonLearned %>                         
    '		Group By tblSideTrack.HoleID                           
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '                        , LU_Cat_Primary.CatName  
    '                    ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '               </temp>.Value


    '            sqlColoumn = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Primary.CatName 
    '		FROM ((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  AND <%= wellDefn.QueryLessonLearned %>                              
    '		ORDER BY LU_Cat_Primary.CatName ASC 
    '                  </temp>.Value

    '            sqlRow = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , tblSideTrack.Sidetrack
    '                        , tblSideTrack.ParentHoleId
    '                        , tblSideTrack.WellID 
    '                   FROM ((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  AND <%= wellDefn.QueryLessonLearned %>      
    '                    ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '                  </temp>.Value
    '        End If


    '        'Dim wellObject As WellObject = rep.CurrentWell
    '        'Dim plist As List(Of DatasetParameter)
    '        'Dim sql, sqlColoumn, sqlRow As String

    '        'plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId)
    '        'RecordParameterList(plist)

    '        '      If WellObject.WellDefn.QueryLessonLearned Is Nothing Then
    '        '          SQL = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'                          
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '        '                      , LU_Cat_Primary.CatName   
    '        '	, Count(tblSideTrack.HoleID) as [Jumlah]                         
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                        
    '        'Group By tblSideTrack.HoleID                           
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '        '                      , LU_Cat_Primary.CatName  
    '        '                  ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '        '             </temp>.Value


    '        '          sqlColoumn = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	LU_Cat_Primary.CatName 
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                            
    '        'ORDER BY LU_Cat_Primary.CatName ASC 
    '        '                </temp>.Value

    '        '          sqlRow = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'                          
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>     
    '        '                  ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '        '                </temp>.Value
    '        '      Else
    '        '          SQL = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'                          
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '        '                      , LU_Cat_Primary.CatName   
    '        '	, Count(tblSideTrack.HoleID) as [Jumlah]                         
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= WellObject.WellDefn.QueryLessonLearned %>                         
    '        'Group By tblSideTrack.HoleID                           
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '        '                      , LU_Cat_Primary.CatName  
    '        '                  ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '        '             </temp>.Value


    '        '          sqlColoumn = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	LU_Cat_Primary.CatName 
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= WellObject.WellDefn.QueryLessonLearned %>                              
    '        'ORDER BY LU_Cat_Primary.CatName ASC 
    '        '                </temp>.Value

    '        '          sqlRow = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'                          
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= WellObject.WellDefn.QueryLessonLearned %>      
    '        '                  ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '        '                </temp>.Value
    '        '      End If



    '        '      Dim sql = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'                          
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '        '                      , LU_Cat_Primary.CatName   
    '        '	, Count(tblSideTrack.HoleID) as [Jumlah]                         
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                        
    '        'Group By tblSideTrack.HoleID                           
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '        '                      , LU_Cat_Primary.CatName  
    '        '                  ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '        '             </temp>.Value


    '        '      Dim sqlColoumn = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	LU_Cat_Primary.CatName 
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                            
    '        'ORDER BY LU_Cat_Primary.CatName ASC 
    '        '                </temp>.Value

    '        '      Dim sqlRow = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'                          
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
    '        'FROM ((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>     
    '        '                  ORDER BY LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '        '                </temp>.Value

    '        Dim dtColoumn As New DataTable
    '        dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

    '        Dim dtRow As New DataTable
    '        dtRow = Me.Repository.GetDataTable(sqlRow)

    '        Dim dtCreateDate As DataTable = createDT()
    '        Dim dtHasil As DataTable = Me.Repository.GetParentWell(dtRow, dtCreateDate, InternalName)

    '        'Dim HoleId As String = String.Empty
    '        'Dim WellId As String = String.Empty
    '        'Dim WellType As String
    '        'Dim CountSideTrack As Integer
    '        'Dim dtHasil As DataTable = createDT()
    '        'If dtRow.Rows.Count > 0 Then
    '        '    For intI As Integer = 0 To dtRow.Rows.Count - 1
    '        '        WellType = dtRow.Rows(intI)("Well").ToString.Trim() ' String.Empty


    '        '        If CBool(dtRow.Rows(intI)("Sidetrack")) = True Then
    '        '            WellId = dtRow.Rows(intI)("WellID").ToString()
    '        '            sql = <temp>
    '        '                    select 
    '        '                     Count(Parent.WellID) AS Count
    '        '                    from tblSideTrack Parent 
    '        '                     inner join Well_Table ParentWell ON ParentWell."Seq" = Parent."WellID"  
    '        '                    where Parent.WellID = <%= BaseClass.SqlGUID(WellId) %>
    '        '                  </temp>.Value

    '        '            Dim dtCountSideTrack = Me.Repository.GetDataTable(sql)
    '        '            If dtCountSideTrack.Rows.Count > 0 Then
    '        '                CountSideTrack = CInt(dtCountSideTrack.Rows(0)("Count"))
    '        '                HoleId = dtRow.Rows(intI)("ParentHoleId").ToString()
    '        '                WellType = dtRow.Rows(intI)("Well").ToString.Trim()
    '        '                For intJ As Integer = 0 To CountSideTrack - 1
    '        '                    sql = <temp>
    '        '                    select 
    '        '                     Case Parent.Sidetrack When 0 Then  ParentWell.Well Else Parent.WellType end as WellType
    '        '                        , Parent.ParentHoleId
    '        '                    from tblSideTrack Parent 
    '        '                     inner join Well_Table ParentWell ON ParentWell."Seq" = Parent."WellID"  
    '        '                    where Parent.HoleId = <%= BaseClass.SqlGUID(HoleId) %>
    '        '                          </temp>.Value

    '        '                    Dim dtSideTrack = Me.Repository.GetDataTable(sql)
    '        '                    If dtSideTrack.Rows.Count > 0 Then
    '        '                        WellType = dtSideTrack.Rows(0)("WellType").ToString() + "|" + WellType
    '        '                        If dtSideTrack.Rows(0)("ParentHoleId") Is DBNull.Value Then
    '        '                            HoleId = "00000000-0000-0000-0000-000000000000"
    '        '                        Else
    '        '                            HoleId = dtSideTrack.Rows(intJ)("ParentHoleId").ToString()
    '        '                        End If

    '        '                    End If
    '        '                Next
    '        '            End If

    '        '            'If WellType <> String.Empty Then
    '        '            '    WellType = Mid(WellType, 1, Len(WellType) - 1)
    '        '            'End If
    '        '        End If

    '        '        dtHasil = addRow(intI, dtRow, dtHasil, WellType)
    '        '    Next
    '        'End If

    '        Dim dtAsli As New DataTable
    '        dtAsli = Me.Repository.GetDataTable(sqlAsli)

    '        Dim dtCrossTab As New DataTable
    '        If dtAsli.Rows.Count > 0 Then
    '            dtCrossTab = crossTab(dtAsli, dtColoumn, dtHasil) ' dtRow) ' dtHasil)
    '        End If


    '        'Generate default properties based on the data table schema
    '        GenerateDefaultProperties(dtCrossTab)

    '        'loop thru and populate data for the default properties
    '        LoadData(dtCrossTab)

    '        'SetReportFormat("SubTotal", "0.00")
    '        'SetReportFormat("Total", "0.00")

    '        'store the parent class name in the property
    '        For Each bp As BaseProperty In PropertyList
    '            bp.ParentName = InternalName
    '        Next

    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try
    'End Sub

    'Private Function crossTab(ByVal dtAsli As DataTable, ByVal dtColoumn As DataTable, ByVal dtRow As DataTable) As DataTable
    '    Dim dtCrossTab As DataTable
    '    Dim dcCrossTab As DataColumn
    '    Dim drCrossTab As DataRow

    '    'Dim strCol0 As String 'Filter
    '    Dim strCol1 As String 'SecondaryCategory
    '    Dim strCol2 As String 'TertiaryCategory
    '    Dim strCol3 As String 'Well
    '    Dim strCol4 As String 'Jumlah

    '    dtCrossTab = New DataTable("dtCrossTab")
    '    'strCol0 = String.Empty

    '    ''Initial Create First Coloumn Not Name
    '    'dcCrossTab = New DataColumn("FilterKey")
    '    'dcCrossTab.DataType = System.Type.GetType("System.Guid")
    '    'dtCrossTab.Columns.Add(dcCrossTab)

    '    strCol1 = String.Empty
    '    dcCrossTab = New DataColumn("SecondaryCategory")
    '    dcCrossTab.DataType = System.Type.GetType("System.String")
    '    dtCrossTab.Columns.Add(dcCrossTab)

    '    dcCrossTab = New DataColumn("TertiaryCategory")
    '    dcCrossTab.DataType = System.Type.GetType("System.String")
    '    dtCrossTab.Columns.Add(dcCrossTab)

    '    dcCrossTab = New DataColumn("Well")
    '    dcCrossTab.DataType = System.Type.GetType("System.String")
    '    dtCrossTab.Columns.Add(dcCrossTab)



    '    For i As Integer = 0 To dtColoumn.Rows.Count - 1
    '        If strCol1 <> dtColoumn.Rows(i)(0).ToString() Then
    '            strCol1 = dtColoumn.Rows(i)(0).ToString
    '            dcCrossTab = New DataColumn(strCol1)
    '            dcCrossTab.DataType = System.Type.GetType("System.Double")
    '            dtCrossTab.Columns.Add(dcCrossTab)
    '        End If
    '    Next


    '    'strCol0 = String.Empty
    '    strCol1 = String.Empty
    '    strCol2 = String.Empty
    '    strCol3 = String.Empty

    '    Dim blnFlagWriteClass As Boolean = False

    '    For i As Integer = 0 To dtRow.Rows.Count - 1
    '        'strCol0 = dtRow.Rows(i)(0).ToString 'Filter
    '        strCol1 = dtRow.Rows(i)(0).ToString 'MainName
    '        strCol2 = dtRow.Rows(i)(1).ToString 'MinorName
    '        strCol3 = dtRow.Rows(i)(2).ToString 'Well

    '        drCrossTab = dtCrossTab.NewRow
    '        'drCrossTab("FilterKey") = strCol0
    '        drCrossTab("SecondaryCategory") = strCol1
    '        drCrossTab("TertiaryCategory") = strCol2
    '        drCrossTab("Well") = strCol3

    '        For j As Integer = 3 To dtCrossTab.Columns.Count - 1
    '            drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
    '        Next

    '        dtCrossTab.Rows.Add(drCrossTab)
    '    Next


    '    'strCol0 = String.Empty
    '    strCol1 = String.Empty
    '    strCol2 = String.Empty
    '    strCol3 = String.Empty
    '    strCol4 = String.Empty

    '    Dim dblValue As Double = 0
    '    For i As Integer = 0 To dtCrossTab.Rows.Count - 1
    '        'strCol0 = dtCrossTab.Rows(i)(0).ToString() 'Filter
    '        strCol1 = dtCrossTab.Rows(i)(0).ToString() 'MainName
    '        strCol2 = dtCrossTab.Rows(i)(1).ToString() 'MinorName  

    '        'Dim wellName() As String = Split(dtCrossTab.Rows(i)(3).ToString(), "|")
    '        'strCol3 = dtCrossTab.Rows(i)(2).ToString() ' wellName(wellName.Count - 1).ToString() 'Well 

    '        Dim wellName() As String = Split(dtCrossTab.Rows(i)(2).ToString(), "|")
    '        strCol3 = wellName(wellName.Count - 1).ToString() 'Well 

    '        For j As Integer = 3 To dtCrossTab.Columns.Count - 1
    '            strCol4 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

    '            For k As Integer = 0 To dtAsli.Rows.Count - 1
    '                If strCol1 = dtAsli.Rows(k)(0).ToString And strCol2 = dtAsli.Rows(k)(1).ToString And strCol3 = dtAsli.Rows(k)(2).ToString And strCol4 = dtAsli.Rows(k)(3).ToString Then
    '                    dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(4).ToString)
    '                    dtCrossTab.Rows(i)(strCol4) = dblValue.ToString("0.00")
    '                    dtCrossTab.AcceptChanges()
    '                End If
    '            Next
    '        Next

    '        dtCrossTab.Rows(i)(2) = Replace(dtCrossTab.Rows(i)(3).ToString(), "|", " ")
    '        'dtCrossTab.Rows(i)(2) = Replace(dtCrossTab.Rows(i)(2).ToString(), "|", " ")
    '    Next

    '    'Dim dblValue As Double = 0
    '    'For i As Integer = 0 To dtCrossTab.Rows.Count - 1
    '    '    'strCol0 = dtCrossTab.Rows(i)(0).ToString() 'Filter
    '    '    strCol1 = dtCrossTab.Rows(i)(0).ToString() 'MainName
    '    '    strCol2 = dtCrossTab.Rows(i)(1).ToString() 'MinorName  
    '    '    strCol3 = dtCrossTab.Rows(i)(2).ToString() 'Well 

    '    '    For j As Integer = 3 To dtCrossTab.Columns.Count - 1
    '    '        strCol4 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

    '    '        For k As Integer = 0 To dtAsli.Rows.Count - 1
    '    '            'If strCol0 = dtAsli.Rows(k)(0).ToString And strCol1 = dtAsli.Rows(k)(1).ToString And strCol2 = dtAsli.Rows(k)(2).ToString And strCol3 = dtAsli.Rows(k)(3).ToString And strCol4 = dtAsli.Rows(k)(4).ToString Then
    '    '            If strCol1 = dtAsli.Rows(k)(0).ToString And strCol2 = dtAsli.Rows(k)(1).ToString And strCol3 = dtAsli.Rows(k)(2).ToString And strCol4 = dtAsli.Rows(k)(3).ToString Then
    '    '                dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(4).ToString)
    '    '                dtCrossTab.Rows(i)(strCol4) = dblValue.ToString("0.00")
    '    '                dtCrossTab.AcceptChanges()
    '    '            End If
    '    '        Next
    '    '    Next
    '    'Next


    '    Return dtCrossTab


    'End Function

    ''Private Function StringKosongDataTable(ByVal dtCrossTab As DataTable) As DataTable
    ''    Dim strColName1 As String
    ''    Dim strColName2 As String
    ''    Dim strColName3 As String

    ''    Dim dvCrossTab As DataView = dtCrossTab.DefaultView()
    ''    dvCrossTab.Sort = " Well ASC, SecondaryCategory ASC, TertiaryCategory ASC "

    ''    dtCrossTab = New DataTable
    ''    dtCrossTab = dvCrossTab.ToTable()

    ''    strColName1 = String.Empty
    ''    strColName2 = String.Empty
    ''    strColName3 = String.Empty

    ''    For i As Integer = 0 To dtCrossTab.Rows.Count - 1
    ''        If strColName1 = String.Empty Then
    ''            strColName1 = dtCrossTab.Rows(i)(1).ToString
    ''            strColName2 = dtCrossTab.Rows(i)(2).ToString
    ''            strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''        Else
    ''            If strColName1 = dtCrossTab.Rows(i)(1).ToString Then
    ''                dtCrossTab.Rows(i)(1) = String.Empty
    ''                If strColName2 = dtCrossTab.Rows(i)(2).ToString Then
    ''                    dtCrossTab.Rows(i)(2) = String.Empty
    ''                    If strColName3 = dtCrossTab.Rows(i)(3).ToString Then
    ''                        dtCrossTab.Rows(i)(3) = String.Empty
    ''                    Else
    ''                        strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''                    End If
    ''                Else
    ''                    strColName2 = dtCrossTab.Rows(i)(2).ToString
    ''                    strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''                End If
    ''            Else
    ''                strColName1 = dtCrossTab.Rows(i)(1).ToString
    ''                strColName2 = dtCrossTab.Rows(i)(2).ToString
    ''                strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''            End If
    ''        End If

    ''        dtCrossTab.AcceptChanges()
    ''    Next

    ''    Return dtCrossTab
    ''End Function

    'Public Overrides ReadOnly Property BaseTableName As String
    '    Get
    '        Return ""
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Category As String
    '    Get
    '        Return "MultiWell"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Description As String
    '    Get
    '        Return "View Lesson By Category Crosstab"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property InternalName As String
    '    Get
    '        Return "LessonByCategoryCrossTab"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Lable As String
    '    Get
    '        Return "Lesson By Category Crosstab"
    '    End Get
    'End Property
End Class
