Imports System.Data.SqlClient

Public Class LessonLearnByFormationCrossTab
    Inherits BaseClass

    Private Function createDT() As DataTable
        Dim dt As DataTable = New DataTable()
        Dim dc As DataColumn
        
        dc = New DataColumn("FilterKey")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        dc = New DataColumn("Formation_Name")
        dc.DataType = System.Type.GetType("System.String")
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
        dr("Formation_Name") = dtSource.Rows(rows)("Formation_Name")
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
                            , LU_Formations.Formation_Name                       
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
                            , LU_Cat_Primary.CatName   
							, Count(*) as [Jumlah]                         
						FROM ((((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                        
						Group By tblSideTrack.HoleID    
                            , LU_Formations.Formation_Name                         
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
                            , LU_Cat_Primary.CatName  
                        ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
	                  </temp>.Value


                sqlColoumn = <temp>
                        SELECT DISTINCT                          
							LU_Cat_Primary.CatName 
						FROM ((((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                            
						ORDER BY LU_Cat_Primary.CatName ASC 
                      </temp>.Value

                sqlRow = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey' 
                            , LU_Formations.Formation_Name                         
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID     
						FROM ((((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>     
                        ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
                      </temp>.Value
            Else
                sqlAsli = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey'   
                            , LU_Formations.Formation_Name                       
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
                            , LU_Cat_Primary.CatName   
							, Count(*) as [Jumlah]                         
						FROM ((((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= wellObject.WellDefn.QueryLessonLearned %>                       
						Group By tblSideTrack.HoleID    
                            , LU_Formations.Formation_Name                         
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
                            , LU_Cat_Primary.CatName  
                        ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
	                  </temp>.Value


                sqlColoumn = <temp>
                        SELECT DISTINCT                          
							LU_Cat_Primary.CatName 
						FROM ((((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= wellObject.WellDefn.QueryLessonLearned %>                          
						ORDER BY LU_Cat_Primary.CatName ASC 
                      </temp>.Value

                sqlRow = <temp>
                        SELECT DISTINCT                          
							tblSideTrack.HoleID As 'FilterKey' 
                            , LU_Formations.Formation_Name                         
							, LU_Cat_Main.CatMainName  
							, LU_Cat_Minor.CatMinorName                          
							, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID      
						FROM ((((((Well_Table Well_Table                           
							INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
							INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
							RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
							INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
							INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
						WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= wellObject.WellDefn.QueryLessonLearned %>   
                        ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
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
                dtCrossTab = crossTab(dtAsli, dtColoumn, dtHasil) ' dtRow)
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

        'Dim blnFlagWriteClass As Boolean = False

        Dim strCol0 As String 'Filter
        Dim strCol1 As String 'FormationName
        Dim strCol2 As String 'SecondaryCategory
        Dim strCol3 As String 'TertiaryCategory
        Dim strCol4 As String 'Well
        Dim strCol5 As String 'Jumlah

        dtCrossTab = New DataTable("dtCrossTab")
        strCol0 = String.Empty

        'Initial Create First Coloumn Not Name
        dcCrossTab = New DataColumn("FilterKey")
        dcCrossTab.DataType = System.Type.GetType("System.Guid")
        dtCrossTab.Columns.Add(dcCrossTab)

        dcCrossTab = New DataColumn("FormationName")
        dcCrossTab.DataType = System.Type.GetType("System.String")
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
        strCol4 = String.Empty



        For i As Integer = 0 To dtRow.Rows.Count - 1
            strCol0 = dtRow.Rows(i)(0).ToString 'Filter
            strCol1 = dtRow.Rows(i)(1).ToString 'FormationName
            strCol2 = dtRow.Rows(i)(2).ToString 'MainName
            strCol3 = dtRow.Rows(i)(3).ToString 'MinorName
            strCol4 = dtRow.Rows(i)(4).ToString 'Well

            drCrossTab = dtCrossTab.NewRow
            drCrossTab("FilterKey") = strCol0
            drCrossTab("FormationName") = strCol1
            drCrossTab("SecondaryCategory") = strCol2
            drCrossTab("TertiaryCategory") = strCol3
            drCrossTab("Well") = strCol4

            For j As Integer = 5 To dtCrossTab.Columns.Count - 1
                drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
            Next

            dtCrossTab.Rows.Add(drCrossTab)
        Next


        strCol0 = String.Empty
        strCol1 = String.Empty
        strCol2 = String.Empty
        strCol3 = String.Empty
        strCol4 = String.Empty
        strCol5 = String.Empty

        Dim dblValue As Double = 0
        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            strCol0 = dtCrossTab.Rows(i)(0).ToString() 'Filter
            strCol1 = dtCrossTab.Rows(i)(1).ToString() 'FormationName
            strCol2 = dtCrossTab.Rows(i)(2).ToString() 'MainName
            strCol3 = dtCrossTab.Rows(i)(3).ToString() 'MinorName  
            'strCol4 = dtCrossTab.Rows(i)(4).ToString() 'Well 
            Dim wellName() As String = Split(dtCrossTab.Rows(i)(4).ToString(), "|")
            strCol4 = wellName(wellName.Count - 1).ToString() 'Well 

            For j As Integer = 5 To dtCrossTab.Columns.Count - 1
                strCol5 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

                For k As Integer = 0 To dtAsli.Rows.Count - 1
                    If strCol0 = dtAsli.Rows(k)(0).ToString And strCol1 = dtAsli.Rows(k)(1).ToString And strCol2 = dtAsli.Rows(k)(2).ToString And strCol3 = dtAsli.Rows(k)(3).ToString And strCol4.Trim() = dtAsli.Rows(k)(4).ToString.Trim() And strCol5 = dtAsli.Rows(k)(5).ToString Then
                        dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(6).ToString)
                        dtCrossTab.Rows(i)(strCol5) = dblValue.ToString("0.00")
                        dtCrossTab.AcceptChanges()
                    End If
                Next
            Next

            dtCrossTab.Rows(i)(4) = Replace(dtCrossTab.Rows(i)(4).ToString(), "|", " ")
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
            Return "View Lesson By Formation Crosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "LessonByFormationCrossTab"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Lesson By Formation Crosstab"
        End Get
    End Property

    'Remark YFC 20131121 
    'Versi 39 sebelumnya (Query nya menggunakan Multi Well)

    'Private Function createDT() As DataTable
    '    Dim dt As DataTable = New DataTable()
    '    Dim dc As DataColumn

    '    dc = New DataColumn("Formation_Name")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)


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
    '    dr("Formation_Name") = dtSource.Rows(rows)("Formation_Name")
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

    '        If wellDefn.QueryLessonLearned Is Nothing Then
    '            sqlAsli = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Formations.Formation_Name                       
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , LU_Cat_Primary.CatName   
    '			, Count(*) as [Jumlah]                         
    '		FROM ((((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>                        
    '		Group By tblSideTrack.HoleID    
    '                        , LU_Formations.Formation_Name                         
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '                        , LU_Cat_Primary.CatName  
    '                    ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '               </temp>.Value


    '            sqlColoumn = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Primary.CatName 
    '		FROM ((((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>                            
    '		ORDER BY LU_Cat_Primary.CatName ASC 
    '                  </temp>.Value

    '            sqlRow = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Formations.Formation_Name                         
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well
    '                        , tblSideTrack.Sidetrack
    '                        , tblSideTrack.ParentHoleId
    '                        , tblSideTrack.WellID    
    '		FROM ((((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>     
    '                    ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '                  </temp>.Value
    '        Else
    '            sqlAsli = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Formations.Formation_Name                       
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , LU_Cat_Primary.CatName   
    '			, Count(*) as [Jumlah]                         
    '		FROM ((((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  AND <%= wellDefn.QueryLessonLearned %>                       
    '		Group By tblSideTrack.HoleID    
    '                        , LU_Formations.Formation_Name                         
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '                        , LU_Cat_Primary.CatName  
    '                    ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '               </temp>.Value


    '            sqlColoumn = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Cat_Primary.CatName 
    '		FROM ((((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  AND <%= wellDefn.QueryLessonLearned %>                          
    '		ORDER BY LU_Cat_Primary.CatName ASC 
    '                  </temp>.Value

    '            sqlRow = <temp>
    '                    SELECT DISTINCT                          
    '			LU_Formations.Formation_Name                         
    '			, LU_Cat_Main.CatMainName  
    '			, LU_Cat_Minor.CatMinorName                          
    '			, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '                        , tblSideTrack.Sidetrack
    '                        , tblSideTrack.ParentHoleId
    '                        , tblSideTrack.WellID   
    '		FROM ((((((Well_Table Well_Table                           
    '			INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '			INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '			RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '			INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '			INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '		WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  AND <%= wellDefn.QueryLessonLearned %>   
    '                    ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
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
    '        '                      , LU_Formations.Formation_Name                       
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '        '                      , LU_Cat_Primary.CatName   
    '        '	, Count(tblSideTrack.HoleID) as [Jumlah]                         
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                        
    '        'Group By tblSideTrack.HoleID    
    '        '                      , LU_Formations.Formation_Name                         
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '        '                      , LU_Cat_Primary.CatName  
    '        '                  ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '        '             </temp>.Value


    '        '          sqlColoumn = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	LU_Cat_Primary.CatName 
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                            
    '        'ORDER BY LU_Cat_Primary.CatName ASC 
    '        '                </temp>.Value

    '        '          sqlRow = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey' 
    '        '                      , LU_Formations.Formation_Name                         
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>     
    '        '                  ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '        '                </temp>.Value
    '        '      Else
    '        '          SQL = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'   
    '        '                      , LU_Formations.Formation_Name                       
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '        '                      , LU_Cat_Primary.CatName   
    '        '	, Count(tblSideTrack.HoleID) as [Jumlah]                         
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= WellObject.WellDefn.QueryLessonLearned %>                       
    '        'Group By tblSideTrack.HoleID    
    '        '                      , LU_Formations.Formation_Name                         
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '        '                      , LU_Cat_Primary.CatName  
    '        '                  ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '        '             </temp>.Value


    '        '          sqlColoumn = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	LU_Cat_Primary.CatName 
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= WellObject.WellDefn.QueryLessonLearned %>                          
    '        'ORDER BY LU_Cat_Primary.CatName ASC 
    '        '                </temp>.Value

    '        '          sqlRow = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey' 
    '        '                      , LU_Formations.Formation_Name                         
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  AND <%= WellObject.WellDefn.QueryLessonLearned %>   
    '        '                  ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '        '                </temp>.Value
    '        '      End If





    '        '      Dim sql = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey'   
    '        '                      , LU_Formations.Formation_Name                       
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well 
    '        '                      , LU_Cat_Primary.CatName   
    '        '	, Count(tblSideTrack.HoleID) as [Jumlah]                         
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                        
    '        'Group By tblSideTrack.HoleID    
    '        '                      , LU_Formations.Formation_Name                         
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end  
    '        '                      , LU_Cat_Primary.CatName  
    '        '                  ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC  
    '        '             </temp>.Value


    '        '      Dim sqlColoumn = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	LU_Cat_Primary.CatName 
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>                            
    '        'ORDER BY LU_Cat_Primary.CatName ASC 
    '        '                </temp>.Value

    '        '      Dim sqlRow = <temp>
    '        '                  SELECT DISTINCT                          
    '        '	tblSideTrack.HoleID As 'FilterKey' 
    '        '                      , LU_Formations.Formation_Name                         
    '        '	, LU_Cat_Main.CatMainName  
    '        '	, LU_Cat_Minor.CatMinorName                          
    '        '	, Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well   
    '        'FROM ((((((Well_Table Well_Table                           
    '        '	INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID")                           
    '        '	INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID")                           
    '        '	RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '                   INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                      INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID")                              
    '        '	INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID")                           
    '        '	INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID"                          
    '        'WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>     
    '        '                  ORDER BY LU_Formations.Formation_Name ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC, Well ASC      
    '        '                </temp>.Value

    '        Dim dtColoumn As New DataTable
    '        dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

    '        Dim dtRow As New DataTable
    '        dtRow = Me.Repository.GetDataTable(sqlRow)

    '        Dim dtCreateDate As DataTable = createDT()
    '        Dim dtHasil As DataTable = Me.Repository.GetParentWell(dtRow, dtCreateDate, InternalName)

    '        Dim dtAsli As New DataTable
    '        dtAsli = Me.Repository.GetDataTable(sqlAsli)


    '        Dim dtCrossTab As New DataTable
    '        If dtAsli.Rows.Count > 0 Then
    '            dtCrossTab = crossTab(dtAsli, dtColoumn, dtHasil) '  dtRow)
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
    '    Dim strCol1 As String 'FormationName
    '    Dim strCol2 As String 'SecondaryCategory
    '    Dim strCol3 As String 'TertiaryCategory
    '    Dim strCol4 As String 'Well
    '    Dim strCol5 As String 'Jumlah

    '    dtCrossTab = New DataTable("dtCrossTab")
    '    'strCol0 = String.Empty

    '    ''Initial Create First Coloumn Not Name
    '    'dcCrossTab = New DataColumn("FilterKey")
    '    'dcCrossTab.DataType = System.Type.GetType("System.Guid")
    '    'dtCrossTab.Columns.Add(dcCrossTab)

    '    strCol1 = String.Empty
    '    dcCrossTab = New DataColumn("FormationName")
    '    dcCrossTab.DataType = System.Type.GetType("System.String")
    '    dtCrossTab.Columns.Add(dcCrossTab)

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
    '    strCol4 = String.Empty

    '    Dim blnFlagWriteClass As Boolean = False

    '    For i As Integer = 0 To dtRow.Rows.Count - 1
    '        'strCol0 = dtRow.Rows(i)(0).ToString 'Filter
    '        strCol1 = dtRow.Rows(i)(0).ToString 'FormationName
    '        strCol2 = dtRow.Rows(i)(1).ToString 'MainName
    '        strCol3 = dtRow.Rows(i)(2).ToString 'MinorName
    '        strCol4 = dtRow.Rows(i)(3).ToString 'Well

    '        drCrossTab = dtCrossTab.NewRow
    '        'drCrossTab("FilterKey") = strCol0
    '        drCrossTab("FormationName") = strCol1
    '        drCrossTab("SecondaryCategory") = strCol2
    '        drCrossTab("TertiaryCategory") = strCol3
    '        drCrossTab("Well") = strCol4

    '        For j As Integer = 4 To dtCrossTab.Columns.Count - 1
    '            drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
    '        Next

    '        dtCrossTab.Rows.Add(drCrossTab)
    '    Next


    '    'strCol0 = String.Empty
    '    strCol1 = String.Empty
    '    strCol2 = String.Empty
    '    strCol3 = String.Empty
    '    strCol4 = String.Empty
    '    strCol5 = String.Empty

    '    Dim dblValue As Double = 0
    '    For i As Integer = 0 To dtCrossTab.Rows.Count - 1
    '        'strCol0 = dtCrossTab.Rows(i)(0).ToString() 'Filter
    '        strCol1 = dtCrossTab.Rows(i)(0).ToString() 'FormationName
    '        strCol2 = dtCrossTab.Rows(i)(1).ToString() 'MainName
    '        strCol3 = dtCrossTab.Rows(i)(2).ToString() 'MinorName  
    '        'strCol4 = dtCrossTab.Rows(i)(3).ToString() 'Well 

    '        Dim wellName() As String = Split(dtCrossTab.Rows(i)(3).ToString(), "|")
    '        strCol4 = wellName(wellName.Count - 1).ToString() 'Well 

    '        For j As Integer = 4 To dtCrossTab.Columns.Count - 1
    '            strCol5 = dtCrossTab.Columns(j).ColumnName 'Coloumn Name

    '            For k As Integer = 0 To dtAsli.Rows.Count - 1
    '                'If strCol0 = dtAsli.Rows(k)(0).ToString And strCol1 = dtAsli.Rows(k)(1).ToString And strCol2 = dtAsli.Rows(k)(2).ToString And strCol3 = dtAsli.Rows(k)(3).ToString And strCol4 = dtAsli.Rows(k)(4).ToString And strCol5 = dtAsli.Rows(k)(5).ToString Then
    '                If strCol1 = dtAsli.Rows(k)(0).ToString And strCol2 = dtAsli.Rows(k)(1).ToString And strCol3 = dtAsli.Rows(k)(2).ToString And strCol4 = dtAsli.Rows(k)(3).ToString And strCol5 = dtAsli.Rows(k)(4).ToString Then
    '                    dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(5).ToString)
    '                    dtCrossTab.Rows(i)(strCol5) = dblValue.ToString("0.00")
    '                    dtCrossTab.AcceptChanges()
    '                End If
    '            Next
    '        Next

    '        dtCrossTab.Rows(i)(3) = Replace(dtCrossTab.Rows(i)(3).ToString(), "|", " ")
    '    Next


    '    Return dtCrossTab


    'End Function

    ''Private Function StringKosongDataTable(ByVal dtCrossTab As DataTable) As DataTable
    ''    Dim strColName1 As String
    ''    Dim strColName2 As String
    ''    Dim strColName3 As String
    ''    Dim strColName4 As String

    ''    Dim dvCrossTab As DataView = dtCrossTab.DefaultView()
    ''    dvCrossTab.Sort = " Well ASC, FormationName ASC, SecondaryCategory ASC, TertiaryCategory ASC "

    ''    dtCrossTab = New DataTable
    ''    dtCrossTab = dvCrossTab.ToTable()

    ''    strColName1 = String.Empty
    ''    strColName2 = String.Empty
    ''    strColName3 = String.Empty
    ''    strColName4 = String.Empty

    ''    For i As Integer = 0 To dtCrossTab.Rows.Count - 1
    ''        If strColName1 = String.Empty Then
    ''            strColName1 = dtCrossTab.Rows(i)(1).ToString
    ''            strColName2 = dtCrossTab.Rows(i)(2).ToString
    ''            strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''            strColName4 = dtCrossTab.Rows(i)(4).ToString
    ''        Else
    ''            If strColName1 = dtCrossTab.Rows(i)(1).ToString Then
    ''                dtCrossTab.Rows(i)(1) = String.Empty
    ''                If strColName2 = dtCrossTab.Rows(i)(2).ToString Then
    ''                    dtCrossTab.Rows(i)(2) = String.Empty
    ''                    If strColName3 = dtCrossTab.Rows(i)(3).ToString Then
    ''                        dtCrossTab.Rows(i)(3) = String.Empty
    ''                        If strColName4 = dtCrossTab.Rows(i)(4).ToString Then
    ''                            dtCrossTab.Rows(i)(4) = String.Empty
    ''                        Else
    ''                            strColName4 = dtCrossTab.Rows(i)(4).ToString
    ''                        End If
    ''                    Else
    ''                        strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''                        strColName4 = dtCrossTab.Rows(i)(4).ToString
    ''                    End If
    ''                Else
    ''                    strColName2 = dtCrossTab.Rows(i)(2).ToString
    ''                    strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''                    strColName4 = dtCrossTab.Rows(i)(4).ToString
    ''                End If
    ''            Else
    ''                strColName1 = dtCrossTab.Rows(i)(1).ToString
    ''                strColName2 = dtCrossTab.Rows(i)(2).ToString
    ''                strColName3 = dtCrossTab.Rows(i)(3).ToString
    ''                strColName4 = dtCrossTab.Rows(i)(4).ToString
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
    '        Return "View Lesson By Formation Crosstab"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property InternalName As String
    '    Get
    '        Return "LessonByFormationCrossTab"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Lable As String
    '    Get
    '        Return "Lesson By Formation Crosstab"
    '    End Get
    'End Property
End Class
