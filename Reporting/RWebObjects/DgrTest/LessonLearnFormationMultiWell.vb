Imports System.Data.SqlClient

Public Class LessonLearnFormationMultiWell
    Inherits BaseClass


    Private Function createDT() As DataTable
        Dim dt As DataTable = New DataTable()
        Dim dc As DataColumn
        'Dim dr As DataRow

        dc = New DataColumn("FilterKey")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        dc = New DataColumn("ParentWell")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Well")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("WellType")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Formation_Name")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Date")
        dc.DataType = System.Type.GetType("System.DateTime")
        dt.Columns.Add(dc)

        dc = New DataColumn("Depth")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Impact Operation")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Follow Up")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Completion Date")
        dc.DataType = System.Type.GetType("System.DateTime")
        dt.Columns.Add(dc)

        dc = New DataColumn("Problem Desc")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Immediate Cause")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Root Cause")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Solution Applied")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Followup Results")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatMinorName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatMainName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        Return dt
    End Function

    Public Shared Function addRow(ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, ByVal parentWell As String) As DataTable

        Dim dr As DataRow
        dr = dt.NewRow()
        dr("FilterKey") = dtSource.Rows(rows)("FilterKey")
        dr("ParentWell") = parentWell.ToString()
        dr("Well") = dtSource.Rows(rows)("Well")
        dr("WellType") = dtSource.Rows(rows)("WellType")
        dr("Formation_Name") = dtSource.Rows(rows)("Formation_Name")
        dr("Date") = dtSource.Rows(rows)("Date")
        dr("Depth") = dtSource.Rows(rows)("Depth")
        dr("Impact Operation") = dtSource.Rows(rows)("Impact Operation")
        dr("Follow Up") = IIf(CBool(dtSource.Rows(rows)("Follow Up")), "Yes", "No")
        dr("Completion Date") = dtSource.Rows(rows)("Completion Date")
        dr("Problem Desc") = dtSource.Rows(rows)("Problem Desc")
        dr("Immediate Cause") = dtSource.Rows(rows)("Immediate Cause")
        dr("Root Cause") = dtSource.Rows(rows)("Root Cause")
        dr("Solution Applied") = dtSource.Rows(rows)("Solution Applied")
        dr("Followup Results") = dtSource.Rows(rows)("Followup Results")
        dr("CatMinorName") = dtSource.Rows(rows)("CatMinorName")
        dr("CatMainName") = dtSource.Rows(rows)("CatMainName")
        dr("CatName") = dtSource.Rows(rows)("CatName")

        dt.Rows.Add(dr)

        Return dt
    End Function

    Public Sub New(ByVal rep As DataRepository)
        MyBase.New(rep)

        Try
            Dim wellObject As WellObject = rep.CurrentWell
            Dim plist As List(Of DatasetParameter)
            Dim sql As String
            plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)

            RecordParameterList(plist)

            If wellObject.WellDefn.QueryLessonLearned Is Nothing Then
                sql = <temp>
                        SELECT 
	                        tblSideTrack.HoleID As 'FilterKey'
	                        , '' as ParentWell 
                            , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
	                        , tblSideTrack.WellType
                            , LU_Formations.Formation_Name
	                        , Lessons_Learnt.LLDate As Date
	                        , Lessons_Learnt.LLDepth As Depth
	                        , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
	                        , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
	                        , Lessons_Learnt.LLCompletionDate As 'Completion Date'
	                        , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
	                        , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
	                        , Lessons_Learnt.LLRootCause As 'Root Cause'
	                        , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
	                        , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
	                        , LU_Cat_Minor.CatMinorName
	                        , LU_Cat_Main.CatMainName
	                        , LU_Cat_Primary.CatName 
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID 
	                    FROM ((((((Well_Table Well_Table 
	                        INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                        INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
	                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
                            RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
	                        INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
                        WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>
                        ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
                      </temp>.Value
            Else
                sql = <temp>
                        SELECT 
	                        tblSideTrack.HoleID As 'FilterKey'
                            , '' as ParentWell 
	                        , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
	                        , tblSideTrack.WellType
                            , LU_Formations.Formation_Name
	                        , Lessons_Learnt.LLDate As Date
	                        , Lessons_Learnt.LLDepth As Depth
	                        , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
	                        , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
	                        , Lessons_Learnt.LLCompletionDate As 'Completion Date'
	                        , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
	                        , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
	                        , Lessons_Learnt.LLRootCause As 'Root Cause'
	                        , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
	                        , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
	                        , LU_Cat_Minor.CatMinorName
	                        , LU_Cat_Main.CatMainName
	                        , LU_Cat_Primary.CatName 
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID 
	                    FROM ((((((Well_Table Well_Table 
	                        INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                        INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
	                        INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
                            RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
	                        INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
                            INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
	                        INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
                        WHERE <%= createSQLFilter("tblSideTrack.HoleID") %> AND <%= wellObject.WellDefn.QueryLessonLearned %>
                        ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
                      </temp>.Value
            End If

            Dim dt = Me.Repository.GetDataTable(sql)

            Dim dtCreateDT As DataTable = createDT()
            Dim dtHasil As DataTable = Me.Repository.GetParentWell(dt, dtCreateDT, InternalName)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtHasil)

            'loop thru and populate data for the default properties
            LoadData(dtHasil)


            SetReportFormat("Depth", "0.00")
            SetKeyOverride("Depth", "Lessons_LearntLLDepth")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next


        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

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
            Return "View Lesson Learned By Formation"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "LessonLearnedByFormation"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Lesson Learned By Formation"
        End Get
    End Property

    'Remark YFC 20131121 
    'Versi 39 sebelumnya (Query nya menggunakan Multi Well)

    'Private Function createDT() As DataTable
    '    Dim dt As DataTable = New DataTable()
    '    Dim dc As DataColumn
    '    'Dim dr As DataRow

    '    dc = New DataColumn("ParentWell")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Well")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("WellType")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Formation_Name")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Date")
    '    dc.DataType = System.Type.GetType("System.DateTime")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Depth")
    '    dc.DataType = System.Type.GetType("System.Decimal")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Impact Operation")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Follow Up")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Completion Date")
    '    dc.DataType = System.Type.GetType("System.DateTime")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Problem Desc")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Immediate Cause")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Root Cause")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Solution Applied")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Followup Results")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatMinorName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatMainName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    Return dt
    'End Function

    'Public Shared Function addRow(ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, ByVal parentWell As String) As DataTable

    '    Dim dr As DataRow
    '    dr = dt.NewRow()
    '    dr("ParentWell") = parentWell.ToString()
    '    dr("Well") = dtSource.Rows(rows)("Well")
    '    dr("WellType") = dtSource.Rows(rows)("WellType")
    '    dr("Formation_Name") = dtSource.Rows(rows)("Formation_Name")
    '    dr("Date") = dtSource.Rows(rows)("Date")
    '    dr("Depth") = dtSource.Rows(rows)("Depth")
    '    dr("Impact Operation") = dtSource.Rows(rows)("Impact Operation")
    '    dr("Follow Up") = dtSource.Rows(rows)("Follow Up")
    '    dr("Completion Date") = dtSource.Rows(rows)("Completion Date")
    '    dr("Problem Desc") = dtSource.Rows(rows)("Problem Desc")
    '    dr("Immediate Cause") = dtSource.Rows(rows)("Immediate Cause")
    '    dr("Root Cause") = dtSource.Rows(rows)("Root Cause")
    '    dr("Solution Applied") = dtSource.Rows(rows)("Solution Applied")
    '    dr("Followup Results") = dtSource.Rows(rows)("Followup Results")
    '    dr("CatMinorName") = dtSource.Rows(rows)("CatMinorName")
    '    dr("CatMainName") = dtSource.Rows(rows)("CatMainName")
    '    dr("CatName") = dtSource.Rows(rows)("CatName")

    '    dt.Rows.Add(dr)

    '    Return dt
    'End Function

    'Public Sub New(ByVal rep As DataRepository)
    '    MyBase.New(rep)

    '    Try
    '        Dim wellDefn As WellDefinition = rep.CurrentWell.WellDefn
    '        Dim sqlQuery As String

    '        'For intI As Integer = 0 To plist.Count - 1
    '        '    For intJ As Integer = 0 To wellDefn.HoleIdMulti.Count - 1
    '        '        If plist(intI).ParameterKey.Trim = wellDefn.HoleIdMulti(intJ).Trim Then
    '        '            plist(intI).Include = True
    '        '            Exit For
    '        '        End If
    '        '    Next
    '        'Next

    '        ', tblSideTrack.Sidetrack
    '        ', tblSideTrack.ParentHoleId
    '        ', tblSideTrack.WellID

    '        If wellDefn.QueryLessonLearned Is Nothing Then
    '            sqlQuery = <temp>
    '                    SELECT
    '                        '' as ParentWell  
    '                     , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
    '                     , tblSideTrack.WellType
    '                        , LU_Formations.Formation_Name
    '                     , Lessons_Learnt.LLDate As Date
    '                     , Lessons_Learnt.LLDepth As Depth
    '                     , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
    '                     , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
    '                     , Lessons_Learnt.LLCompletionDate As 'Completion Date'
    '                     , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
    '                     , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
    '                     , Lessons_Learnt.LLRootCause As 'Root Cause'
    '                     , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
    '                     , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
    '                     , LU_Cat_Minor.CatMinorName
    '                     , LU_Cat_Main.CatMainName
    '                     , LU_Cat_Primary.CatName 
    '                        , tblSideTrack.Sidetrack
    '                        , tblSideTrack.ParentHoleId
    '                        , tblSideTrack.WellID
    '                    FROM ((((((Well_Table Well_Table 
    '                     INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
    '                     INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
    '                     INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
    '                        RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
    '                     INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
    '                    WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>
    '                    ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
    '                  </temp>.Value
    '        Else
    '            sqlQuery = <temp>
    '                    SELECT
    '                        '' as ParentWell   
    '                     , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
    '                     , tblSideTrack.WellType
    '                        , LU_Formations.Formation_Name
    '                     , Lessons_Learnt.LLDate As Date
    '                     , Lessons_Learnt.LLDepth As Depth
    '                     , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
    '                     , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
    '                     , Lessons_Learnt.LLCompletionDate As 'Completion Date'
    '                     , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
    '                     , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
    '                     , Lessons_Learnt.LLRootCause As 'Root Cause'
    '                     , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
    '                     , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
    '                     , LU_Cat_Minor.CatMinorName
    '                     , LU_Cat_Main.CatMainName
    '                     , LU_Cat_Primary.CatName 
    '                        , tblSideTrack.Sidetrack
    '                        , tblSideTrack.ParentHoleId
    '                        , tblSideTrack.WellID
    '                    FROM ((((((Well_Table Well_Table 
    '                     INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
    '                     INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
    '                     INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
    '                        RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '                     INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '                        INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
    '                     INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
    '                    WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %> AND <%= wellDefn.QueryLessonLearned %>
    '                    ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
    '                  </temp>.Value
    '        End If

    '        'Dim wellObject As WellObject = rep.CurrentWell
    '        'Dim plist As List(Of DatasetParameter)
    '        'Dim sql As String
    '        'plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId)
    '        'RecordParameterList(plist)

    '        'If WellObject.WellDefn.QueryLessonLearned Is Nothing Then
    '        '    SQL = <temp>
    '        '            SELECT 
    '        '             tblSideTrack.HoleID As 'FilterKey'
    '        '             , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
    '        '             , tblSideTrack.WellType
    '        '                , LU_Formations.Formation_Name
    '        '             , Lessons_Learnt.LLDate As Date
    '        '             , Lessons_Learnt.LLDepth As Depth
    '        '             , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
    '        '             , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
    '        '             , Lessons_Learnt.LLCompletionDate As 'Completion Date'
    '        '             , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
    '        '             , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
    '        '             , Lessons_Learnt.LLRootCause As 'Root Cause'
    '        '             , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
    '        '             , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
    '        '             , LU_Cat_Minor.CatMinorName
    '        '             , LU_Cat_Main.CatMainName
    '        '             , LU_Cat_Primary.CatName 
    '        '            FROM ((((((Well_Table Well_Table 
    '        '             INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
    '        '             INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
    '        '             INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
    '        '                RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '             INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
    '        '             INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
    '        '            WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>
    '        '            ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
    '        '          </temp>.Value
    '        'Else
    '        '    SQL = <temp>
    '        '            SELECT 
    '        '             tblSideTrack.HoleID As 'FilterKey'
    '        '             , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
    '        '             , tblSideTrack.WellType
    '        '                , LU_Formations.Formation_Name
    '        '             , Lessons_Learnt.LLDate As Date
    '        '             , Lessons_Learnt.LLDepth As Depth
    '        '             , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
    '        '             , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
    '        '             , Lessons_Learnt.LLCompletionDate As 'Completion Date'
    '        '             , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
    '        '             , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
    '        '             , Lessons_Learnt.LLRootCause As 'Root Cause'
    '        '             , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
    '        '             , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
    '        '             , LU_Cat_Minor.CatMinorName
    '        '             , LU_Cat_Main.CatMainName
    '        '             , LU_Cat_Primary.CatName 
    '        '            FROM ((((((Well_Table Well_Table 
    '        '             INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
    '        '             INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
    '        '             INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
    '        '                RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '             INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
    '        '             INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
    '        '            WHERE <%= createSQLFilter("tblSideTrack.HoleID") %> AND <%= WellObject.WellDefn.QueryLessonLearned %>
    '        '            ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
    '        '          </temp>.Value
    '        'End If

    '        'Dim sql = <temp>
    '        '            SELECT 
    '        '             tblSideTrack.HoleID As 'FilterKey'
    '        '             , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
    '        '             , tblSideTrack.WellType
    '        '                , LU_Formations.Formation_Name
    '        '             , Lessons_Learnt.LLDate As Date
    '        '             , Lessons_Learnt.LLDepth As Depth
    '        '             , Case Lessons_Learnt.LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value' End As 'Impact Operation'
    '        '             , Lessons_Learnt.LLFollowUpRequired As 'Follow Up'
    '        '             , Lessons_Learnt.LLCompletionDate As 'Completion Date'
    '        '             , Lessons_Learnt.LLProblemDesc As 'Problem Desc'
    '        '             , Lessons_Learnt.LLImmediateCause As 'Immediate Cause'
    '        '             , Lessons_Learnt.LLRootCause As 'Root Cause'
    '        '             , Lessons_Learnt.LLSolutionApplied As 'Solution Applied'
    '        '             , Lessons_Learnt.LLFollowUpResults As 'Followup Results'
    '        '             , LU_Cat_Minor.CatMinorName
    '        '             , LU_Cat_Main.CatMainName
    '        '             , LU_Cat_Primary.CatName 
    '        '            FROM ((((((Well_Table Well_Table 
    '        '             INNER JOIN tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
    '        '             INNER JOIN Lessons_Learnt Lessons_Learnt ON tblSideTrack."HoleID" = Lessons_Learnt."LLHoleID") 
    '        '             INNER JOIN LU_Cat_Minor LU_Cat_Minor ON Lessons_Learnt."LLCatMinorID" = LU_Cat_Minor."CatMinorID") 
    '        '                RIGHT OUTER JOIN Well_Formation_Tops_Table Well_Formation_Tops_Table ON Lessons_Learnt."LLFTAuto" = Well_Formation_Tops_Table."FTAuto") 
    '        '             INNER JOIN LU_Formations LU_Formations ON Well_Formation_Tops_Table."FormationID" = LU_Formations."FormationID") 
    '        '                INNER JOIN LU_Cat_Main LU_Cat_Main ON LU_Cat_Minor."CatMainID" = LU_Cat_Main."CatMainID") 
    '        '             INNER JOIN LU_Cat_Primary LU_Cat_Primary ON LU_Cat_Main."CatID" = LU_Cat_Primary."CatID" 
    '        '            WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>
    '        '            ORDER BY Well ASC, LU_Cat_Primary.CatName ASC, LU_Cat_Main.CatMainName ASC, LU_Cat_Minor.CatMinorName ASC  
    '        '          </temp>.Value

    '        Dim dt = Me.Repository.GetDataTable(sqlQuery)

    '        Dim dtCreateDT As DataTable = createDT()
    '        Dim dtHasil As DataTable = Me.Repository.GetParentWell(dt, dtCreateDT, InternalName)

    '        'Generate default properties based on the data table schema
    '        GenerateDefaultProperties(dtHasil) 'dt)

    '        'loop thru and populate data for the default properties
    '        LoadData(dtHasil)

    '        'Dim HoleId As String = String.Empty
    '        'Dim WellId As String = String.Empty
    '        'Dim WellType As String
    '        'Dim CountSideTrack As Integer
    '        'Dim dtHasil As DataTable = createDT()
    '        'If dt.Rows.Count > 0 Then
    '        '    For intI As Integer = 0 To dt.Rows.Count - 1
    '        '        WellType = String.Empty


    '        '        If CBool(dt.Rows(intI)("Sidetrack")) = True Then
    '        '            WellId = dt.Rows(intI)("WellID").ToString()
    '        '            SQL = <temp>
    '        '                    select 
    '        '                     Count(Parent.WellID) AS Count
    '        '                    from tblSideTrack Parent 
    '        '                     inner join Well_Table ParentWell ON ParentWell."Seq" = Parent."WellID"  
    '        '                    where Parent.WellID = <%= BaseClass.SqlGUID(WellId) %>
    '        '                  </temp>.Value

    '        '            Dim dtCountSideTrack = Me.Repository.GetDataTable(SQL)
    '        '            If dtCountSideTrack.Rows.Count > 0 Then
    '        '                CountSideTrack = CInt(dtCountSideTrack.Rows(0)("Count"))
    '        '                HoleId = dt.Rows(intI)("ParentHoleId").ToString()
    '        '                WellType = String.Empty
    '        '                For intJ As Integer = 0 To CountSideTrack - 1
    '        '                    SQL = <temp>
    '        '                    select 
    '        '                     Case Parent.Sidetrack When 0 Then  ParentWell.Well Else Parent.WellType end as WellType
    '        '                        , Parent.ParentHoleId
    '        '                    from tblSideTrack Parent 
    '        '                     inner join Well_Table ParentWell ON ParentWell."Seq" = Parent."WellID"  
    '        '                    where Parent.HoleId = <%= BaseClass.SqlGUID(HoleId) %>
    '        '                          </temp>.Value

    '        '                    Dim dtSideTrack = Me.Repository.GetDataTable(SQL)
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

    '        '            If WellType <> String.Empty Then
    '        '                WellType = Mid(WellType, 1, Len(WellType) - 1)
    '        '            End If
    '        '        End If

    '        '        dtHasil = addRow(intI, dt, dtHasil, WellType)
    '        '    Next
    '        'End If

    '        ''Generate default properties based on the data table schema
    '        'GenerateDefaultProperties(dtHasil)

    '        ''loop thru and populate data for the default properties
    '        'LoadData(dtHasil)

    '        SetReportFormat("Depth", "0.00")
    '        SetKeyOverride("Depth", "Lessons_LearntLLDepth")

    '        'store the parent class name in the property
    '        For Each bp As BaseProperty In PropertyList
    '            bp.ParentName = InternalName
    '        Next


    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    'End Sub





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
    '        Return "View Lesson Learned By Formation"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property InternalName As String
    '    Get
    '        Return "LessonLearnedByFormation"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Lable As String
    '    Get
    '        Return "Lesson Learned By Formation"
    '    End Get
    'End Property
End Class
