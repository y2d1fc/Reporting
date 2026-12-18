Imports System.Data.SqlClient

Public Class LinkedDocumentsMultiWell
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

        dc = New DataColumn("WellType")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Well")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatSeqNo")
        dc.DataType = System.Type.GetType("System.Int32")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatMainName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("CatMinorName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("DocTitle")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("DocName")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("DocPath")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        Return dt
    End Function

    Public Shared Function addRow(ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, ByVal parentWell As String) As DataTable

        Dim dr As DataRow
        dr = dt.NewRow()
        dr("FilterKey") = dtSource.Rows(rows)("FilterKey")
        dr("ParentWell") = parentWell.ToString()
        dr("WellType") = dtSource.Rows(rows)("WellType")
        dr("Well") = dtSource.Rows(rows)("Well")
        dr("CatSeqNo") = dtSource.Rows(rows)("CatSeqNo")
        dr("CatName") = dtSource.Rows(rows)("CatName")
        dr("CatMainName") = dtSource.Rows(rows)("CatMainName")
        dr("CatMinorName") = dtSource.Rows(rows)("CatMinorName")
        dr("DocTitle") = dtSource.Rows(rows)("DocTitle")
        dr("DocName") = dtSource.Rows(rows)("DocName")
        dr("DocPath") = dtSource.Rows(rows)("DocPath")

        dt.Rows.Add(dr)

        Return dt
    End Function

    Public Sub New(ByVal rep As DataRepository)
        MyBase.New(rep)

        Try
            Dim wellObject As WellObject = rep.CurrentWell
            Dim plist As List(Of DatasetParameter)
            plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId, rep.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
            RecordParameterList(plist)

            ', Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  

            Dim sql = <temp>
                        SELECT 
	                        tblSideTrack.HoleID As 'FilterKey'
	                        , '' as ParentWell 
                            , tblSideTrack.WellType
	                        , Case tblSideTrack.Sidetrack When 0 Then  Well_Table.Well Else tblSideTrack.WellType end as Well  
	                        , LU_Doc_Cat_Primary.CatSeqNo
	                        , LU_Doc_Cat_Primary.CatName
	                        , LU_Doc_Cat_Main.CatMainName
	                        , LU_Doc_Cat_Minor.CatMinorName
	                        , Linked_Docs.DocTitle
	                        , Linked_Docs.DocName
	                        , Linked_Docs.DocPath
                            , tblSideTrack.Sidetrack
                            , tblSideTrack.ParentHoleId
                            , tblSideTrack.WellID 
                        FROM ((((LU_Doc_Cat_Primary LU_Doc_Cat_Primary 
	                        INNER JOIN LU_Doc_Cat_Main LU_Doc_Cat_Main ON LU_Doc_Cat_Primary.CatID = LU_Doc_Cat_Main.CatID) 
	                        INNER JOIN LU_Doc_Cat_Minor LU_Doc_Cat_Minor ON LU_Doc_Cat_Main.CatMainID = LU_Doc_Cat_Minor.CatMainID) 
	                        INNER JOIN Linked_Docs Linked_Docs ON LU_Doc_Cat_Minor.CatMinorID = Linked_Docs.CatMinorID) 
	                        INNER JOIN tblSideTrack tblSideTrack ON Linked_Docs.HoleID = tblSideTrack.HoleID) 
	                        INNER JOIN Well_Table Well_Table ON tblSideTrack.WellID = Well_Table.Seq
                        WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  
                        ORDER BY Well_Table.Well ASC, tblSideTrack.WellType ASC, LU_Doc_Cat_Primary.CatSeqNo ASC
	                        , LU_Doc_Cat_Main.CatMainName ASC, LU_Doc_Cat_Minor.CatMinorName ASC                         
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            Dim dtCreateDT As DataTable = createDT()
            Dim dtHasil As DataTable = Me.Repository.GetParentWell(dt, dtCreateDT, InternalName)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtHasil)

            'loop thru and populate data for the default properties
            LoadData(dtHasil)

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
            Return "View Linked Documents"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "LinkedDocuments"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Linked Documents"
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

    '    dc = New DataColumn("WellType")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("Well")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatSeqNo")
    '    dc.DataType = System.Type.GetType("System.Int32")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatMainName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("CatMinorName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("DocTitle")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("DocName")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    dc = New DataColumn("DocPath")
    '    dc.DataType = System.Type.GetType("System.String")
    '    dt.Columns.Add(dc)

    '    Return dt
    'End Function

    'Public Shared Function addRow(ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, ByVal parentWell As String) As DataTable

    '    Dim dr As DataRow
    '    dr = dt.NewRow()
    '    dr("ParentWell") = parentWell.ToString()
    '    dr("WellType") = dtSource.Rows(rows)("WellType")
    '    dr("Well") = dtSource.Rows(rows)("Well")
    '    dr("CatSeqNo") = dtSource.Rows(rows)("CatSeqNo")
    '    dr("CatName") = dtSource.Rows(rows)("CatName")
    '    dr("CatMainName") = dtSource.Rows(rows)("CatMainName")
    '    dr("CatMinorName") = dtSource.Rows(rows)("CatMinorName")
    '    dr("DocTitle") = dtSource.Rows(rows)("DocTitle")
    '    dr("DocName") = dtSource.Rows(rows)("DocName")
    '    dr("DocPath") = dtSource.Rows(rows)("DocPath")

    '    dt.Rows.Add(dr)

    '    Return dt
    'End Function

    'Public Sub New(ByVal rep As DataRepository)
    '    MyBase.New(rep)

    '    Try
    '        Dim wellDefn As WellDefinition = rep.CurrentWell.WellDefn

    '        'Dim wellObject As WellObject = rep.CurrentWell
    '        'Dim plist As List(Of DatasetParameter)
    '        'plist = wellObject.getProjectForLessonLearn(rep.CurrentUser.UserId)
    '        'RecordParameterList(plist)

    '        'Dim sql = <temp>
    '        '            SELECT 
    '        '             tblSideTrack.HoleID As 'FilterKey'
    '        '             , tblSideTrack.WellType
    '        '             , Well_Table.Well
    '        '             , LU_Doc_Cat_Primary.CatSeqNo
    '        '             , LU_Doc_Cat_Primary.CatName
    '        '             , LU_Doc_Cat_Main.CatMainName
    '        '             , LU_Doc_Cat_Minor.CatMinorName
    '        '             , Linked_Docs.DocTitle
    '        '             , Linked_Docs.DocName
    '        '             , Linked_Docs.DocPath
    '        '            FROM ((((LU_Doc_Cat_Primary LU_Doc_Cat_Primary 
    '        '             INNER JOIN LU_Doc_Cat_Main LU_Doc_Cat_Main ON LU_Doc_Cat_Primary.CatID = LU_Doc_Cat_Main.CatID) 
    '        '             INNER JOIN LU_Doc_Cat_Minor LU_Doc_Cat_Minor ON LU_Doc_Cat_Main.CatMainID = LU_Doc_Cat_Minor.CatMainID) 
    '        '             INNER JOIN Linked_Docs Linked_Docs ON LU_Doc_Cat_Minor.CatMinorID = Linked_Docs.CatMinorID) 
    '        '             INNER JOIN tblSideTrack tblSideTrack ON Linked_Docs.HoleID = tblSideTrack.HoleID) 
    '        '             INNER JOIN Well_Table Well_Table ON tblSideTrack.WellID = Well_Table.Seq
    '        '            WHERE <%= createSQLFilter("tblSideTrack.HoleID") %>  
    '        '            ORDER BY Well_Table.Well ASC, tblSideTrack.WellType ASC, LU_Doc_Cat_Primary.CatSeqNo ASC
    '        '             , LU_Doc_Cat_Main.CatMainName ASC, LU_Doc_Cat_Minor.CatMinorName ASC                         
    '        '          </temp>.Value

    '        Dim sql = <temp>
    '                    SELECT 
    '                     '' as ParentWell 
    '                     , tblSideTrack.WellType
    '                     , Well_Table.Well
    '                     , LU_Doc_Cat_Primary.CatSeqNo
    '                     , LU_Doc_Cat_Primary.CatName
    '                     , LU_Doc_Cat_Main.CatMainName
    '                     , LU_Doc_Cat_Minor.CatMinorName
    '                     , Linked_Docs.DocTitle
    '                     , Linked_Docs.DocName
    '                     , Linked_Docs.DocPath
    '                     , tblSideTrack.Sidetrack
    '                     , tblSideTrack.ParentHoleId
    '                     , tblSideTrack.WellID 
    '                    FROM ((((LU_Doc_Cat_Primary LU_Doc_Cat_Primary 
    '                     INNER JOIN LU_Doc_Cat_Main LU_Doc_Cat_Main ON LU_Doc_Cat_Primary.CatID = LU_Doc_Cat_Main.CatID) 
    '                     INNER JOIN LU_Doc_Cat_Minor LU_Doc_Cat_Minor ON LU_Doc_Cat_Main.CatMainID = LU_Doc_Cat_Minor.CatMainID) 
    '                     INNER JOIN Linked_Docs Linked_Docs ON LU_Doc_Cat_Minor.CatMinorID = Linked_Docs.CatMinorID) 
    '                     INNER JOIN tblSideTrack tblSideTrack ON Linked_Docs.HoleID = tblSideTrack.HoleID) 
    '                     INNER JOIN Well_Table Well_Table ON tblSideTrack.WellID = Well_Table.Seq
    '                    WHERE <%= createSQLFilterMulti("tblSideTrack.HoleID", wellDefn) %>  
    '                    ORDER BY Well_Table.Well ASC, tblSideTrack.WellType ASC, LU_Doc_Cat_Primary.CatSeqNo ASC
    '                     , LU_Doc_Cat_Main.CatMainName ASC, LU_Doc_Cat_Minor.CatMinorName ASC                         
    '                  </temp>.Value

    '        Dim dt = Me.Repository.GetDataTable(sql)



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
    '        '                HoleId = dt.Rows(intI)("ParentHoleId").ToString()
    '        '                WellType = String.Empty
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
    '        Return "View Linked Documents"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property InternalName As String
    '    Get
    '        Return "LinkedDocuments"
    '    End Get
    'End Property

    'Public Overrides ReadOnly Property Lable As String
    '    Get
    '        Return "Linked Documents"
    '    End Get
    'End Property
End Class
