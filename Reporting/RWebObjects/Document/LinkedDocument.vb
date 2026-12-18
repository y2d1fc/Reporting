Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LinkedDocument
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            'Dim sql = <temp>
            '          select
            '      x.Well 
            '      , a.DocTitle 
            '      , a.DocName 
            '      , a.DocPath
            '      , b.CatMinorSeqNo 
            '      , b.CatMinorName 
            '      , b.CatMinorDesc 
            '      , c.CatMainSeqNo 
            '      , c.CatMainName 
            '      , c.CatMainShort 
            '      , c.CatMainDesc 
            '      , d.CatSeqNo 
            '      , d.CatName 
            '      , d.CatShortName 
            '      , d.CatDescription   
            '     from Well_Table x 
            '      inner join tblSideTrack y on x.Seq = y.WellID 
            '      inner join Linked_Docs a on y.HoleID = a.HoleID 
            '      inner join LU_Doc_Cat_Minor b on a.CatMinorID = b.CatMinorID 
            '      left join LU_Cat_Main c on b.CatMainID = c.CatMainID 
            '      left join LU_Cat_Primary d on c.CatID = d.CatID 
            '          WHERE y.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
            '          order by x.Well 
            '                , a.DocName
            '                , b.CatMinorName
            '                , c.CatMainName
            '                , d.CatName 
            '      </temp>.Value

            Dim sql = <temp>
                        SELECT
				            Well_Table."Well"  
				            , Linked_Docs."DocTitle"
				            , Linked_Docs."DocName"
				            , Linked_Docs."DocPath"
				            , LU_Doc_Cat_Primary."CatSeqNo"
				            , LU_Doc_Cat_Primary."CatName"
				            , LU_Doc_Cat_Primary."CatDescription"
				            , LU_Doc_Cat_Main."CatMainSeqNo"
				            , LU_Doc_Cat_Main."CatMainName"
				            , LU_Doc_Cat_Main."CatMainDesc"
				            , LU_Doc_Cat_Minor."CatMinorSeqNo"
				            , LU_Doc_Cat_Minor."CatMinorName"
				            , LU_Doc_Cat_Minor."CatMinorDesc"
			            FROM (((( LU_Doc_Cat_Primary LU_Doc_Cat_Primary 
				            INNER JOIN  LU_Doc_Cat_Main LU_Doc_Cat_Main ON LU_Doc_Cat_Primary."CatID" = LU_Doc_Cat_Main."CatID") 
				            INNER JOIN  LU_Doc_Cat_Minor LU_Doc_Cat_Minor ON LU_Doc_Cat_Main."CatMainID" = LU_Doc_Cat_Minor."CatMainID") 
				            INNER JOIN  Linked_Docs Linked_Docs ON LU_Doc_Cat_Minor."CatMinorID" = Linked_Docs."CatMinorID") 
				            INNER JOIN  tblSideTrack tblSideTrack ON Linked_Docs."HoleID" = tblSideTrack."HoleID") 
				            INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq" 
			            WHERE tblSideTrack."HoleID" =  <%= SqlGUID(wellDefn.HoleId) %>
                         Order by LU_Doc_Cat_Primary."CatSeqNo"
                    </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "DocTitle"
                        bp.DisplayName = "Document Title"
                    Case "DocName"
                        bp.DisplayName = "Document Name"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Linked Document"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LinkedDocument"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Linked_Docs"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Document"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Linked Document for a well"
        End Get
    End Property
End Class
