Imports System.Data.SqlClient

Public Class LessonLearn
    Inherits BaseClass


    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            If Not wellDefn.DGRDate Is Nothing And Not wellDefn.DGRDateKey Is Nothing Then
                Dim wellObject As WellObject = rep.CurrentWell  'ARS-20120803
                Dim plist As List(Of DatasetParameter)
                plist = wellObject.getPrimaryCategoriesForLessonLearn()
                RecordParameterList(plist)

                Dim strReportDateBegin As String = "'" & wellObject.getDateDGRLessonLearn(wellDefn.DGRDateKey) & "'"
                Dim strReportDateEnd As String = "'" & wellObject.getDateDGRLessonLearn(wellDefn.DGRDateKey, True) & "'"
                Const tandaBegin As String = ">="
                Const tandaEnd As String = "<="


                Dim sql = <temp>
                        SELECT 
	                        M.CatID As 'FilterKey'
	                        , LLDepth As Depth
	                        , LLDate As Date
	                        , LLProblemTitle As 'Problem Title'
	                        , LLProblemDesc As 'Problem Description'
	                        , Case LLImpactOnOpsID When 0 Then 'Critical' When 1 Then 'Serious' When 2 Then 'Minor' When 3 Then 'Suggestion' Else 'Unknown LLImpactOnOpsID value'  End As 'Impact Operation'
                        FROM (Lessons_Learnt LL INNER JOIN LU_Cat_Minor M ON LL.LLCatMinorID = M.CatMinorID)  
	                        LEFT JOIN Well_Formation_Tops_Table W ON LL.LLFTAuto = W.FTAuto
                        WHERE LLHoleID = <%= SqlGUID(wellDefn.HoleId) %>
                            And <%= createSQLFilter("M.CatID") %>
                            And LLDate <%= tandaBegin %><%= strReportDateBegin %> AND LLDate <%= tandaEnd %><%= strReportDateEnd %>
                        ORDER BY LLDepth Asc 
                      </temp>.Value

                Dim dt = Me.Repository.GetDataTable(sql)

                If createSQLFilter("M.CatID") <> "1 = 1" Then
                    'Generate default properties based on the data table schema
                    GenerateDefaultProperties(dt)

                    'loop thru and populate data for the default properties
                    LoadData(dt)

                    SetReportFormat("Depth", "0.00")
                    SetKeyOverride("Depth", "Lessons_LearntLLDepth")

                    'store the parent class name in the property
                    For Each bp As BaseProperty In PropertyList
                        bp.ParentName = InternalName
                    Next
                End If
            End If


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
            Return "DGRLesson"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "View DGR Lesson"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "DGRLesson"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "DGR Lesson"
        End Get
    End Property
End Class
