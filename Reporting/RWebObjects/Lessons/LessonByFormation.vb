Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LessonByFormation
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                      SELECT 
                        Well_Table.Well, 
                        LL.LLCatMinorID,
                        LL.LLDate,
                        LL.LLDepth,
                        LLImpactOnOpsID = CASE LL.LLImpactOnOpsID
                            WHEN 0 THEN 'Critical'
                            WHEN 1 THEN 'Serious'
                            WHEN 2 THEN 'Minor'
                            WHEN 3 THEN 'Suggestion'
                            ELSE 'Unknown LLImpactOnOpsID value'
                        END,
                        LL.LLFollowUpRequired,
                        LL.LLCompletionDate,
                        LL.LLProblemDesc,
                        LL.LLImmediateCause,
                        LL.LLRootCause,
                        LL.LLSolutionApplied,
                        LL.LLFollowUpResults,
                        LU_Cat_Minor.CatMinorName,
                        F.Formation_Name,
                        LU_Cat_Main.CatMainName,
                        LU_Cat_Primary.CatName
                      FROM ((((((Well_Table INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID)
                         INNER JOIN Lessons_Learnt LL ON tblSideTrack.HoleID = LL.LLHoleID)
                         INNER JOIN LU_Cat_Minor ON LL.LLCatMinorID = LU_Cat_Minor.CatMinorID)
                         RIGHT OUTER JOIN Well_Formation_Tops_Table WFT ON LL.LLFTAuto = WFT.FTAuto)
                         INNER JOIN LU_Formations F ON WFT.FormationID = F.FormationID)
                         INNER JOIN LU_Cat_Main ON LU_Cat_Minor.CatMainID = LU_Cat_Main.CatMainID)
                         INNER JOIN LU_Cat_Primary ON LU_Cat_Main.CatID = LU_Cat_Primary.CatID
                      WHERE tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                      ORDER BY 
                        F.Formation_Name ASC, 
                        LU_Cat_Primary.CatName ASC,
                        LU_Cat_Main.CatMainName ASC, 
                        LU_Cat_Minor.CatMinorName ASC
                  </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("LLDepth", "0.0")




            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "CatMinorName"
                        bp.DisplayName = "Minor Category"
                    Case "CatMainName"
                        bp.DisplayName = "Main Category"

                    Case "CatName"
                        bp.DisplayName = "Primary Category"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Lessons by Formation"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LessonsbyFormation"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Lessons_Learnt"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Lessons"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Lessons by formation for a well"
        End Get
    End Property
End Class
