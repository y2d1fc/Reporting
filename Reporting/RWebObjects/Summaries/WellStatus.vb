Imports System.Data.SqlClient

Public Class WellStatus
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim rt As Double = wellDefn.RigRtAboveDatum

            '//ARS-Task-999g
            'add 1 row below in sql query
            'Post_Drill_TVDSS + <%= rt.ToString() %> AS 'Post_Drill_TVDRT', 

            'mail from Brett Oct 14th 2011
            'Under Well_Table, note that we have Post_Drill_TD, and Post_Drill_TVDSS.
            'This is different to what is done elsewhere in the database, where we save MD and TVDRT.  Knowing the TVDSS you can calculate TVDRT, and vice versa, so this isn’t a big problem.  Unless you want TVDRT in your report.
            'Arnold is probably now knowledgeable enough about the reporter to add in a new field.
            'Under the Summaries dataset, under Well Status, we list Post Drill TD, Post Drill TVDSS and Post Drill TVD(calc).  We need to add a new one – Post Drill TVDRT.  This is simply calculated as Well_Table.Post_Drill_TVDSS + Well_Table.Rig_RT_Above_Datum.
            '(It’s still making the stupid assumption that our datum is sea level, so this isn’t perfect, but it’s better than it was.)

            Dim sql = <temp>
                        SELECT 
                            Class_Name AS 'Status', 
                            Planned_TD,
                            Planned_TVDSS,
                            Planned_TVDSS - <%= rt.ToString() %> AS 'Planned_TVD_elevationCode',
                            Post_Drill_TD,
                            Post_Drill_TVDSS, 
                            Post_Drill_TVDSS - <%= rt.ToString() %> AS 'Post_Drill_TVD_elevationCode', 
                            Post_Drill_TVDSS + <%= rt.ToString() %> AS 'Post_Drill_TVDRT',  
                            Well_Table.StatusID AS WellStatus, 
                            WellType,
                            Sidetrack,
                            tblSidetrack.StatusID AS SideStatus, 
                            Planned_TD_MDRT, 
                            Planned_TD_TVDSS, 
                            Planned_TD_TVDSS - <%= rt.ToString() %> AS 'Planned_TD_TVD_elevationCode', 
                            PostDrill_TD_MDRT, 
                            PostDrill_TD_TVDSS, 
                            PostDrill_TD_TVDSS - <%= rt.ToString() %> AS 'PostDrill_TD_TVD_elevationCode', 
                            td_loggermd
                        FROM  
                            Well_Table 
                            LEFT OUTER JOIN tblSidetrack ON Well_Table.Seq = tblSidetrack.WellID  
                            LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID 
                        WHERE 
                            tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Sidetrack, 
                            ko_depth
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Planned_TD", "0.0")
            SetReportFormat("Planned_TD_MDRT", "0.0")
            SetReportFormat("Post_Drill_TVDSS", "0.0")
            SetReportFormat("PostDrill_TD_MDRT", "0.0")
            SetReportFormat("Post_Drill_TVDRT", "0.0")  '//ARS-Task-999g


            SetReportFormat("Post_Drill_TVD_elevationCode", "0.0")
            SetColumnHeader("Post_Drill_TVD_elevationCode", "Post Drill TVD" & wellDefn.ElevationCode)
            SetKeyOverride("Post_Drill_TVD_elevationCode", BaseTableName + "Post_Drill_TVDSS")

            SetReportFormat("PostDrill_TD_TVD_elevationCode", "0.0")
            SetColumnHeader("PostDrill_TD_TVD_elevationCode", "ST Post Drill TD TVD" & wellDefn.ElevationCode)
            SetKeyOverride("PostDrill_TD_TVD_elevationCode", BaseTableName + "Post_Drill_TVDSS")


            SetReportFormat("Planned_TVD_elevationCode", "0.0")
            SetColumnHeader("Planned_TVD_elevationCode", "Planned TD TVD" & wellDefn.ElevationCode)
            SetKeyOverride("Planned_TVD_elevationCode", BaseTableName + "Post_Drill_TVDSS")

            SetReportFormat("Planned_TD_TVD_elevationCode", "0.0")
            SetColumnHeader("Planned_TD_TVD_elevationCode", "ST Planned TVD" & wellDefn.ElevationCode)
            SetKeyOverride("Planned_TD_TVD_elevationCode", BaseTableName + "Post_Drill_TVDSS")

            ''//ARS-Task-999g
            SetReportFormat("Post_Drill_TVDRT", "0.0")
            SetColumnHeader("Post_Drill_TVDRT", "Post Drill TVDRT")
            SetKeyOverride("Post_Drill_TVDRT", BaseTableName + "Post_Drill_TVDSS")  '<-- because of Post Drill TVDRT is a calculated field, there is no unit definition for this field, so we used Post_Drill_TVDSS for unit definition lookup
            ''//-end of ARS-Task-999g

            SetReportFormat("Planned_TD_MDRT", "0.0")
            SetKeyOverride("Planned_TD_MDRT", BaseTableName + "Post_Drill_TVDSS")
            SetReportFormat("Planned_TD_TVDSS", "0.0")
            SetKeyOverride("Planned_TD_TVDSS", BaseTableName + "Post_Drill_TVDSS")
            SetReportFormat("PostDrill_TD_MDRT", "0.0")
            SetKeyOverride("PostDrill_TD_MDRT", BaseTableName + "Post_Drill_TVDSS")
            SetReportFormat("PostDrill_TD_TVDSS", "0.0")
            SetKeyOverride("PostDrill_TD_TVDSS", BaseTableName + "Post_Drill_TVDSS")


            SetReportFormat("td_loggermd", "0.0")
            SetKeyOverride("td_loggermd", "tblSidetracktd_loggermd")
            


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "Sidetrack"
                        bp.DisplayName = "Sidetrack?"

                    Case "Planned TD MDRT"
                        bp.DisplayName = "ST Planned TD MDRT"
                    Case "Planned TD TVDSS"
                        bp.DisplayName = "ST Planned TD TVDSS"
                    Case "PostDrill TD MDRT"
                        bp.DisplayName = "ST Post Drill TD MDRT"
                    Case "PostDrill TD TVDSS"
                        bp.DisplayName = "ST Post Drill TD TVDSS"
                    
                    Case "td loggermd"
                        bp.DisplayName = "ST TD Logger"
                    

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Status"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellStatus"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the status for a well"
        End Get
    End Property

End Class
