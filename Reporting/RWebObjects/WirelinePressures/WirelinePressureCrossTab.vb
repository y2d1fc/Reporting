Imports System.Data.SqlClient

Public Class WirelinePressureCrosstab
    Inherits BaseClass

    Private Function getColoumn() As DataTable
        Dim dtColoumn As DataTable = New DataTable()
        Dim dcColoumn As DataColumn
        Dim drColoumn As DataRow

        dcColoumn = New DataColumn("Colounm")
        dcColoumn.DataType = System.Type.GetType("System.String")
        dtColoumn.Columns.Add(dcColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Valid"
        dtColoumn.Rows.Add(drColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Tight"
        dtColoumn.Rows.Add(drColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Dry"
        dtColoumn.Rows.Add(drColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Seal Failure"
        dtColoumn.Rows.Add(drColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Aborted"
        dtColoumn.Rows.Add(drColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Super Charged"
        dtColoumn.Rows.Add(drColoumn)

        drColoumn = dtColoumn.NewRow()
        drColoumn("Colounm") = "Unstable"
        dtColoumn.Rows.Add(drColoumn)

        Return dtColoumn
    End Function

    Private Function CreateDataCrossTab(ByVal rep As DataRepository, Optional ByVal wellDefn As WellDefinition = Nothing, Optional ByVal holeId As String = Nothing, Optional ByVal SuiteRunNo As String = Nothing) As DataTable
        Dim sql As String = String.Empty
        Dim sqlRow As String = String.Empty
        Dim sqlLooping As String = String.Empty
        Dim sqlColoumnIn As String = String.Empty

        If SuiteRunNo Is Nothing Then
            sql = <temp>
                        SELECT
	                        Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
	                        , Wireline_Pressure_Data_Table."Pretest_Result" 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
	                        , Count(Wireline_Run_Table."Run_Number") AS 'Count'
                        FROM (((((((( Well_Table Well_Table 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                        INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
	                        LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
	                        INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
                            AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
	                        AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                        GROUP BY Wireline_Pressure_Data_Table."WRAuto" 
	                        , Wireline_Pressure_Data_Table."Pretest_Result"
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  
	                  </temp>.Value


            sqlRow = <temp>
                        SELECT DISTINCT
	                        Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
                        FROM (((((((( Well_Table Well_Table 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                        INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
	                        LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
	                        INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
                            AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
	                        AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                        ORDER BY Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" ASC   
                      </temp>.Value

            sqlLooping = <temp>
                            SELECT DISTINCT
	                            Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
	                        FROM (((((((( Well_Table Well_Table 
	                            INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                            INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
	                            INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
	                            INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
	                            INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                            INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
	                            LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
	                            INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
	                            INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
                                AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
	                            AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                         </temp>.Value
        Else
            sql = <temp>
                        SELECT
	                        Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
	                        , Wireline_Pressure_Data_Table."Pretest_Result" 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
	                        , Count(Wireline_Run_Table."Run_Number") AS 'Count'
                        FROM (((((((( Well_Table Well_Table 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                        INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
	                        LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
	                        INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %>
                            AND Wireline_Pressure_Data_Table.WRAuto = <%= SqlGUID(SuiteRunNo) %>  
	                        AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                        GROUP BY Wireline_Pressure_Data_Table."WRAuto" 
	                        , Wireline_Pressure_Data_Table."Pretest_Result"
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  
	                  </temp>.Value


            sqlRow = <temp>
                        SELECT DISTINCT
	                        Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
                        FROM (((((((( Well_Table Well_Table 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                        INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
	                        LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
	                        INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %>
                            AND Wireline_Pressure_Data_Table.WRAuto = <%= SqlGUID(SuiteRunNo) %>  
	                        AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                        ORDER BY Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" ASC   
                      </temp>.Value

            sqlLooping = <temp>
                            SELECT DISTINCT
	                            Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
	                        FROM (((((((( Well_Table Well_Table 
	                            INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
	                            INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
	                            INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
	                            INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
	                            INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                            INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
	                            LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
	                            INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
	                            INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %>
                                AND Wireline_Pressure_Data_Table.WRAuto = <%= SqlGUID(SuiteRunNo) %>  
	                            AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                         </temp>.Value
        End If



        Dim dtColoumn As New DataTable
        dtColoumn = getColoumn()

        Dim dtRow As New DataTable
        dtRow = rep.GetDataTable(sqlRow)

        Dim dtLooping As New DataTable
        dtLooping = rep.GetDataTable(sqlLooping)

        Dim dtAsli As New DataTable
        dtAsli = rep.GetDataTable(sql)

        For intI As Integer = 0 To dtLooping.Rows.Count - 1
            If SuiteRunNo Is Nothing Then
                sqlColoumnIn = <temp>
                        SELECT DISTINCT
                         Wireline_Pressure_Data_Table."Pretest_Result" 
                        FROM (((((((( Well_Table Well_Table 
                         INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
                         INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
                         INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
                         INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
                         INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
                         INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
                         LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
                         INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
                         INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
                            AND Wireline_Pressure_Data_Table."WRAuto" = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
                         AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                        ORDER BY Wireline_Pressure_Data_Table."Pretest_Result" ASC                
                      </temp>.Value
            Else
                sqlColoumnIn = <temp>
                        SELECT DISTINCT
                         Wireline_Pressure_Data_Table."Pretest_Result" 
                        FROM (((((((( Well_Table Well_Table 
                         INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
                         INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
                         INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
                         INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
                         INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
                         INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
                         LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
                         INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
                         INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %>
                            AND Wireline_Pressure_Data_Table."WRAuto" = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
                         AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
                        ORDER BY Wireline_Pressure_Data_Table."Pretest_Result" ASC                
                      </temp>.Value
            End If


            Dim dtColoumnIn As New DataTable
            dtColoumnIn = rep.GetDataTable(sqlColoumnIn)

            Dim strColoumnIn As String = String.Empty
            'strColoumnIn = "( "
            For intK As Integer = 0 To dtColoumnIn.Rows.Count - 1
                strColoumnIn = " Colounm <> '" + dtColoumnIn.Rows(intK)(0).ToString() + "' And "
            Next
            strColoumnIn = Mid(strColoumnIn, 1, Len(strColoumnIn) - 4)

            Dim dv As New DataView
            dv = dtColoumn.DefaultView
            dv.RowFilter = strColoumnIn

            dtColoumnIn = dv.ToTable

            Dim dtMaster As New DataTable
            dtMaster = dtColoumnIn

            Dim dr As DataRow
            For intJ As Integer = 0 To dtMaster.Rows.Count - 1
                dr = dtAsli.NewRow()

                dr("FilterKey") = dtLooping.Rows(intI)(0).ToString()
                dr("Pretest_Result") = dtMaster.Rows(intJ)(0).ToString()
                dr("Run") = String.Empty
                dr("Count") = 0

                dtAsli.Rows.Add(dr)
            Next
        Next


        Dim dtCrossTab As New DataTable
        If dtAsli.Rows.Count > 0 Then
            dtCrossTab = crossTab(dtAsli, dtColoumn, dtRow)
        End If

        Return dtCrossTab
    End Function

    Public Sub New(ByVal rep As DataRepository, ByRef dtCrossTab As DataTable, ByVal holeId As String, ByVal suiteRunNo As String, Optional ByVal bFrom As Boolean = False)
        dtCrossTab = CreateDataCrossTab(rep, Nothing, holeId, suiteRunNo)
    End Sub

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            Dim dtCrossTab As New DataTable
            dtCrossTab = CreateDataCrossTab(rep, wellDefn)

            'Dim sql = <temp>
            '            SELECT
            '             Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
            '             , Wireline_Pressure_Data_Table."Pretest_Result" 
            '             , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
            '             , Count(Wireline_Run_Table."Run_Number") AS 'Count'
            '            FROM (((((((( Well_Table Well_Table 
            '             INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
            '             INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
            '             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
            '             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
            '             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '             INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
            '             LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
            '             INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
            '             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
            '            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
            '                AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
            '             AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
            '            GROUP BY Wireline_Pressure_Data_Table."WRAuto" 
            '             , Wireline_Pressure_Data_Table."Pretest_Result"
            '             , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  
            '       </temp>.Value

            ''Dim sqlColoumnIn = <temp>
            ''            SELECT DISTINCT
            ''             Wireline_Pressure_Data_Table."Pretest_Result" 
            ''            FROM (((((((( Well_Table Well_Table 
            ''             INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
            ''             INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
            ''             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
            ''             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
            ''             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            ''             INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
            ''             LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
            ''             INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
            ''             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
            ''            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
            ''                AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
            ''             AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
            ''            ORDER BY Wireline_Pressure_Data_Table."Pretest_Result" ASC                
            ''          </temp>.Value

            ''Dim sqlColoumn = <temp>
            ''            SELECT DISTINCT
            ''             Wireline_Pressure_Data_Table."Pretest_Result" 
            ''            FROM (((((((( Well_Table Well_Table 
            ''             INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
            ''             INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
            ''             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
            ''             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
            ''             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            ''             INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
            ''             LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
            ''             INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
            ''             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
            ''            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
            ''                AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
            ''             AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
            ''            ORDER BY Wireline_Pressure_Data_Table."Pretest_Result" ASC                
            ''          </temp>.Value

            'Dim sqlRow = <temp>
            '            SELECT DISTINCT
            '             Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
            '             , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
            '            FROM (((((((( Well_Table Well_Table 
            '             INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
            '             INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
            '             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
            '             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
            '             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '             INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
            '             LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
            '             INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
            '             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
            '            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
            '                AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
            '             AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
            '            ORDER BY Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" ASC   
            '          </temp>.Value

            'Dim sqlLooping = <temp>
            '                SELECT DISTINCT
            '                 Wireline_Pressure_Data_Table."WRAuto" AS 'FilterKey' 
            '             FROM (((((((( Well_Table Well_Table 
            '                 INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
            '                 INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
            '                 INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
            '                 INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
            '                 INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '                 INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
            '                 LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
            '                 INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
            '                 INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
            '                WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
            '                    AND <%= Me.createSQLFilter("Wireline_Pressure_Data_Table.WRAuto") %>
            '                 AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
            '             </temp>.Value

            ''Dim dtColoumn As New DataTable
            ''dtColoumn = Me.Repository.GetDataTable(sqlColoumn)



            'Dim dtColoumn As New DataTable
            'dtColoumn = getColoumn()

            'Dim dtRow As New DataTable
            'dtRow = Me.Repository.GetDataTable(sqlRow)

            'Dim dtLooping As New DataTable
            'dtLooping = Me.Repository.GetDataTable(sqlLooping)

            'Dim dtAsli As New DataTable
            'dtAsli = Me.Repository.GetDataTable(sql)

            'For intI As Integer = 0 To dtLooping.Rows.Count - 1
            '    Dim sqlColoumnIn = <temp>
            '            SELECT DISTINCT
            '             Wireline_Pressure_Data_Table."Pretest_Result" 
            '            FROM (((((((( Well_Table Well_Table 
            '             INNER JOIN  tblSideTrack tblSideTrack ON Well_Table."Seq" = tblSideTrack."WellID") 
            '             INNER JOIN  LU_Well_Elevations LU_Well_Elevations ON Well_Table."WEAuto" = LU_Well_Elevations."WEAuto") 
            '             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON tblSideTrack."HoleID" = Wireline_Header_Table."HoleID") 
            '             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Header_Table."WHAuto" = Wireline_Run_Table."WHAuto") 
            '             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '             INNER JOIN  Wireline_Pressure_Data_Table Wireline_Pressure_Data_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Data_Table."WRAuto") 
            '             LEFT OUTER JOIN  Wireline_Pressure_Header_Table Wireline_Pressure_Header_Table ON Wireline_Run_Table."WRAuto" = Wireline_Pressure_Header_Table."WRAuto") 
            '             INNER JOIN  Wireline_Mud_Table Wireline_Mud_Table ON Wireline_Run_Table."WMAuto" = Wireline_Mud_Table."WMAuto") 
            '             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID" 
            '            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
            '                AND Wireline_Pressure_Data_Table."WRAuto" = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
            '             AND NOT Wireline_Pressure_Data_Table."Pretest_Result" IS NULL
            '            ORDER BY Wireline_Pressure_Data_Table."Pretest_Result" ASC                
            '          </temp>.Value

            '    Dim dtColoumnIn As New DataTable
            '    dtColoumnIn = Me.Repository.GetDataTable(sqlColoumnIn)

            '    Dim strColoumnIn As String = String.Empty
            '    'strColoumnIn = "( "
            '    For intK As Integer = 0 To dtColoumnIn.Rows.Count - 1
            '        strColoumnIn = " Colounm <> '" + dtColoumnIn.Rows(intK)(0).ToString() + "' And "
            '    Next
            '    strColoumnIn = Mid(strColoumnIn, 1, Len(strColoumnIn) - 4)

            '    Dim dv As New DataView
            '    dv = dtColoumn.DefaultView
            '    dv.RowFilter = strColoumnIn

            '    dtColoumnIn = dv.ToTable

            '    Dim dtMaster As New DataTable
            '    dtMaster = dtColoumnIn

            '    Dim dr As DataRow
            '    For intJ As Integer = 0 To dtMaster.Rows.Count - 1
            '        dr = dtAsli.NewRow()

            '        dr("FilterKey") = dtLooping.Rows(intI)(0).ToString()
            '        dr("Pretest_Result") = dtMaster.Rows(intJ)(0).ToString()
            '        dr("Run") = String.Empty
            '        dr("Count") = 0

            '        dtAsli.Rows.Add(dr)
            '    Next
            'Next


            'Dim dtCrossTab As New DataTable
            'If dtAsli.Rows.Count > 0 Then
            '    dtCrossTab = crossTab(dtAsli, dtColoumn, dtRow)
            'End If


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
                        dblValue = System.Convert.ToDouble(dtAsli.Rows(k)(3).ToString)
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
            Return "Wireline Pressure Crosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelinePressureCrossTab"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "WirelinePressures"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains get Wireline Pressure Crosstab"
        End Get
    End Property
End Class
