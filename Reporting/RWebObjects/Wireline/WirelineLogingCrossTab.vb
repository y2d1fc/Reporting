Imports System.Data.SqlClient

Public Class WirelineLogingCrossTab
    Inherits BaseClass

    Private Function CreateDataCrossTab(ByVal rep As DataRepository, Optional ByVal wellDefn As WellDefinition = Nothing, Optional ByVal holeId As String = Nothing, Optional ByVal suite As String = Nothing) As DataTable
        Dim sql As String = String.Empty
        Dim sqlColoumn As String = String.Empty
        Dim sqlRow As String = String.Empty
        Dim sqlLooping As String = String.Empty
        Dim sqlMaster As String = String.Empty

        If suite = Nothing Then
            sql = <temp>
                        SELECT
                            Wireline_Header_Table."WHAuto" AS 'FilterKey'
	                        , Wireline_Log_Codes."Log_Description"
                            , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" as Run
	                        , Sum(Round(Wireline_Ops_Table."Elapsed_Time"/3600, 2)) AS 'Time'
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                            AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
	                    GROUP BY
                            Wireline_Header_Table."WHAuto" 
	                        , Wireline_Log_Codes."Log_Description"  
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  
	                  </temp>.Value

            sqlColoumn = <temp>
                        SELECT                             
                         Wireline_Log_Codes."Log_Description"                                                      
                        FROM Wireline_Log_Codes
                        ORDER BY Wireline_Log_Codes."Log_Description" ASC 
                     </temp>.Value

            sqlRow = <temp>
                        Select DISTINCT
                            Wireline_Header_Table."WHAuto" AS 'FilterKey'	 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                            AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
                        ORDER BY 
                            Wireline_Header_Table."WHAuto" 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  ASC
                      </temp>.Value

            sqlLooping = <temp>
                            Select DISTINCT
                                Wireline_Header_Table."WHAuto" AS 'FilterKey'	 
                         FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
                             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
                             INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
                             INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
                             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
                             INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
                             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
                             INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
                             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
                             INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
                             INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
                            ORDER BY 
                                Wireline_Header_Table."WHAuto" 
                         </temp>.Value
        Else
            sql = <temp>
                        SELECT
                            Wireline_Header_Table."WHAuto" AS 'FilterKey'
	                        , Wireline_Log_Codes."Log_Description"
                            , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" as Run
	                        , Sum(Round(Wireline_Ops_Table."Elapsed_Time"/3600, 2)) AS 'Time'
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %> 
                            AND Wireline_Header_Table.WHAuto = <%= SqlGUID(suite) %>  
	                    GROUP BY
                            Wireline_Header_Table."WHAuto" 
	                        , Wireline_Log_Codes."Log_Description"  
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  
	                  </temp>.Value

            sqlColoumn = <temp>
                        SELECT                             
                         Wireline_Log_Codes."Log_Description"                                                      
                        FROM Wireline_Log_Codes
                        ORDER BY Wireline_Log_Codes."Log_Description" ASC 
                     </temp>.Value

            sqlRow = <temp>
                        Select DISTINCT
                            Wireline_Header_Table."WHAuto" AS 'FilterKey'	 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
                        FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                        INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                        INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                        INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                        INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                        INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                        INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                        INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                        INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                        INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                        INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                        WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %> 
                            AND Wireline_Header_Table.WHAuto = <%= SqlGUID(suite) %>  
                        ORDER BY 
                            Wireline_Header_Table."WHAuto" 
	                        , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  ASC
                      </temp>.Value

            sqlLooping = <temp>
                            Select DISTINCT
                                Wireline_Header_Table."WHAuto" AS 'FilterKey'	 
                         FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
                             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
                             INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
                             INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
                             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
                             INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
                             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
                             INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
                             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
                             INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
                             INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %> 
                                AND Wireline_Header_Table.WHAuto = <%= SqlGUID(suite) %>  
                            ORDER BY 
                                Wireline_Header_Table."WHAuto" 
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
            If suite = Nothing Then
                sqlMaster = <temp>
                        SELECT                             
	                        Wireline_Log_Codes."Log_Description"                                                      
                        FROM Wireline_Log_Codes 
                        WHERE NOT Wireline_Log_Codes."Log_Description" IN 
                        (
                            SELECT DISTINCT
	                            Wireline_Log_Codes."Log_Description"
                            FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                            INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                            INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                            INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                            INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                            INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                            INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                            INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                            INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                            INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                            INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
                                AND Wireline_Header_Table."WHAuto" = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
                        ) 
                        ORDER BY Wireline_Log_Codes."Log_Description" 
                        </temp>.Value
            Else
                sqlMaster = <temp>
                        SELECT                             
	                        Wireline_Log_Codes."Log_Description"                                                      
                        FROM Wireline_Log_Codes 
                        WHERE NOT Wireline_Log_Codes."Log_Description" IN 
                        (
                            SELECT DISTINCT
	                            Wireline_Log_Codes."Log_Description"
                            FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
	                            INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
	                            INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
	                            INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
	                            INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
	                            INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
	                            INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
	                            INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
	                            INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
	                            INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
	                            INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
                            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(holeId) %> 
                                AND Wireline_Header_Table."WHAuto" = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
                        ) 
                        ORDER BY Wireline_Log_Codes."Log_Description" 
                        </temp>.Value
            End If
            

            Dim dtMaster As New DataTable
            dtMaster = rep.GetDataTable(sqlMaster)

            Dim dr As DataRow
            For intJ As Integer = 0 To dtMaster.Rows.Count - 1
                dr = dtAsli.NewRow()

                dr("FilterKey") = dtLooping.Rows(intI)(0).ToString()
                dr("Log_Description") = dtMaster.Rows(intJ)(0).ToString()
                dr("Run") = String.Empty
                dr("Time") = 0

                dtAsli.Rows.Add(dr)
            Next
        Next



        Dim dtCrossTab As New DataTable
        If dtAsli.Rows.Count > 0 Then
            dtCrossTab = crossTab(dtAsli, dtColoumn, dtRow)
        End If

        Return dtCrossTab
    End Function

    Public Sub New(ByVal rep As DataRepository, ByRef dtCrossTab As DataTable, ByVal holeId As String, ByVal suite As String, Optional ByVal bFrom As Boolean = False)
        dtCrossTab = CreateDataCrossTab(rep, Nothing, holeId, suite)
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
            '                Wireline_Header_Table."WHAuto" AS 'FilterKey'
            '             , Wireline_Log_Codes."Log_Description"
            '                , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" as Run
            '             , Sum(Round(Wireline_Ops_Table."Elapsed_Time"/3600, 2)) AS 'Time'
            '            FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
            '             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
            '             INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
            '             INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
            '             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
            '             INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
            '             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '             INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
            '             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
            '             INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
            '             INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
            '            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
            '                AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
            '         GROUP BY
            '                Wireline_Header_Table."WHAuto" 
            '             , Wireline_Log_Codes."Log_Description"  
            '             , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  
            '       </temp>.Value

            'Dim sqlColoumn = <temp>
            '            SELECT                             
            '             Wireline_Log_Codes."Log_Description"                                                      
            '            FROM Wireline_Log_Codes
            '            ORDER BY Wireline_Log_Codes."Log_Description" ASC 
            '         </temp>.Value

            ''Dim sqlColoumn = <temp>
            ''            SELECT DISTINCT
            ''             Wireline_Log_Codes."Log_Description"
            ''            FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
            ''             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
            ''             INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
            ''             INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
            ''             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
            ''             INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
            ''             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            ''             INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
            ''             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
            ''             INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
            ''             INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
            ''            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
            ''                AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
            ''            ORDER BY 
            ''             Wireline_Log_Codes."Log_Description" ASC               
            ''          </temp>.Value

            'Dim sqlRow = <temp>
            '            Select DISTINCT
            '                Wireline_Header_Table."WHAuto" AS 'FilterKey'	 
            '             , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String" AS 'Run'
            '            FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
            '             INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
            '             INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
            '             INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
            '             INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
            '             INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
            '             INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '             INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
            '             INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
            '             INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
            '             INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
            '            WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
            '                AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
            '            ORDER BY 
            '                Wireline_Header_Table."WHAuto" 
            '             , Wireline_Run_Table."Run_Number" + ' - ' + Wireline_Run_Table."Tool_String"  ASC
            '          </temp>.Value



            ''Dim sqlLooping = <temp>
            ''            SELECT                             
            ''             Wireline_Log_Codes."Log_Description"                                                      
            ''            FROM Wireline_Log_Codes
            ''            ORDER BY Wireline_Log_Codes."Log_Description" ASC 
            ''         </temp>.Value

            'Dim sqlLooping = <temp>
            '                Select DISTINCT
            '                    Wireline_Header_Table."WHAuto" AS 'FilterKey'	 
            '             FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
            '                 INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
            '                 INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
            '                 INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
            '                 INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
            '                 INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
            '                 INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '                 INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
            '                 INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
            '                 INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
            '                 INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
            '                WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
            '                    AND <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> 
            '                ORDER BY 
            '                    Wireline_Header_Table."WHAuto" 
            '             </temp>.Value

            'Dim dtColoumn As New DataTable
            'dtColoumn = Me.Repository.GetDataTable(sqlColoumn)

            'Dim dtRow As New DataTable
            'dtRow = Me.Repository.GetDataTable(sqlRow)

            'Dim dtLooping As New DataTable
            'dtLooping = Me.Repository.GetDataTable(sqlLooping)

            'Dim dtAsli As New DataTable
            'dtAsli = Me.Repository.GetDataTable(sql)

            'For intI As Integer = 0 To dtLooping.Rows.Count - 1
            '    Dim sqlMaster = <temp>
            '            SELECT                             
            '             Wireline_Log_Codes."Log_Description"                                                      
            '            FROM Wireline_Log_Codes 
            '            WHERE NOT Wireline_Log_Codes."Log_Description" IN 
            '            (
            '                SELECT DISTINCT
            '                 Wireline_Log_Codes."Log_Description"
            '                FROM ((((((((( Wireline_Ops_Table Wireline_Ops_Table 
            '                 INNER JOIN  Wireline_Run_Table Wireline_Run_Table ON Wireline_Ops_Table."WRAuto" = Wireline_Run_Table."WRAuto") 
            '                 INNER JOIN  Wireline_Event_Codes Wireline_Event_Codes ON Wireline_Ops_Table."WEAuto" = Wireline_Event_Codes."WEAuto") 
            '                 INNER JOIN  Wireline_Log_Codes Wireline_Log_Codes ON Wireline_Event_Codes."LCAuto" = Wireline_Log_Codes."LCAuto") 
            '                 INNER JOIN  Wireline_Header_Table Wireline_Header_Table ON Wireline_Run_Table."WHAuto" = Wireline_Header_Table."WHAuto") 
            '                 INNER JOIN  tblSideTrack tblSideTrack ON Wireline_Header_Table."HoleID" = tblSideTrack."HoleID") 
            '                 INNER JOIN  LU_ContractorTypeLink LU_ContractorTypeLink ON Wireline_Header_Table."ContractorTypeLinkID" = LU_ContractorTypeLink."ContractorTypeLinkID") 
            '                 INNER JOIN  Well_Table Well_Table ON tblSideTrack."WellID" = Well_Table."Seq") 
            '                 INNER JOIN  LU_MasterContractors LU_MasterContractors ON LU_ContractorTypeLink."ContractorID" = LU_MasterContractors."ContractorID") 
            '                 INNER JOIN  LU_Geodetic_Datum LU_Geodetic_Datum ON Well_Table."Datum_ID" = LU_Geodetic_Datum."Datum_ID") 
            '                 INNER JOIN  LU_Geodetic_Ellipsoid LU_Geodetic_Ellipsoid ON Well_Table."Ellipsoid_ID" = LU_Geodetic_Ellipsoid."Ellipsoid_ID" 
            '                WHERE Wireline_Header_Table."HoleID" = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> 
            '                    AND Wireline_Header_Table."WHAuto" = <%= BaseClass.SqlGUID(dtLooping.Rows(intI)(0).ToString()) %>
            '            ) 
            '            ORDER BY Wireline_Log_Codes."Log_Description" 
            '            </temp>.Value

            '    Dim dtMaster As New DataTable
            '    dtMaster = Me.Repository.GetDataTable(sqlMaster)

            '    Dim dr As DataRow
            '    For intJ As Integer = 0 To dtMaster.Rows.Count - 1
            '        dr = dtAsli.NewRow()

            '        dr("FilterKey") = dtLooping.Rows(intI)(0).ToString()
            '        dr("Log_Description") = dtMaster.Rows(intJ)(0).ToString()
            '        dr("Run") = String.Empty
            '        dr("Time") = 0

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

        'For i As Integer = 0 To dtRow.Rows.Count - 1
        '    strCol0 = dtRow.Rows(i)(0).ToString
        '    strCol1 = dtRow.Rows(i)(1).ToString

        '    drCrossTab = dtCrossTab.NewRow
        '    drCrossTab("FilterKey") = strCol0
        '    drCrossTab("Class") = strCol1

        '    For j As Integer = 2 To dtCrossTab.Columns.Count - 2
        '        drCrossTab(dtCrossTab.Columns(j).ColumnName) = "0.00"
        '    Next

        '    drCrossTab("Total") = "0.00"
        '    dtCrossTab.Rows.Add(drCrossTab)
        'Next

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

        'Dim totalRow As Double
        'totalRow = 0
        'For l As Integer = 0 To dtCrossTab.Rows.Count - 1
        '    For m As Integer = 2 To dtCrossTab.Columns.Count - 2
        '        totalRow += System.Convert.ToDouble(dtCrossTab.Rows(l)(m).ToString)
        '    Next
        '    dtCrossTab.Rows(l)("Total") = System.Convert.ToDouble(totalRow.ToString("0.0"))
        '    totalRow = 0
        'Next

        Return dtCrossTab


    End Function

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Logging Crosstab"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineLoggingCrossTab"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return ""
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains get Wireline Logging Crosstab"
        End Get
    End Property
End Class
