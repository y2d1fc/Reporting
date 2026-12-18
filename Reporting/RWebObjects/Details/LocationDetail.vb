Imports System.Data.SqlClient
Imports System.Reflection

Public Class LocationDetail
    Inherits BaseClass
    Private ReadOnly TwentyFourHours As New TimeSpan(23, 59, 59)
    Private ReadOnly SixHours As New TimeSpan(5, 59, 59)

    Private Const formatDate As String = "yyyy-MM-dd hh:mm:ss"
    Private Const formatPembandingDate As String = "yyyy-MM-dd hh:mm"
    Private Const formatDateOnly As String = "yyyy-MM-dd"

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        '//ARS-20120225
        'add left outer join to Platforms table 
        'add Platform_Code and Platform_Name field
        Try
            Const tanda As String = "<"
            Dim dt As DataTable
            'Dim sql = <temp>
            '        SELECT 
            '            'GL Elevation' AS GL_Elevation_Label,
            '            'Water Depth' AS Water_Depth_Label, 
            '            LU_Well_Elevations.elevation_code AS 'ElevationCode', 
            '            CASE tblSideTrack.Sidetrack 
            '                WHEN 1 THEN Well_Table.Well + ' - ' + tblSideTrack.WellType
            '                ELSE Well_Table.Well
            '            END AS Well,
            '            LU_MasterContractors.ContractorName, 
            '            Contract_Operator,
            '            Location,
            '            Province,
            '            County,
            '            LU_Country.Country,
            '            Field AS 'Oil_Field', 
            '            Permit,
            '            Well_Projects.Project_Name,
            '            Well_Table.API,
            '            LU_Well_Classification.Class_Name AS 'Status',
            '            Rig_Name,
            '            Well_Table.Water_Depth,
            '            Permanent_Datum AS Datum_Elevation,
            '            Rig_RT_Above_Datum,
            '            Rig_KB_Above_Datum,
            '            Well_Table.Lat_Deg, 
            '            Well_Table.Lat_Min, 
            '            Well_Table.Lat_Sec, 
            '            Well_Table.Long_Deg, 
            '            Well_Table.Long_Min, 
            '            Well_Table.Long_Sec, 
            '            Well_Table.Easting, 
            '            Well_Table.Northing,
            '            Licence_Number,
            '            OffShore,  
            '            Well_Table.UTM_Zone, 
            '            Well_Table.Primary_Objective, 
            '            Well_Table.Secondary_Objective, 
            '            Ellipsoid AS 'Geodetic_Ellipsoid', 
            '            Cost_Code,
            '            ElevationType AS 'Permanent_Datum_', 
            '            DateOnContract,
            '            DateOffContract,
            '            Date_Finished AS 'Date_Rig_Released',
            '            Date_on_Location,
            '            Spud_Date,
            '            Date_TD_Reached, 
            '            Planned_TD,
            '            Planned_TVDSS,
            '            Post_Drill_TD,
            '            Post_Drill_TVDSS,
            '            Logger_TD,
            '            Logger_TVDSS,
            '            Seismic_Reference,
            '            Geodetic_Datum,
            '            GL_Elevation,
            '            Geological_Summary,
            '            Drilling_Summary, 
            '            Planned_TVDSS - Rig_RT_Above_Datum AS 'Planned_TVD_elevationCode',  
            '            Post_Drill_TVDSS - Rig_RT_Above_Datum AS 'Post_Drill_TVD_elevationCode', 
            '            Platforms.Platform_Code,
            '            Platforms.Platform_Name,
            '            Platform_Slots.Slot_Number,
            '            Platforms.Total_Slots,
            '            Primary_Slot,
            '            Offset_X,
            '            Offset_Y,
            '            Slot_Type, 
            '            Slot_Name,
            '            Case When Central_Meridian <%= tanda %> 0 then Convert(varchar(20), Central_Meridian) + ' W' Else Convert(varchar(20), Central_Meridian) + ' E' end as Central_Meridian,
            '            A.Class_Name AS Purpose,
            '            Well_Table.Basin,
            '            Well_Table.AFE_Amount,
            '            Well_Table.AFE_Amount/1000000 as 'AFE (Mill)',
            '            (SELECT SUM(Daily_Cost) FROM Morning_Report_Table SD  WHERE SD.HoleId=tblSidetrack.HoleID) AS TotalCost,
            '            (SELECT SUM(Daily_Cost) FROM Morning_Report_Table SD  WHERE SD.HoleId=tblSidetrack.HoleID)/1000000 AS 'TotalCost (Mill)'
            '        FROM 
            '            Well_Table
            '            INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID
            '            LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID 
            '            LEFT OUTER JOIN LU_Well_Classification A ON Well_Table.PurposeID = A.WellClassID AND A.Class_Type = 'P'
            '            LEFT OUTER JOIN LU_Geodetic_Datum ON LU_Geodetic_Datum.Datum_ID = Well_Table.Datum_ID
            '            LEFT OUTER JOIN LU_Geodetic_Ellipsoid ON LU_Geodetic_Ellipsoid.Ellipsoid_ID = Well_Table.Ellipsoid_ID 
            '            LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto 
            '            LEFT OUTER JOIN LU_ContractorTypeLink ON LU_ContractorTypeLink.ContractorTypeLinkID = Well_Table.ContractorTypeLinkID 
            '            LEFT OUTER JOIN LU_MasterContractors ON LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID 
            '            LEFT OUTER JOIN LU_Country on LU_Country.Country_ID = Well_Table.Country_ID 
            '            LEFT OUTER JOIN Platform_Slots on Platform_Slots.Slot_ID = Well_Table.Slot_ID 
            '            LEFT OUTER JOIN Platforms on Platforms.Platform_ID = Platform_Slots.Platform_ID
            '            LEFT OUTER JOIN Well_Projects ON Well_Table.Project_ID = Well_Projects.Project_ID
            '        WHERE 
            '            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
            '          </temp>.Value

            Dim batchDrilling As Boolean = GetBatchDrilling(rep, wellDefn.WellId)
            If Not batchDrilling Then
                Dim sql = <temp>
                    SELECT 
                        HoleId AS 'FilterKey', 
                        'GL Elevation' AS GL_Elevation_Label,
                        'Water Depth' AS Water_Depth_Label, 
                        LU_Well_Elevations.elevation_code AS 'ElevationCode', 
                        CASE tblSideTrack.Sidetrack 
                            WHEN 1 THEN Well_Table.Well + ' - ' + tblSideTrack.WellType
                            ELSE Well_Table.Well
                        END AS Well,
                        LU_MasterContractors.ContractorName, 
                        Contract_Operator,
                        Location,
                        Province,
                        County,
                        LU_Country.Country,
                        Field AS 'Oil_Field', 
                        Permit,
                        Well_Projects.Project_Name,
                        Well_Projects.GridName,
                        Well_Table.API,
                        LU_Well_Classification.Class_Name AS 'Status',
                        Rig_Name,
                        Well_Table.Water_Depth,
                        Permanent_Datum AS Datum_Elevation,
                        Rig_RT_Above_Datum,
                        Rig_KB_Above_Datum,
                        Well_Table.Lat_Deg, 
                        Well_Table.Lat_Min, 
                        Well_Table.Lat_Sec, 
                        Well_Table.Long_Deg, 
                        Well_Table.Long_Min, 
                        Well_Table.Long_Sec, 
                        Well_Table.Easting, 
                        Well_Table.Northing,
                        Licence_Number,
                        OffShore,  
                        Well_Table.UTM_Zone, 
                        Well_Table.Primary_Objective, 
                        Well_Table.Secondary_Objective, 
                        Ellipsoid AS 'Geodetic_Ellipsoid', 
                        Cost_Code,
                        ElevationType AS 'Permanent_Datum_', 
                        Planned_TD,
                        Planned_TVDSS,
                        Post_Drill_TD,
                        Post_Drill_TVDSS,
                        Logger_TD,
                        Logger_TVDSS,
                        Seismic_Reference,
                        Geodetic_Datum,
                        GL_Elevation,
                        Geological_Summary,
                        Drilling_Summary, 
                        Planned_TVDSS - Rig_RT_Above_Datum AS 'Planned_TVD_elevationCode',  
                        Post_Drill_TVDSS - Rig_RT_Above_Datum AS 'Post_Drill_TVD_elevationCode', 
                        Platforms.Platform_Code,
                        Platforms.Platform_Name,
                        Platform_Slots.Slot_Number,
                        Platforms.Total_Slots,
                        Primary_Slot,
                        Offset_X,
                        Offset_Y,
                        Slot_Type, 
                        Slot_Name,
                        Case When Central_Meridian <%= tanda %> 0 then Convert(varchar(20), Central_Meridian) + ' W' Else Convert(varchar(20), Central_Meridian) + ' E' end as Central_Meridian,
                        A.Class_Name AS Purpose,
                        Well_Table.Basin,
                        Well_Table.AFE_Amount,
                        Well_Table.AFE_Amount/1000000 as 'AFE (Mill)',
                        AA.Platform_Name as 'Project Platform',
                        (SELECT SUM(Daily_Cost) FROM Morning_Report_Table SD  WHERE SD.HoleId=tblSidetrack.HoleID) + (select isnull(PreDrilling_Cost,0) from Well_Table where Seq = <%= SqlGUID(wellDefn.WellId) %>) + (select isnull(PostDrilling_Cost,0) from Well_Table where Seq = <%= SqlGUID(wellDefn.WellId) %>) AS TotalCost,
                        ((SELECT SUM(Daily_Cost) FROM Morning_Report_Table SD  WHERE SD.HoleId=tblSidetrack.HoleID) +  + (select isnull(PreDrilling_Cost,0) from Well_Table where Seq = <%= SqlGUID(wellDefn.WellId) %>) + (select isnull(PostDrilling_Cost,0) from Well_Table where Seq = <%= SqlGUID(wellDefn.WellId) %>))/1000000 AS 'TotalCost (Mill)',
                        DateOnContract,
                        DateOffContract,
                        Date_Finished AS 'Date_Rig_Released',
                        Date_on_Location,
                        Date_TD_Reached as Date_off_Location,
                        Spud_Date,
                        Date_TD_Reached
                    FROM 
                        Well_Table
                        INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID
                        LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID 
                        LEFT OUTER JOIN LU_Well_Classification A ON Well_Table.PurposeID = A.WellClassID AND A.Class_Type = 'P'
                        LEFT OUTER JOIN LU_Geodetic_Datum ON LU_Geodetic_Datum.Datum_ID = Well_Table.Datum_ID
                        LEFT OUTER JOIN LU_Geodetic_Ellipsoid ON LU_Geodetic_Ellipsoid.Ellipsoid_ID = Well_Table.Ellipsoid_ID 
                        LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto 
                        LEFT OUTER JOIN LU_ContractorTypeLink ON LU_ContractorTypeLink.ContractorTypeLinkID = Well_Table.ContractorTypeLinkID 
                        LEFT OUTER JOIN LU_MasterContractors ON LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID 
                        LEFT OUTER JOIN LU_Country on LU_Country.Country_ID = Well_Table.Country_ID 
                        LEFT OUTER JOIN Platform_Slots on Platform_Slots.Slot_ID = Well_Table.Slot_ID 
                        LEFT OUTER JOIN Platforms on Platforms.Platform_ID = Platform_Slots.Platform_ID
                        LEFT OUTER JOIN Well_Projects ON Well_Table.Project_ID = Well_Projects.Project_ID
                        LEFT OUTER JOIN Platforms AA ON Well_Projects.Project_ID = AA.Project_ID
                    WHERE 
                        tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                          </temp>.Value

                dt = Me.Repository.GetDataTable(sql)

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)
            Else
                Dim sql = <temp>
                    SELECT
                        HoleId AS 'FilterKey',  
                        'GL Elevation' AS GL_Elevation_Label,
                        'Water Depth' AS Water_Depth_Label, 
                        LU_Well_Elevations.elevation_code AS 'ElevationCode', 
                        CASE tblSideTrack.Sidetrack 
                            WHEN 1 THEN Well_Table.Well + ' - ' + tblSideTrack.WellType
                            ELSE Well_Table.Well
                        END AS Well,
                        LU_MasterContractors.ContractorName, 
                        Contract_Operator,
                        Location,
                        Province,
                        County,
                        LU_Country.Country,
                        Field AS 'Oil_Field', 
                        Permit,
                        Well_Projects.Project_Name,
                        Well_Projects.GridName,
                        Well_Table.API,
                        LU_Well_Classification.Class_Name AS 'Status',
                        Rig_Name,
                        Well_Table.Water_Depth,
                        Permanent_Datum AS Datum_Elevation,
                        Rig_RT_Above_Datum,
                        Rig_KB_Above_Datum,
                        Well_Table.Lat_Deg, 
                        Well_Table.Lat_Min, 
                        Well_Table.Lat_Sec, 
                        Well_Table.Long_Deg, 
                        Well_Table.Long_Min, 
                        Well_Table.Long_Sec, 
                        Well_Table.Easting, 
                        Well_Table.Northing,
                        Licence_Number,
                        OffShore,  
                        Well_Table.UTM_Zone, 
                        Well_Table.Primary_Objective, 
                        Well_Table.Secondary_Objective, 
                        Ellipsoid AS 'Geodetic_Ellipsoid', 
                        Cost_Code,
                        ElevationType AS 'Permanent_Datum_', 
                        Planned_TD,
                        Planned_TVDSS,
                        Post_Drill_TD,
                        Post_Drill_TVDSS,
                        Logger_TD,
                        Logger_TVDSS,
                        Seismic_Reference,
                        Geodetic_Datum,
                        GL_Elevation,
                        Geological_Summary,
                        Drilling_Summary, 
                        Planned_TVDSS - Rig_RT_Above_Datum AS 'Planned_TVD_elevationCode',  
                        Post_Drill_TVDSS - Rig_RT_Above_Datum AS 'Post_Drill_TVD_elevationCode', 
                        Platforms.Platform_Code,
                        Platforms.Platform_Name,
                        Platform_Slots.Slot_Number,
                        Platforms.Total_Slots,
                        Primary_Slot,
                        Offset_X,
                        Offset_Y,
                        Slot_Type, 
                        Slot_Name,
                        Case When Central_Meridian <%= tanda %> 0 then Convert(varchar(20), Central_Meridian) + ' W' Else Convert(varchar(20), Central_Meridian) + ' E' end as Central_Meridian,
                        A.Class_Name AS Purpose,
                        Well_Table.Basin,
                        Well_Table.AFE_Amount,
                        Well_Table.AFE_Amount/1000000 as 'AFE (Mill)',
                        AA.Platform_Name as 'Project Platform'
                    FROM 
                        Well_Table
                        INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID
                        LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID 
                        LEFT OUTER JOIN LU_Well_Classification A ON Well_Table.PurposeID = A.WellClassID AND A.Class_Type = 'P'
                        LEFT OUTER JOIN LU_Geodetic_Datum ON LU_Geodetic_Datum.Datum_ID = Well_Table.Datum_ID
                        LEFT OUTER JOIN LU_Geodetic_Ellipsoid ON LU_Geodetic_Ellipsoid.Ellipsoid_ID = Well_Table.Ellipsoid_ID 
                        LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto 
                        LEFT OUTER JOIN LU_ContractorTypeLink ON LU_ContractorTypeLink.ContractorTypeLinkID = Well_Table.ContractorTypeLinkID 
                        LEFT OUTER JOIN LU_MasterContractors ON LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID 
                        LEFT OUTER JOIN LU_Country on LU_Country.Country_ID = Well_Table.Country_ID 
                        LEFT OUTER JOIN Platform_Slots on Platform_Slots.Slot_ID = Well_Table.Slot_ID 
                        LEFT OUTER JOIN Platforms on Platforms.Platform_ID = Platform_Slots.Platform_ID
                        LEFT OUTER JOIN Well_Projects ON Well_Table.Project_ID = Well_Projects.Project_ID
                        LEFT OUTER JOIN Platforms AA ON Well_Projects.Project_ID = AA.Project_ID
                    WHERE 
                        tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                          </temp>.Value

                dt = Me.Repository.GetDataTable(sql)

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)

                Dim wellName As BaseProperty = GetProperty("Well")
                Dim dateOnContractPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOffContractPropList As New List(Of BaseProperty.ValueObject)
                Dim dateRigReleasedPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOnLocationPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOffLocationPropList As New List(Of BaseProperty.ValueObject)
                Dim dateSpudPropList As New List(Of BaseProperty.ValueObject)
                Dim dateTDReachedPropList As New List(Of BaseProperty.ValueObject)

                Dim dblTotalCost As Double = 0
                Dim dblAverageCost As Double = 0
                Dim i As Integer = 0
                Dim totalCostPropList As New List(Of BaseProperty.ValueObject)
                Dim totalCostMillPropList As New List(Of BaseProperty.ValueObject)
                Dim dblTotalTime As Double = 0
                Dim dblTotalCummulativeTime As Double = 0
                Dim dblTotalCummulativeCost As Double = 0
                Dim dblTotalCummulativeCostMill As Double = 0

                Dim dblMinute As Double = 0
                Dim dblHours As Double = 0
                Dim dblDays As Double = 0
                Dim b6AM As Boolean

                Dim sStartDate As String = ""
                Dim sStartDateSectionForDays As String = ""
                Dim sEndDate As String = ""
                Dim sPembandingStartDate As String = ""
                Dim sPembangingEndDate As String = ""
                Dim dtEndDateTemp As String = ""

                For Each bv As BaseProperty.ValueObject In wellName.BaseValues
                    If Not bv.BaseValue Is Nothing Then

                        Dim sqlDrillingPhase = <temp>
                                select HoleID As 'FilterKey', Start_Section_Date, End_Section_Date, IsSpud, IsTdReached
                                    from Drilling_Phase c 
                                where c.HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                order by c.Phase, c.Start_Section_Date
                              </temp>.Value
                        Dim dtDrillingPhase = Me.Repository.GetDataTable(sqlDrillingPhase)

                        For intI As Integer = 0 To dtDrillingPhase.Rows.Count - 1
                            dblTotalTime = 0
                            If Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                                If Not IsDBNull(dtDrillingPhase.Rows(intI)("Start_Section_Date")) And Not IsDBNull(dtDrillingPhase.Rows(intI)("End_Section_Date")) Then
                                    sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
                                    sStartDateSectionForDays = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)
                                    sEndDate = Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatDate)
                                    sPembandingStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatPembandingDate)
                                    sPembangingEndDate = (Format(CDate(dtDrillingPhase.Rows(intI)("End_Section_Date")), formatPembandingDate))

                                    If dtEndDateTemp <> "" Then
                                        If CDate(dtEndDateTemp) = CDate(sPembandingStartDate) Then
                                            sStartDate = Format(DateAdd("d", 1, CDate(sStartDateSectionForDays)), formatDate)
                                        End If
                                    End If

                                    dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(dtDrillingPhase.Rows(intI)("End_Section_Date"))) 'dblDays

                                    dblTotalCummulativeTime += dblTotalTime

                                    Dim totalCostSql = <temp>
                                            select 
                                                sum(Daily_Cost) as Daily_Cost
                                            from Morning_Report_Table 
                                            where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                and Report_Date between '<%= Format(CDate(sStartDate), formatDateOnly) %>' and '<%= Format(CDate(sEndDate), formatDateOnly) %>' 
                                            </temp>.Value

                                    Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                                    If totalCost.Rows.Count > 0 Then
                                        If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                                            dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                                        End If
                                    End If

                                    dblTotalCummulativeCost += dblTotalCost
                                End If

                                dtEndDateTemp = sPembangingEndDate
                            Else
                                If intI = dtDrillingPhase.Rows.Count - 1 Then
                                    If IsDBNull(dtDrillingPhase.Rows(intI)("IsSpud")) And IsDBNull(dtDrillingPhase.Rows(intI)("IsTdReached")) Then
                                        sStartDate = Format(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), formatDate)

                                        b6AM = False
                                        Dim sql6AM = <temp>
                                                SELECT ReportPeriod FROM tblAdmin
                                             </temp>.Value
                                        Dim dt6AM = Me.Repository.GetDataTable(sql6AM)
                                        If dt6AM.Rows.Count > 0 Then
                                            If Not IsDBNull(dt6AM.Rows(0)("ReportPeriod")) Then
                                                If CInt(dt6AM.Rows(0)("ReportPeriod")) = 1 Then
                                                    b6AM = True
                                                End If
                                            End If
                                        End If

                                        Dim reportDateSql = <temp>
                                                        Select top 1 
                                                            Report_Date 
                                                        From Morning_Report_Table  
                                                        Where holeid = <%= SqlGUID(wellDefn.HoleId) %> 
                                                        Order By Report_Date Desc
                                                    </temp>.Value

                                        Dim reportDate = Me.Repository.GetDataTable(reportDateSql)

                                        If reportDate.Rows.Count > 0 Then
                                            If Not b6AM Then
                                                dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + TwentyFourHours) 'dblDays
                                            Else
                                                dblTotalTime = rep.GetDays(CDate(dtDrillingPhase.Rows(intI)("Start_Section_Date")), CDate(reportDate.Rows(0)("Report_Date")) + SixHours) 'dblDays
                                            End If
                                        Else
                                            dblTotalTime = 0
                                        End If

                                        dblTotalCummulativeTime += dblTotalTime

                                        Dim totalCostSql = <temp>
                                            select 
                                                sum(Daily_Cost) as Daily_Cost
                                            from Morning_Report_Table 
                                            where HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                and Report_Date between '<%= Format(CDate(sStartDate), formatDateOnly) %>' and '<%= Format(CDate(sEndDate), formatDateOnly) %>' 
                                            </temp>.Value

                                        Dim totalCost = Me.Repository.GetDataTable(totalCostSql)
                                        If totalCost.Rows.Count > 0 Then
                                            If Not IsDBNull(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost"))) Then
                                                dblTotalCost = CDbl(totalCost.Rows(0).Item(totalCost.Columns("Daily_Cost")))
                                            End If
                                        End If

                                        dblTotalCummulativeCost += dblTotalCost
                                    End If
                                End If
                            End If
                        Next

                        Dim sqlPre = <temp>
                        select 
	                        Seq As 'FilterKey', PreDrilling_Cost, PostDrilling_Cost 
                        from Well_Table where Seq = <%= SqlGUID(wellDefn.WellId) %> and IsBatchDrilling = 1 
                      </temp>.Value


                        Dim dtPre = Me.Repository.GetDataTable(sqlPre)
                        If dtPre.Rows.Count > 0 Then
                            If Not IsDBNull(dtPre.Rows(0).Item(dtPre.Columns("PreDrilling_Cost"))) Then
                                dblTotalCummulativeCost += CDbl(dtPre.Rows(0).Item(dtPre.Columns("PreDrilling_Cost")))
                            End If
                            If Not IsDBNull(dtPre.Rows(0).Item(dtPre.Columns("PostDrilling_Cost"))) Then
                                dblTotalCummulativeCost += CDbl(dtPre.Rows(0).Item(dtPre.Columns("PostDrilling_Cost")))
                            End If
                        End If
                        

                        totalCostPropList.Add(New BaseProperty.ValueObject(dblTotalCummulativeCost, False, bv.BaseKey))
                        dblTotalCummulativeCostMill = CDbl(dblTotalCummulativeCost / 1000000)

                        totalCostMillPropList.Add(New BaseProperty.ValueObject(dblTotalCummulativeCostMill, False, bv.BaseKey))



                        Dim sqlDateonContract = <temp>
                                                    select top 1 
                                                        Date_Time_On_Contract as DateOnContract 
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Contract is null Order By Phase DESC
                                                </temp>.Value
                        Dim dtDateonContract = Me.Repository.GetDataTable(sqlDateonContract)
                        If dtDateonContract.Rows.Count > 0 Then
                            dateOnContractPropList.Add(New BaseProperty.ValueObject(dtDateonContract.Rows(0)("DateOnContract"), False, bv.BaseKey))
                        Else
                            dateOnContractPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If

                        Dim sqlDateoffContract = <temp>
                                                    select top 1 
                                                        Date_Time_Off_Contract  as DateOffContract
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                                                </temp>.Value
                        Dim dtDateoffContract = Me.Repository.GetDataTable(sqlDateoffContract)
                        If dtDateoffContract.Rows.Count > 0 Then
                            dateOffContractPropList.Add(New BaseProperty.ValueObject(dtDateoffContract.Rows(0)("DateOffContract"), False, bv.BaseKey))
                        Else
                            dateOffContractPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If
                    End If

                    Dim sqlDateFinished = <temp>
                                                    select top 1 
                                                        Date_Time_Rig_Released  as Date_Finished
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Rig_Released is null Order By Phase DESC,  Date_Time_Rig_Released DESC
                                                </temp>.Value
                    Dim dtDateFinished = Me.Repository.GetDataTable(sqlDateFinished)
                    If dtDateFinished.Rows.Count > 0 Then
                        dateRigReleasedPropList.Add(New BaseProperty.ValueObject(dtDateFinished.Rows(0)("Date_Finished"), False, bv.BaseKey))
                    Else
                        dateRigReleasedPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                    End If

                    Dim sqlDateonLocation = <temp>
                                                select top 1 
                                                    Date_Time_On_Location  as Date_on_Location 
                                                from Drilling_Rig 
                                                where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Location is null Order By Phase DESC
                                            </temp>.Value
                    Dim dtDateonLocation = Me.Repository.GetDataTable(sqlDateonLocation)
                    If dtDateonLocation.Rows.Count > 0 Then
                        dateOnLocationPropList.Add(New BaseProperty.ValueObject(dtDateonLocation.Rows(0)("Date_on_Location"), False, bv.BaseKey))
                    Else
                        dateOnLocationPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                    End If

                    Dim sqlDateoffLocation = <temp>
                                                select top 1 
                                                    Date_Time_Off_Location as Date_off_Location 
                                                from Drilling_Rig 
                                                where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                                            </temp>.Value
                    Dim dtDateoffLocation = Me.Repository.GetDataTable(sqlDateoffLocation)
                    If dtDateoffLocation.Rows.Count > 0 Then
                        dateOffLocationPropList.Add(New BaseProperty.ValueObject(dtDateoffLocation.Rows(0)("Date_off_Location"), False, bv.BaseKey))
                    Else
                        dateOffLocationPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                    End If

                    Dim sqlDateSpudDate = <temp>
                                                select Top 1 
                                                    Start_Section_Date as 'Spud_Date' 
                                                from Drilling_Phase where HoleId = <%= SqlGUID(wellDefn.HoleId) %> And IsSpud = 1 
                                                Order By Start_Section_Date DESC
                                            </temp>.Value
                    Dim dtDateSpudDate = Me.Repository.GetDataTable(sqlDateSpudDate)
                    If dtDateSpudDate.Rows.Count > 0 Then
                        dateSpudPropList.Add(New BaseProperty.ValueObject(dtDateSpudDate.Rows(0)("Spud_Date"), False, bv.BaseKey))
                    Else
                        dateSpudPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                    End If

                    Dim sqlDateTDReachedDate = <temp>
                                            select Top 1 
                                                Start_Section_Date as 'Date_TD_Reached'
                                            from Drilling_Phase 
                                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> And IsTdReached = 1 
                                            Order By Start_Section_Date DESC
                                        </temp>.Value
                    Dim dtDateTDReachedDate = Me.Repository.GetDataTable(sqlDateTDReachedDate)
                    If dtDateTDReachedDate.Rows.Count > 0 Then
                        dateTDReachedPropList.Add(New BaseProperty.ValueObject(dtDateTDReachedDate.Rows(0)("Date_TD_Reached"), False, bv.BaseKey))
                    Else
                        dateTDReachedPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                    End If

                Next
                PropertyList.Add(New DoubleProperty("TotalCost", "TotalCost", Me, totalCostPropList))
                PropertyList.Add(New DoubleProperty("TotalCost (Mill)", "TotalCost (Mill)", Me, totalCostMillPropList))
                PropertyList.Add(New DateTimeProperty("DateOnContract", "DateOnContract", Me, dateOnContractPropList))
                PropertyList.Add(New DateTimeProperty("DateOffContract", "DateOffContract", Me, dateOffContractPropList))
                PropertyList.Add(New DateTimeProperty("Date_Rig_Released", "Date_Rig_Released", Me, dateRigReleasedPropList))
                PropertyList.Add(New DateTimeProperty("Date_on_Location", "Date_on_Location", Me, dateOnLocationPropList))
                PropertyList.Add(New DateTimeProperty("Date_off_Location", "Date_off_Location", Me, dateOffLocationPropList))
                PropertyList.Add(New DateTimeProperty("Spud_Date", "Spud_Date", Me, dateSpudPropList))
                PropertyList.Add(New DateTimeProperty("Date_TD_Reached", "Date_TD_Reached", Me, dateTDReachedPropList))

                'DateOnContract,
                '        DateOffContract,
                '        Date_Finished AS 'Date_Rig_Released',
                '        Date_on_Location,
                '        Well_Table.Date_off_Location,
                '        Spud_Date,
                '        Date_TD_Reached, 

                

            End If

            'Dim sql = <temp>
            '        SELECT 
            '            'GL Elevation' AS GL_Elevation_Label,
            '            'Water Depth' AS Water_Depth_Label, 
            '            LU_Well_Elevations.elevation_code AS 'ElevationCode', 
            '            CASE tblSideTrack.Sidetrack 
            '                WHEN 1 THEN Well_Table.Well + ' - ' + tblSideTrack.WellType
            '                ELSE Well_Table.Well
            '            END AS Well,
            '            LU_MasterContractors.ContractorName, 
            '            Contract_Operator,
            '            Location,
            '            Province,
            '            County,
            '            LU_Country.Country,
            '            Field AS 'Oil_Field', 
            '            Permit,
            '            Well_Projects.Project_Name,
            '            Well_Projects.GridName,
            '            Well_Table.API,
            '            LU_Well_Classification.Class_Name AS 'Status',
            '            Rig_Name,
            '            Well_Table.Water_Depth,
            '            Permanent_Datum AS Datum_Elevation,
            '            Rig_RT_Above_Datum,
            '            Rig_KB_Above_Datum,
            '            Well_Table.Lat_Deg, 
            '            Well_Table.Lat_Min, 
            '            Well_Table.Lat_Sec, 
            '            Well_Table.Long_Deg, 
            '            Well_Table.Long_Min, 
            '            Well_Table.Long_Sec, 
            '            Well_Table.Easting, 
            '            Well_Table.Northing,
            '            Licence_Number,
            '            OffShore,  
            '            Well_Table.UTM_Zone, 
            '            Well_Table.Primary_Objective, 
            '            Well_Table.Secondary_Objective, 
            '            Ellipsoid AS 'Geodetic_Ellipsoid', 
            '            Cost_Code,
            '            ElevationType AS 'Permanent_Datum_', 
            '            DateOnContract,
            '            DateOffContract,
            '            Date_Finished AS 'Date_Rig_Released',
            '            Date_on_Location,
            '            Well_Table.Date_off_Location,
            '            Spud_Date,
            '            Date_TD_Reached, 
            '            Planned_TD,
            '            Planned_TVDSS,
            '            Post_Drill_TD,
            '            Post_Drill_TVDSS,
            '            Logger_TD,
            '            Logger_TVDSS,
            '            Seismic_Reference,
            '            Geodetic_Datum,
            '            GL_Elevation,
            '            Geological_Summary,
            '            Drilling_Summary, 
            '            Planned_TVDSS - Rig_RT_Above_Datum AS 'Planned_TVD_elevationCode',  
            '            Post_Drill_TVDSS - Rig_RT_Above_Datum AS 'Post_Drill_TVD_elevationCode', 
            '            Platforms.Platform_Code,
            '            Platforms.Platform_Name,
            '            Platform_Slots.Slot_Number,
            '            Platforms.Total_Slots,
            '            Primary_Slot,
            '            Offset_X,
            '            Offset_Y,
            '            Slot_Type, 
            '            Slot_Name,
            '            Case When Central_Meridian <%= tanda %> 0 then Convert(varchar(20), Central_Meridian) + ' W' Else Convert(varchar(20), Central_Meridian) + ' E' end as Central_Meridian,
            '            A.Class_Name AS Purpose,
            '            Well_Table.Basin,
            '            Well_Table.AFE_Amount,
            '            Well_Table.AFE_Amount/1000000 as 'AFE (Mill)',
            '            (SELECT SUM(Daily_Cost) FROM Morning_Report_Table SD  WHERE SD.HoleId=tblSidetrack.HoleID) AS TotalCost,
            '            (SELECT SUM(Daily_Cost) FROM Morning_Report_Table SD  WHERE SD.HoleId=tblSidetrack.HoleID)/1000000 AS 'TotalCost (Mill)',
            '            AA.Platform_Name as 'Project Platform'
            '        FROM 
            '            Well_Table
            '            INNER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID
            '            LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID 
            '            LEFT OUTER JOIN LU_Well_Classification A ON Well_Table.PurposeID = A.WellClassID AND A.Class_Type = 'P'
            '            LEFT OUTER JOIN LU_Geodetic_Datum ON LU_Geodetic_Datum.Datum_ID = Well_Table.Datum_ID
            '            LEFT OUTER JOIN LU_Geodetic_Ellipsoid ON LU_Geodetic_Ellipsoid.Ellipsoid_ID = Well_Table.Ellipsoid_ID 
            '            LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto 
            '            LEFT OUTER JOIN LU_ContractorTypeLink ON LU_ContractorTypeLink.ContractorTypeLinkID = Well_Table.ContractorTypeLinkID 
            '            LEFT OUTER JOIN LU_MasterContractors ON LU_MasterContractors.ContractorID = LU_ContractorTypeLink.ContractorID 
            '            LEFT OUTER JOIN LU_Country on LU_Country.Country_ID = Well_Table.Country_ID 
            '            LEFT OUTER JOIN Platform_Slots on Platform_Slots.Slot_ID = Well_Table.Slot_ID 
            '            LEFT OUTER JOIN Platforms on Platforms.Platform_ID = Platform_Slots.Platform_ID
            '            LEFT OUTER JOIN Well_Projects ON Well_Table.Project_ID = Well_Projects.Project_ID
            '            LEFT OUTER JOIN Platforms AA ON Well_Projects.Project_ID = AA.Project_ID
            '        WHERE 
            '            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
            '          </temp>.Value

            'Dim dt = Me.Repository.GetDataTable(sql)

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            SetKeyOverride("Planned_TVD_elevationCode", BaseTableName + "Planned_TVDSS")
            SetReportFormat("Planned_TVD_elevationCode", "0")

            SetKeyOverride("Post_Drill_TVD_elevationCode", BaseTableName + "Planned_TVDSS")
            SetReportFormat("Post_Drill_TVD_elevationCode", "0")

            SetReportFormat("Logger_TVDSS", "0.0")
            SetKeyOverride("Logger_TVDSS", "tblSidetracktd_loggermd")
            SetReportFormat("Logger_TD", "0.0")
            SetKeyOverride("Logger_TD", "tblSidetracktd_loggermd")

            SetReportFormat("Rig_KB_above_Datum", "0.00")
            SetKeyOverride("Rig_KB_above_Datum", "Well_TableRig_KB_above_Datum")

            SetReportFormat("Datum_Elevation", "0.00")
            SetKeyOverride("Datum_Elevation", "Well_TablePermanent_Datum")


            SetLookupKeyFull("AFE_Amount", "Well_Table")
            SetReportFormat("AFE_Amount", "C")

            SetLookupKeyFull("AFE (Mill)", "Well_Table")
            SetReportFormat("AFE (Mill)", "C")

            SetLookupKeyFull("TotalCost", "Well_Table")
            SetReportFormat("TotalCost", "C")

            SetLookupKeyFull("TotalCost (Mill)", "Well_Table")
            SetReportFormat("TotalCost (Mill)", "C")

            Dim bap As BaseProperty = Me.GetProperty("elevationcode")
            If bap.BaseValues IsNot Nothing AndAlso bap.BaseValues.Any() Then
                Dim ecValue = bap.BaseValues(0).BaseValue
                If ecValue IsNot Nothing Then
                    Dim ec As String = ecValue.ToString()
                    SetColumnHeader("Planned_TVD_elevationCode", "Planned TVD" & ec)
                    SetColumnHeader("Post_Drill_TVD_elevationCode", "Post Drill TVD" & ec)
                End If
            End If



            'Generate custom properties
            Dim lat As String = String.Empty
            Dim longitude As String = String.Empty
            Dim easting As String = String.Empty
            Dim northing As String = String.Empty
            If dt.Rows.Count > 0 Then
                'latitude
                If Not IsDBNull(dt.Rows(0).Item(dt.Columns("Lat_Deg"))) Then
                    lat = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(0).Item(dt.Columns("Lat_Deg"))))) + Chr(176)
                    lat += " " + String.Format("{0:00}", dt.Rows(0).Item(dt.Columns("Lat_Min"))) + "'"
                    lat += " " + String.Format("{0:00.000}", dt.Rows(0).Item(dt.Columns("Lat_Sec"))) + Chr(34)

                    If CInt(dt.Rows(0).Item(dt.Columns("Lat_Deg"))) < 0 Then
                        lat += " South"
                    Else
                        lat += " North"
                    End If
                End If

                'longitude
                If Not IsDBNull(dt.Rows(0).Item(dt.Columns("Long_Deg"))) Then
                    longitude = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(0).Item(dt.Columns("Long_Deg"))))) + Chr(176)
                    longitude += " " + String.Format("{0:00}", dt.Rows(0).Item(dt.Columns("Long_Min"))) + "'"
                    longitude += " " + String.Format("{0:00.000}", dt.Rows(0).Item(dt.Columns("Long_Sec"))) + Chr(34)

                    If CInt(dt.Rows(0).Item(dt.Columns("Long_Deg"))) < 0 Then
                        longitude += " West"
                    Else
                        longitude += " East"
                    End If
                End If

                'easting
                Dim eastingValue = dt.Rows(0).Item(dt.Columns("Easting"))
                If Not IsDBNull(eastingValue) Then
                    easting = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(eastingValue)), If(CDbl(eastingValue) < 0, "W", "E"))
                End If
                'northing
                Dim northingValue = dt.Rows(0).Item(dt.Columns("Northing"))
                If Not IsDBNull(northingValue) Then
                    northing = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(northingValue)), If(CDbl(northingValue) < 0, "S", "N"))
                End If
            End If
            PropertyList.Add(New StringProperty("Latitude", "Latitude", Me, lat))
            PropertyList.Add(New StringProperty("Longitude", "Longitude", Me, longitude))
            PropertyList.Add(New StringProperty("UTM_Easting", "UTM Easting", Me, easting))
            PropertyList.Add(New StringProperty("UTM_Northing", "UTM Northing", Me, northing))

            ''Perhitungan Cost
            'Dim well As BaseProperty = GetProperty("Well")
            'Dim totalCostPropList As New List(Of BaseProperty.ValueObject)
            'For Each bv As BaseProperty.ValueObject In well.BaseValues
            '    If Not bv.BaseValue Is Nothing Then

            '    End If
            'Next



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Well"
                        bp.DisplayName = "Well Name"
                    Case "ContractorName"
                        bp.DisplayName = "Drilling Contractor"
                    Case "Lat Deg"
                        bp.DisplayName = "Degrees Latitude"
                    Case "Lat Min"
                        bp.DisplayName = "Minutes Latitude"
                    Case "Lat Sec"
                        bp.DisplayName = "Seconds Latitude"
                    Case "Long Deg"
                        bp.DisplayName = "Degrees Longitude"
                    Case "Long Min"
                        bp.DisplayName = "Minutes Longitude"
                    Case "Long Sec"
                        bp.DisplayName = "Seconds Longitude"
                    Case "Date on Location"
                        bp.DisplayName = "Date Rig on Location"
                    Case "slot name"
                        bp.DisplayName = "Slot Name"
                End Select


                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Location Detail"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LocationDetail"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the location details for a well"
        End Get
    End Property


End Class
