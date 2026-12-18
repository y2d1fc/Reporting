Imports RWebDB
Imports System.Data.SqlTypes

Public Class LocationDetails

    Public Shared Sub Load()

        Dim id As String = "DF544716-35A2-4062-97DE-BAC31D115555"

        'just grab sql from legacy project
        Dim ssql As String
        ssql = "SELECT seq, Well,Contract_Operator,Location,Permit,Rig_Name,Water_Depth,Rig_RT_Above_Datum," & " Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, " & " UTM_Zone, Ellipsoid_ID, Cost_Code, "
        ssql = ssql & " DateOnContract,DateOffContract,Date_Finished,Date_on_Location,Spud_Date,Date_TD_Reached, "
        ssql = ssql & " Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS,Seismic_Reference,Permanent_Datum,Datum_ID,GL_Elevation,WEAuto,Geological_Summary,Drilling_Summary "
        ssql = ssql & String.Format(" FROM  Well_Table where seq = '{0}' ", id)

        'ssql = ssql & " FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) "
        ' & " WHERE Seq = " & SqlGuid(g_WellID)



        Dim dc = New RWebDataContext()

        Dim newDT = dc.ExecuteQuery(Of Well_Table)(ssql).ToDataTable



    End Sub

    'Public Shared Sub LoadView()

    '    Dim id As String = "DF544716-35A2-4062-97DE-BAC31D115555"

    '    'just grab sql from legacy project
    '    Dim ssql As String
    '    ssql = String.Format("select * from vLocationDetails WHERE Seq = '{0}' ", id)

    '    Dim dc = New RWebDataContext()
    '    Dim newDT = dc.ExecuteQuery(Of vLocationDetail)(ssql).ToDataTable



    'End Sub

    'Public Shared Function GetLocationsDetailsView(ByVal wellID As String) As DataTable

    '    'just grab sql from legacy project
    '    Dim sql As String
    '    sql = String.Format("select * from vLocationDetails WHERE Seq = '{0}' ", wellID)

    '    Dim dc = New RWebDataContext()
    '    Dim newDT = dc.ExecuteQuery(Of vLocationDetail)(sql).ToDataTable
    '    Return newDT
    'End Function

    Public Shared Function GetUserDetailsView(ByVal wellID As String) As DataTable

        'just grab sql from legacy project
        Dim sql As String
        sql = String.Format("select * from well_user_sec where well_id = '{0}' ", wellID)

        Dim dc = New RWebDataContext()

        Dim newDT = dc.ExecuteQuery(Of Well_User_Sec)(sql).ToDataTable
        Return newDT
    End Function




    Public Function GetWellDataTable() As DataTable
       
    End Function

    '    SELECT Well,Contract_Operator,Location,Permit,Class_Name AS 'Status',Rig_Name,Water_Depth,Rig_RT_Above_Datum,
    '            Lat_Deg, Lat_Min, Lat_Sec, Long_Deg, Long_Min, Long_Sec, Easting, Northing,Licence_Number,OffShore, 
    '            UTM_Zone, Ellipsoid_ID, Cost_Code, 
    '            DateOnContract,DateOffContract,Date_Finished,Date_on_Location,Spud_Date,Date_TD_Reached, 
    '            Planned_TD,Planned_TVDSS,Post_Drill_TD,Post_Drill_TVDSS,Seismic_Reference,Permanent_Datum,Datum_ID,GL_Elevation,WEAuto,Geological_Summary,Drilling_Summary 
    'FROM  (Well_Table LEFT OUTER JOIN LU_Well_Classification ON Well_Table.StatusID = LU_Well_Classification.WellClassID) 
    'WHERE Seq = 'DF544716-35A2-4062-97DE-BAC31D115555'
End Class
