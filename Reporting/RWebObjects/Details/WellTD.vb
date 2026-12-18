Imports System.Data.SqlClient
Imports PDSISCalc
Imports PDSIUOM
Imports RWebObjects.Conversion


Public Class WellTD
    Inherits BaseClass

    Const FormationId As Integer = 4858

    Dim ZPI As Double
    Dim SCALFAC As Single
    Dim EASTF As Double
    Dim SMA As Double
    Dim ESQR As Double
    Dim NORTHF As Double
    Dim D1 As Double
    Dim D2 As Double
    Dim L4 As Double
    Dim L5 As Double
    Dim A5 As Double
    Dim B5 As Double
    Dim C5 As Double
    Dim D5 As Double
    Dim E5 As Double
    Dim F5 As Double
    Dim M1 As Double
    Dim LAMBDA0 As Double
    Dim Z7 As Double
    Dim V0 As Double
    Dim N0 As Double
    Dim T0 As Double
    Dim EAST As Double
    Dim NORTH As Double
    Dim Z8 As Double
    Dim L9 As Double
    Dim u As Double
    Dim L7I As Double
    Dim L7 As Double
    Dim L As Double

    Public Sub DMS2Rad(deg As Integer, min As Integer, sec As Double, _
        degdec As Double, Rads As Double)


        ' ********************************************
        ' converts Degrees Minutes Seconds To Radians
        ' ********************************************

        Dim z As Double
        Dim Z1 As Double
        Dim Z2 As Double
        Dim Z3 As Double
        Dim ZPI As Double

        Try
            ZPI = 3.14159265358989

            z = sec
            Z1 = min
            Z2 = Math.Abs(deg)
            Z3 = (((z / 60) + Z1) / 60) + Z2  ' Z3 IS DECIMAL DEGREEES
            If deg < 0 Then Z3 = -Z3


            Rads = Z3 / (180.0# / ZPI)
            degdec = Z3
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try


    End Sub

    Private Sub CheckZone(zone As Integer)
        ' ********************************************
        ' *    MGRS NONSTANDARD ZONES SUBROUTINE     *
        ' ********************************************
        ' NORTHERN NONSTANDARD ZONES
        If D1 > 56 And D1 < 64 And D2 > 3 And D2 < 12 Then zone = 32
        If D1 > 72 And D2 > 0 And D2 < 9 Then zone = 31
        If D1 > 72 And D2 > 9 And D2 < 21 Then zone = 33
        If D1 > 72 And D2 > 21 And D2 < 33 Then zone = 35
        If D1 > 72 And D2 > 33 And D2 < 42 Then zone = 37

    End Sub

    Private Sub Dec2DMS(ddeg As Double, deg As Integer, min As Integer, sec As Double)
        Dim Coord$
        Dim L3 As Double

        Try
            Coord$ = Str$(ddeg)
            If InStr(Coord$, ".9999999") <> 0 Then ddeg = CInt(ddeg)
            ' THIS IMPROVES THE QUALITY OF THE ROUND FUNCTION AND PREVENTS
            ' FALSE READINGS

            deg = Convert.ToInt32(Math.Truncate(ddeg))
            L3 = (ddeg - deg) * 60
            min = Convert.ToInt32(Math.Truncate(L3))
            sec = (L3 - min) * 60
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

    Public Sub geo2utm(ByRef lat_deg As Integer, ByRef lat_min As Integer, ByRef lat_sec As Double, _
      ByRef long_deg As Integer, ByRef long_min As Integer, ByRef long_sec As Double, _
      Easting As Double, Northing As Double, zone As Integer, majorsemi_axis As Double, _
      minorsemi_axis As Double, conversion_type As Integer, Optional bSuppressError As Boolean = False)

        ' conversion_type:-    1 = geo to utm
        '                      2 = utm to geo

        Try
            ZPI = 3.14159265358989
            SCALFAC = 0.9996
            EASTF = 500000.0#

            ' calculate eccentricity from semiminor axis
            SMA = majorsemi_axis
            ESQR = (majorsemi_axis ^ 2 - minorsemi_axis ^ 2) / majorsemi_axis ^ 2

            ' adjustments for Airy spheroid:-
            If Math.Abs(SMA - 6377563.396) < 1 Then
                ESQR = 0.00667054
                EASTF = 400000.0#
                SCALFAC = 0.9996012717
                NORTHF = 100000.0#
            End If

            If conversion_type = 2 Then GoTo ConvertToUTM

            ' convert lats and longs to radians
            DMS2Rad(lat_deg, lat_min, lat_sec, D1, L4)
            DMS2Rad(long_deg, long_min, long_sec, D2, L5)

            ' set false northing
            If D1 < 0 Then
                NORTHF = 10000000.0#
            Else
                NORTHF = 0.0#
            End If


            ' **** MERIDIAN ARC ROUTINE ****
            A5 = 1 - 2 * ESQR / 8 - 12 * ESQR ^ 2 / 256 - 60 * ESQR ^ 3 / 3072 - 75 * ESQR ^ 4 / 16384 - 441 * ESQR ^ 5 / 65536.0#
            B5 = 3 * ESQR / 8 + 24 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072 + 105 * ESQR ^ 4 / 2048 + 2205 * ESQR ^ 5 / 65536.0#
            C5 = 15 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072 + 525 * ESQR ^ 4 / 4096 + 1575 * ESQR ^ 5 / 16384
            D5 = 35 * ESQR ^ 3 / 3072 + 175 * ESQR ^ 4 / 2048 + 11025 * ESQR ^ 5 / 131072.0#
            E5 = 315 * ESQR ^ 4 / 16384 + 2205 * ESQR ^ 5 / 65536.0#
            F5 = 693 * ESQR ^ 5 / 131072.0#
            M1 = SCALFAC * SMA * (A5 * L4 - B5 * Math.Sin(2 * L4) + C5 * Math.Sin(4 * L4) - D5 * Math.Sin(6 * L4) + E5 * Math.Sin(8 * L4) - F5 * Math.Sin(10 * L4))
            zone = CInt((D2 + 0.5) / 6 + 31)

            ' check nonstandard zone
            CheckZone(zone)

            LAMBDA0 = zone * 6 - 183
            Z7 = (D2 - LAMBDA0) / (180 / ZPI) * Math.Cos(L4)
            V0 = SCALFAC * SMA / Math.Sqrt(1 - ESQR * Math.Sin(L4) ^ 2)
            N0 = ESQR * Math.Cos(L4) ^ 2 / (1 - ESQR)
            T0 = Math.Tan(L4) ^ 2
            EAST = ((((2 * T0 - 58) * T0 + 14) * N0 + (T0 - 18) * T0 + 5) * (Z7 ^ 2 / 20) + N0 - T0 + 1)
            EAST = (EAST * (Z7 ^ 2 / 6) + 1) * V0 * Z7 + EASTF
            NORTH = ((T0 - 58) * T0 + 61) * (Z7 ^ 2 / 30) + (9 + 4 * N0) * N0 - T0 + 5
            NORTH = (NORTH * (Z7 ^ 2 / 12) + 1) * V0 * (Z7 ^ 2 / 2) * Math.Tan(L4) + M1 + NORTHF
            If Int(EAST + 0.01) = Int(EAST) + 1 Then EAST = EAST + 0.01
            If Int(NORTH + 0.01) = Int(NORTH) + 1 Then NORTH = NORTH + 0.01

            Easting = EAST
            Northing = NORTH

            GoTo exit_sub


ConvertToUTM:

            LAMBDA0 = (zone * 6) - 183
            Z8 = LAMBDA0 / (180 / ZPI)
            EAST = Easting
            NORTH = Northing
            If NORTH < 0 Then NORTH = -(NORTH + 10000000.0#)

4520:       'label
            L4 = NORTH / ((SCALFAC * SMA) * (1 - ESQR))
            A5 = 1 - 2 * ESQR / 8 - 12 * ESQR ^ 2 / 256 - 60 * ESQR ^ 3 / 3072
            B5 = 3 * ESQR / 8 + 24 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072
            C5 = 15 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072
            D5 = 35 * ESQR ^ 3 / 3072

4570:       'label
            M1 = SCALFAC * SMA * (A5 * L4 - B5 * Math.Sin(2 * L4) + C5 * Math.Sin(4 * L4) - D5 * Math.Sin(6 * L4))
            V0 = (SCALFAC * SMA) / Math.Sqrt(1 - ESQR * Math.Sin(L4) ^ 2)
            N0 = ESQR * (Math.Cos(L4)) ^ 2 / (1 - ESQR)
            L5 = (1 / V0) * (NORTH - M1) * (1 + N0)
            If Math.Abs(L5) < 10 ^ -10 Then GoTo 4640
            L4 = L4 + L5
            GoTo 4570

4640:       'label
            T0 = Math.Tan(L4) ^ 2
            L9 = L4
            u = (EAST - EASTF) / V0
            L4 = ((2 + T0) * 45 * T0 + 61) * (u ^ 2 / 30) + (4 * N0 - 1) * N0 + (3 * N0 - 1) * 3 * T0 - 5
            L4 = -((L4 * (u ^ 2 / 12) + 1) * (u ^ 2 / 2) * (1 + N0) * Math.Tan(L9)) + L9
            L7I = (4 * T0 + 3) * 2 * N0 + (6 * T0 + 7) * 4 * T0 + 5
            L7 = ((((L7I) * (u ^ 2 / 20) - N0 - 2 * T0 - 1) * (u ^ 2 / 6) + 1) * u * (1 / Math.Cos(L9))) + Z8
            L4 = L4 * (180 / ZPI)
            L7 = L7 * (180 / ZPI)
            D1 = L4
            D2 = L7
            L = L4
            CheckZone(zone)
            Dec2DMS(L, lat_deg, lat_min, lat_sec)

            L = L7
            Dec2DMS(L, long_deg, long_min, long_sec)
exit_sub:
            Exit Sub

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Function getActualDepthTD(ByVal wellDefn As WellDefinition) As DataTable
        Dim sql = <temp>
                        SELECT TOP 1 
                            Actual_Prognosis_MD as 'TD_MD', Actual_Prognosis_TVD as 'TD_TVD'
                        FROM Well_Formation_Tops_Table  
                        WHERE HoleId = <%= SqlGUID(wellDefn.HoleId) %> and  FormationID =  <%= FormationId %>  
                        ORDER BY Seq
                  </temp>.Value

        Dim dt = Me.Repository.GetDataTable(sql)

        Return dt
    End Function



    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim oSurveyPoint As New PDSISCalc.cSurveyPoint


            Dim dt = getActualDepthTD(wellDefn)
            GenerateDefaultProperties(dt)
            LoadData(dt)

            Dim actualDepth As BaseProperty = GetProperty("TD_MD")
            Dim eastingList As New List(Of BaseProperty.ValueObject)
            Dim northingList As New List(Of BaseProperty.ValueObject)
            Dim inclinationList As New List(Of BaseProperty.ValueObject)
            Dim azimutList As New List(Of BaseProperty.ValueObject)
            Dim latitudeList As New List(Of BaseProperty.ValueObject)
            Dim longitudeList As New List(Of BaseProperty.ValueObject)

            Dim latitude As String = String.Empty
            Dim longitute As String = String.Empty
            Dim easting As Double?
            Dim northing As Double?
            Dim fla1 As String = "N"
            Dim fla2 As String = "E"

            If dt.Rows.Count > 0 Then
                For Each vo As BaseProperty.ValueObject In actualDepth.BaseValues
                    If Not vo.BaseValue Is Nothing Then


                        oSurveyPoint = rep.Convertor.InterpolatePoint(CDbl(vo.BaseValue), wellDefn, rep)

                        If Not oSurveyPoint Is Nothing Then
                            inclinationList.Add(New BaseProperty.ValueObject(oSurveyPoint.Inclination, False, vo.BaseKey))
                            azimutList.Add(New BaseProperty.ValueObject(oSurveyPoint.Azimuth, False, vo.BaseKey))
                        Else
                            inclinationList.Add(New BaseProperty.ValueObject(0, False, vo.BaseKey))
                            azimutList.Add(New BaseProperty.ValueObject(0, False, vo.BaseKey))
                        End If


                        Dim sql = <temp>
                                    select 
	                                    Lat_Deg
                                        ,Lat_Min
                                        ,Lat_Sec
                                        ,Long_Deg
                                        ,Long_Min
                                        ,Long_Sec
                                        ,Northing
                                        ,Easting
                                    from tblSideTrack where HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                                  </temp>.Value


                        Dim dtDegree = Me.Repository.GetDataTable(sql)
                        If dtDegree.Rows.Count > 0 Then
                            If Not IsDBNull(dtDegree.Rows(0)("Lat_Deg")) Then
                                If CDbl(dtDegree.Rows(0)("Lat_Deg")) < 0 Then
                                    fla1 = "S"
                                End If
                                latitude = dtDegree.Rows(0)("Lat_Deg").ToString() + Chr(176) + " " + dtDegree.Rows(0)("Lat_Min").ToString() + "' " + dtDegree.Rows(0)("Lat_Sec").ToString() + " " + fla1
                            End If

                            If Not IsDBNull(dtDegree.Rows(0)("Long_Deg")) Then
                                If CDbl(dtDegree.Rows(0)("Long_Deg")) < 0 Then
                                    fla2 = "W"
                                End If
                                longitute = dtDegree.Rows(0)("Long_Deg").ToString() + Chr(176) + " " + dtDegree.Rows(0)("Long_Min").ToString() + "' " + dtDegree.Rows(0)("Long_Sec").ToString() + " " + fla2
                            End If

                            If Not IsDBNull(dtDegree.Rows(0)("Northing")) Then
                                northing = CDbl(dtDegree.Rows(0)("Northing"))
                            End If

                            If Not IsDBNull(dtDegree.Rows(0)("Easting")) Then
                                easting = CDbl(dtDegree.Rows(0)("Easting"))
                            End If


                            eastingList.Add(New BaseProperty.ValueObject(easting, False, vo.BaseKey))
                            northingList.Add(New BaseProperty.ValueObject(northing, False, vo.BaseKey))

                            latitudeList.Add(New BaseProperty.ValueObject(latitude, False, vo.BaseKey))
                            longitudeList.Add(New BaseProperty.ValueObject(longitute, False, vo.BaseKey))

                        End If
                    End If
                Next
            End If

            SetKeyOverride("TD_MD", "Dir_Survey_HdrTop_Depth_MD")
            SetKeyOverride("TD_TVD", "Dir_Survey_HdrTop_Depth_TVDRT")

            PropertyList.Add(New DoubleProperty("Easting", "Easting", Me, eastingList))
            SetKeyOverride("Easting", "Dir_Survey_StationUTM_X")
            SetReportFormat("Easting", "0.0")

            PropertyList.Add(New DoubleProperty("Northing", "Northing", Me, northingList))
            SetKeyOverride("Northing", "Dir_Survey_StationUTM_Y")
            SetReportFormat("Northing", "0.0")

            PropertyList.Add(New DoubleProperty("Inclination", "Inclination", Me, inclinationList))
            SetKeyOverride("Inclination", "Dir_Survey_StationInclination")
            SetReportFormat("Inclination", "0.00")

            PropertyList.Add(New DoubleProperty("Azimuth", "Azimuth", Me, azimutList))
            SetKeyOverride("Azimuth", "Dir_Survey_StationAzimuth")
            SetReportFormat("Azimuth", "0.00")

            PropertyList.Add(New StringProperty("Latitude", "Latitude", Me, latitudeList))
            PropertyList.Add(New StringProperty("Longitude", "Longitude", Me, longitudeList))


            'Dim sql = <temp>
            '            SELECT 
            '                A.Northing
            '                , A.Easting
            '                , A.Rig_RT_Above_datum
            '                , A.UTM_Zone
            '                , B.MajorSemi_Axis
            '                , B.MinorSemi_Axis 
            '            FROM Well_Table A 
            '             inner join LU_Geodetic_Ellipsoid  B on A.Ellipsoid_ID = B.Ellipsoid_ID 
            '            where A.Seq = <%= SqlGUID(wellDefn.WellId) %>
            '          </temp>.Value
            'Dim dt = Me.Repository.GetDataTable(sql)

            'geo2utm(LatDeg, LatMin, LatSec, LongDeg, LongMin, LongSec, Convert.ToDouble(dt.Rows(0).Item(dt.Columns("Easting"))), Convert.ToDouble(dt.Rows(0).Item(dt.Columns("Northing"))), Convert.ToInt32(dt.Rows(0).Item(dt.Columns("UTM_Zone"))), Convert.ToDouble(dt.Rows(0).Item(dt.Columns("MajorSemi_Axis"))), Convert.ToDouble(dt.Rows(0).Item(dt.Columns("MinorSemi_Axis"))), 2, True)




            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "TD_MD"
                        bp.DisplayName = "TD MD"
                    Case "TD_TVD"
                        bp.DisplayName = "TD TVD"
                    Case Else
                        bp.ParentName = InternalName
                End Select

                'bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "Survey_Data_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the well td"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "WellTD"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Well TD"
        End Get
    End Property
End Class
