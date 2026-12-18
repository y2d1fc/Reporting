Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class RotarySwcHeader
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
                            R.WRAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite,
                            R.Run_number,
                            R.Run_Date,
                            R.Tool_String, 
                            Wireline_Header_Table.Depth_Ref, 
                            Wireline_Header_Table.Date_Start AS 'Date_1stLog',
                            Wireline_Header_Table.Date_End AS 'Date_LastLog',
                            Wireline_Header_Table.Engineers,
                            Wireline_Header_Table.Witnesses,
                            Wireline_Header_Table.Bit_Size,
                            Wireline_Header_Table.Drillers_Depth,
                            Wireline_Header_Table.Loggers_Depth,
                            Wireline_Header_Table.Survey_Type, 
                            Wireline_Header_Table.Surface_Temp,
                            Wireline_Header_Table.Sea_Bed_Temp,
                            Wireline_Header_Table.Max_BHT_Temp, 
                            Wireline_Header_Table.Max_Deviation, 
                            Wireline_Header_Table.Deviation_Depth,
                            Wireline_Header_Table.Hole_Problems,
                            Wireline_Header_Table.Loggers_Shoe_Depth,
                            Well_Table.Well, 
                            Well_Table.Contract_Operator,
                            Well_Table.Licence_Number, 
                            Well_Table.Easting, 
                            Well_Table.Northing,
                            Well_Table.UTM_Zone, 
                            Well_Table.Rig_RT_above_Datum, 
                            Well_Table.GL_Elevation, 
                            Well_Table.Water_Depth,
                            Well_Table.Rig_Name, 
                            Well_Table.Lat_Deg, 
                            Well_Table.Lat_Min,
                            Well_Table.Lat_Sec, 
                            Well_Table.Long_Deg, 
                            Well_Table.Long_Min, 
                            Well_Table.Long_Sec,
                            LU_MasterContractors.ContractorName, 
                            Ellipsoid AS 'Geodetic_Ellipsoid', 
                            Cost_Code, 
                            ElevationType AS 'Permanent_Datum_',
                            tblSidetrack.WellType,
                            Geodetic_Datum,
                            permit,
                            Wireline_Header_Table.Comments
                        FROM 
                            Wireline_Header_Table
                            INNER JOIN Wireline_Run_Table AS R ON Wireline_Header_Table.WHAuto = R.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN LU_ContractorTypeLink ON Wireline_Header_Table.ContractorTypeLinkID = LU_ContractorTypeLink.ContractorTypeLinkID
                            INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq 
                            INNER JOIN LU_MasterContractors ON LU_ContractorTypeLink.ContractorID = LU_MasterContractors.ContractorID
                            LEFT OUTER JOIN LU_Geodetic_Datum ON LU_Geodetic_Datum.Datum_ID = Well_Table.Datum_ID 
                            LEFT OUTER JOIN LU_Geodetic_Ellipsoid ON LU_Geodetic_Ellipsoid.Ellipsoid_ID = Well_Table.Ellipsoid_ID 
                            LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto        
                        WHERE
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND
                            <%= createSQLFilter("R.WRAuto") %> AND
                            R.WRAuto IN (Select Distinct BB.WRAuto From tblMcores BB Where BB.WRAuto  IN <%= createSQLFilter("", True) %>)                         
                        ORDER BY 
                            Wireline_Header_Table.Dates, 
                            Wireline_Header_Table.Suite
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetLookupKeyFull("Rig_RT_above_Datum", "Well_Table")
            SetReportFormat("Rig_RT_above_Datum", "0.0")

            SetReportFormat("Date_Start", "dd-MMM-yyyy")
            SetReportFormat("Date_End", "dd-MMM-yyyy")

            SetLookupKeyFull("GL_Elevation", "Well_Table")
            SetReportFormat("GL_Elevation", "0.0")
            SetLookupKeyFull("Water_Depth", "Well_Table")
            SetReportFormat("Water_Depth", "0.0")

            SetReportFormat("Bit_Size", "0.0")
            SetReportFormat("Loggers_Depth", "0.0")
            SetReportFormat("Drillers_Depth", "0.0")
            SetReportFormat("Sea_Bed_Temp", "0.0")

            SetReportFormat("Surface_Temp", "0.0")
            SetReportFormat("Sea_Bed_Temp", "0.0")
            SetReportFormat("Max_BHT_Temp", "0.0")
            SetReportFormat("Max_Deviation", "0.0")
            SetReportFormat("Deviation_Depth", "0.0")

            ''Custom properties


            Dim keyProp As BaseProperty = GetProperty("Suite")

            Dim lat As String = String.Empty
            Dim longitude As String = String.Empty
            Dim easting As String = String.Empty
            Dim northing As String = String.Empty

            Dim latPropList As New List(Of BaseProperty.ValueObject)
            Dim longPropList As New List(Of BaseProperty.ValueObject)
            Dim eastingPropList As New List(Of BaseProperty.ValueObject)
            Dim northingPropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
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
                    latPropList.Add(New BaseProperty.ValueObject(lat, False, keyProp.BaseValues(i).BaseKey))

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
                    longPropList.Add(New BaseProperty.ValueObject(longitude, False, keyProp.BaseValues(i).BaseKey))


                    'easting
                    Dim eastingValue = dt.Rows(0).Item(dt.Columns("Easting"))
                    If Not IsDBNull(eastingValue) Then
                        easting = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(eastingValue)), If(CDbl(eastingValue) < 0, "W", "E"))
                    End If
                    eastingPropList.Add(New BaseProperty.ValueObject(easting, False, keyProp.BaseValues(i).BaseKey))

                    'northing
                    Dim northingValue = dt.Rows(0).Item(dt.Columns("Northing"))
                    If Not IsDBNull(northingValue) Then
                        northing = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(northingValue)), If(CDbl(northingValue) < 0, "S", "N"))
                    End If
                    northingPropList.Add(New BaseProperty.ValueObject(northing, False, keyProp.BaseValues(i).BaseKey))

                Next
                PropertyList.Add(New StringProperty("Latitude", "Latitude", Me, latPropList))
                PropertyList.Add(New StringProperty("Longitude", "Longitude", Me, longPropList))
                PropertyList.Add(New StringProperty("UTM_Easting", "UTM_Easting", Me, eastingPropList))
                PropertyList.Add(New StringProperty("UTM_Northing", "UTM_Northing", Me, northingPropList))


            End If



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "ContractorName"
                        bp.DisplayName = "Contractor Name"
                    Case "WellType"
                        bp.DisplayName = "Well Type"

                    Case "permit"
                        bp.DisplayName = "Permit"

                    Case "UTM_Easting"
                        bp.DisplayName = "UTM Easting"

                    Case "UTM_Northing"
                        bp.DisplayName = "UTM Northing"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Rotary SWC Header"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "RotarySWCHeader"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Rotary SWC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Rotary SWC Header for a well"
        End Get
    End Property
End Class
