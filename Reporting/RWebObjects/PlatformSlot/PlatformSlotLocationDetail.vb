Imports System.Data.SqlClient
Imports System.Reflection

Public Class PlatformSlotLocationDetail
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT
	                        P.Platform_ID As 'FilterKey'
                            , ISNULL(PR.Project_Name, '') AS Project_Name
	                        , P.Platform_Name
	                        , P.Platform_Code
	                        , P.Platform_Size
	                        , P.Block_No
	                        , PS.Slot_ID 
	                        , P.Water_Depth
	                        , P.Remarks   
	                        , PS.Slot_Number
	                        , PS.Slot_Name
	                        , PS.Slot_Type
	                        , PS.Offset_X
	                        , PS.Offset_Y
	                        , PS.UTM_Zone  
	                        , PS.Lat_Deg
	                        , PS.Lat_Min
	                        , PS.Lat_Sec
	                        , PS.Long_Deg
	                        , PS.Long_Min
	                        , PS.Long_Sec
	                        , PS.Northing
	                        , PS.Easting
                            , (Select Count(Slot_Number) from Platform_Slots z where <%= createSQLFilter("z.Platform_ID") %>) As 'TotalNoSlots'
                        FROM  Platforms P 
	                        INNER JOIN Platform_Slots PS on P.Platform_ID = PS.Platform_ID
                            LEFT JOIN Well_Projects PR on P.Project_ID = PR.Project_ID
                        WHERE <%= createSQLFilter("P.Platform_ID") %>
                        ORDER BY PS.Slot_Number ASC  
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetLookupKeyFull("Offset_X", "Platform_Slots")
            SetReportFormat("Offset_X", "0.0")
            SetLookupKeyFull("Offset_Y", "Platform_Slots")
            SetReportFormat("Offset_Y", "0.0")
            SetLookupKeyFull("Lat_Deg", "Platform_Slots")
            SetReportFormat("Lat_Deg", "0.0")
            SetLookupKeyFull("Lat_Min", "Platform_Slots")
            SetReportFormat("Lat_Min", "0.0")
            SetLookupKeyFull("Lat_Sec", "Platform_Slots")
            SetReportFormat("Lat_Sec", "0.0")
            SetLookupKeyFull("Long_Deg", "Platform_Slots")
            SetReportFormat("Long_Deg", "0.0")
            SetLookupKeyFull("Long_Min", "Platform_Slots")
            SetReportFormat("Long_Min", "0.0")
            SetLookupKeyFull("Long_Sec", "Platform_Slots")
            SetReportFormat("Long_Sec", "0.0")
            SetReportFormat("Northing", "0.0")
            SetReportFormat("Easting", "0.0")
            SetReportFormat("TotalNoSlots", "0.0")


            SetKeyOverride("Northing", "Platform_Slots" + "Northing")
            SetKeyOverride("Easting", "Platform_Slots" + "Easting")

            'Generate custom properties
            'Dim lat As String = String.Empty
            'Dim longitude As String = String.Empty
            'Dim easting As String = String.Empty
            'Dim northing As String = String.Empty
            'If dt.Rows.Count > 0 Then
            '    'latitude
            '    If Not IsDBNull(dt.Rows(0).Item(dt.Columns("Lat_Deg"))) Then
            '        lat = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(0).Item(dt.Columns("Lat_Deg"))))) + Chr(176)
            '        lat += " " + String.Format("{0:00}", dt.Rows(0).Item(dt.Columns("Lat_Min"))) + "'"
            '        lat += " " + String.Format("{0:00.000}", dt.Rows(0).Item(dt.Columns("Lat_Sec"))) + Chr(34)

            '        If CInt(dt.Rows(0).Item(dt.Columns("Lat_Deg"))) < 0 Then
            '            lat += " South"
            '        Else
            '            lat += " North"
            '        End If
            '    End If

            '    'longitude
            '    If Not IsDBNull(dt.Rows(0).Item(dt.Columns("Long_Deg"))) Then
            '        longitude = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(0).Item(dt.Columns("Long_Deg"))))) + Chr(176)
            '        longitude += " " + String.Format("{0:00}", dt.Rows(0).Item(dt.Columns("Long_Min"))) + "'"
            '        longitude += " " + String.Format("{0:00.000}", dt.Rows(0).Item(dt.Columns("Long_Sec"))) + Chr(34)

            '        If CInt(dt.Rows(0).Item(dt.Columns("Long_Deg"))) < 0 Then
            '            longitude += " West"
            '        Else
            '            longitude += " East"
            '        End If
            '    End If

            '    'easting
            '    Dim eastingValue = dt.Rows(0).Item(dt.Columns("Easting"))
            '    If Not IsDBNull(eastingValue) Then
            '        easting = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(eastingValue)), If(CDbl(eastingValue) < 0, "W", "E"))
            '    End If
            '    'northing
            '    Dim northingValue = dt.Rows(0).Item(dt.Columns("Northing"))
            '    If Not IsDBNull(northingValue) Then
            '        northing = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(northingValue)), If(CDbl(northingValue) < 0, "S", "N"))
            '    End If
            'End If
            'PropertyList.Add(New StringProperty("Latitude", "Latitude", Me, lat))
            'PropertyList.Add(New StringProperty("Longitude", "Longitude", Me, longitude))
            'PropertyList.Add(New StringProperty("UTM_Easting", "UTM Easting", Me, easting))
            'PropertyList.Add(New StringProperty("UTM_Northing", "UTM Northing", Me, northing))

            Dim keyProp As BaseProperty = GetProperty("Platform_Name")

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
                    If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Lat_Deg"))) Then
                        lat = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(i).Item(dt.Columns("Lat_Deg"))))) + Chr(176)
                        lat += " " + String.Format("{0:00}", dt.Rows(i).Item(dt.Columns("Lat_Min"))) + "'"
                        lat += " " + String.Format("{0:00.000}", dt.Rows(i).Item(dt.Columns("Lat_Sec"))) + Chr(34)

                        If CInt(dt.Rows(i).Item(dt.Columns("Lat_Deg"))) < 0 Then
                            lat += " South"
                        Else
                            lat += " North"
                        End If
                    End If
                    latPropList.Add(New BaseProperty.ValueObject(lat, False, keyProp.BaseValues(i).BaseKey))

                    'longitude
                    If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Long_Deg"))) Then
                        longitude = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(i).Item(dt.Columns("Long_Deg"))))) + Chr(176)
                        longitude += " " + String.Format("{0:00}", dt.Rows(i).Item(dt.Columns("Long_Min"))) + "'"
                        longitude += " " + String.Format("{0:00.000}", dt.Rows(i).Item(dt.Columns("Long_Sec"))) + Chr(34)

                        If CInt(dt.Rows(i).Item(dt.Columns("Long_Deg"))) < 0 Then
                            longitude += " West"
                        Else
                            longitude += " East"
                        End If
                    End If
                    longPropList.Add(New BaseProperty.ValueObject(longitude, False, keyProp.BaseValues(i).BaseKey))


                    'easting
                    Dim eastingValue = dt.Rows(i).Item(dt.Columns("Easting"))
                    If Not IsDBNull(eastingValue) Then
                        easting = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(eastingValue)), If(CDbl(eastingValue) < 0, "W", "E"))
                    End If
                    eastingPropList.Add(New BaseProperty.ValueObject(easting, False, keyProp.BaseValues(i).BaseKey))

                    'northing
                    Dim northingValue = dt.Rows(i).Item(dt.Columns("Northing"))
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
            Return "Platform/Slot Location Detail"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "PlatformSlotLocationDetail"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Platforms"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "PlatformSlot"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Platform or Slot for a well"
        End Get
    End Property
End Class
