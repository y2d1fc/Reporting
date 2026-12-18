Imports System.Data.SqlClient

Public Class BottomHoleLocation
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)
        Try
            Dim sql = <temp>
                        SELECT 
                            HoleID,
                            WellType,
                            Lat_Deg,
                            Lat_Min,
                            Lat_Sec,
                            Long_Deg,
                            Long_Min,
                            Long_Sec,
                            Northing,
                            Easting
                        FROM 
                            tblSidetrack 
                        WHERE 
                            tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                        ORDER BY 
                            ko_depth
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            'Generate custom properties
            Dim lat As String = String.Empty
            Dim longitude As String = String.Empty
            Dim easting As String = String.Empty
            Dim northing As String = String.Empty
            If dt.Rows.Count > 0 Then
                'latitude
                If Not IsDBNull(dt.Rows(0).Item(dt.Columns("Lat_Deg"))) Then
                    lat = String.Format("{0:000}", Math.Abs(CInt(BaseClass.CToInteger(dt.Rows(0).Item(dt.Columns("Lat_Deg")))))) + Chr(176)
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
                    longitude = String.Format("{0:000}", Math.Abs(CInt(BaseClass.CToInteger(dt.Rows(0).Item(dt.Columns("Long_Deg")))))) + Chr(176)
                    longitude += " " + String.Format("{0:00}", dt.Rows(0).Item(dt.Columns("Long_Min"))) + "'"
                    longitude += " " + String.Format("{0:00.000}", dt.Rows(0).Item(dt.Columns("Long_Sec"))) + Chr(34)

                    If CInt(BaseClass.CToInteger(dt.Rows(0).Item(dt.Columns("Lat_Deg")))) < 0 Then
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





            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "Lat Deg"
                        bp.DisplayName = "Bottom Hole Degrees Latitude"
                    Case "Lat Min"
                        bp.DisplayName = "Bottom Hole Minutes Latitude"
                    Case "Lat Sec"
                        bp.DisplayName = "Bottom Hole Seconds Latitude"

                    Case "Long Deg"
                        bp.DisplayName = "Bottom Hole Degrees Longitude"
                    Case "Long Min"
                        bp.DisplayName = "Bottom Hole Minutes Longitude"
                    Case "Long Sec"
                        bp.DisplayName = "Bottom Hole Seconds Longitude"
                    Case "Northing"
                        bp.DisplayName = "Bottom Hole Northing"
                    Case "Easting"
                        bp.DisplayName = "Bottom Hole Easting"
                    Case "Latitude"
                        bp.DisplayName = "Bottom Hole Latitude"
                    Case "Longitude"
                        bp.DisplayName = "Bottom Hole Longitude"
                    Case "UTM Easting"
                        bp.DisplayName = "Bottom Hole UTM Easting"
                    Case "UTM Northing"
                        bp.DisplayName = "Bottom Hole UTM Northing"


                End Select


                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Bottom Hole Location"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BottomHoleLocation"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "tblSidetrack"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the bottom hole location details for a well"
        End Get
    End Property
End Class
