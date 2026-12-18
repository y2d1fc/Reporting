Imports System.Data.SqlClient

Public Class Target
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
			                Seq
                            , Target_Name
			                , Angle 
			                , CASE WHEN GeometryTypeCode = 0 THEN 'Circle' ELSE 'Polygon' END as Angle  
			                , Tolerance
                            , Target_tvd
			                , Target_md
			                , CASE WHEN Type = 'V' THEN 'Vertical' ELSE 'Deviated' END as Type
			                , Easting
			                , Northing
			                , Intersect_Easting
			                , Intersect_Northing
			                , Seismic_Reference 
			                , lat_deg
			                , lat_min
			                , lat_sec
			                , long_deg
			                , long_min
			                , long_sec
			           FROM (Well_Targets_Table  
			                Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Well_Targets_Table.WTAuto = L.LLSourceId) 
			                Left Join (Select Distinct SourceId from Linked_Docs) D on Well_Targets_Table.WTAuto = D.SourceId 
		                WHERE HoleId = <%= SqlGUID(wellDefn.HoleId) %>
		                ORDER BY Seq  
                        
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetLookupKeyFull("Target_tvd", "Well_Targets_Table")
            SetReportFormat("Target_tvd", "0.0")

            SetLookupKeyFull("Target_md", "Well_Targets_Table")
            SetReportFormat("Target_md", "0.0")

            SetLookupKeyFull("Easting", "Well_Targets_Table")
            SetReportFormat("Easting", "0.0")

            SetLookupKeyFull("Northing", "Well_Targets_Table")
            SetReportFormat("Northing", "0.0")


            SetLookupKeyFull("Intersect_Easting", "Well_Targets_Table")
            SetReportFormat("Intersect_Easting", "0.0")

            SetLookupKeyFull("Intersect_Northing", "Well_Targets_Table")
            SetReportFormat("Intersect_Northing", "0.0")


            SetLookupKeyFull("Lat_Deg", "tblSidetrack")
            SetLookupKeyFull("Long_Deg", "tblSidetrack")


            Dim keyProp As BaseProperty = GetProperty("Seq")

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


                Next
                PropertyList.Add(New StringProperty("Latitude", "Latitude", Me, latPropList))
                PropertyList.Add(New StringProperty("Longitude", "Longitude", Me, longPropList))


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
            'Throw New Exception("database error", ex)
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Target"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "Target"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Targets_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Target data for a well"
        End Get
    End Property
End Class
