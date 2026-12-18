Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SurveySummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim rt As Double = wellDefn.RigRtAboveDatum

            Dim sql = <temp>
                        SELECT 
                            Dir_Survey_Hdr.Dir_Survey_ID ,Dir_Survey_Hdr.Well_ID ,Dir_Survey_Hdr.Hole_ID, Dir_Survey_Hdr.Survey_Name, Dir_Survey_Hdr.Definitive_Survey, Dir_Survey_Hdr.North_Ref_ID, Dir_Survey_Hdr.Survey_Date, Dir_Survey_Hdr.DLS_Method, Dir_Survey_Hdr.Service_Company_ID, Dir_Survey_Hdr.Single_Shot	
                            ,Dir_Survey_Hdr.Top_Depth_MD, Dir_Survey_Hdr.Base_Depth_MD, Dir_Survey_Hdr.Top_Depth_TVDRT, Dir_Survey_Hdr.Base_Depth_TVDRT, Dir_Survey_Hdr.CL_For_DogLeg, Dir_Survey_Hdr.Survey_Calculation_Method, Dir_Survey_Hdr.Survey_Type_ID, Dir_Survey_Hdr.Survey_Conf_Fact_ID, Dir_Survey_Hdr.Magnetic_Decl	
                            ,Dir_Survey_Hdr.Vert_Sect_Plane, Dir_Survey_Hdr.Tie_Point_MD, Dir_Survey_Hdr.Tie_Point_TVD, Dir_Survey_Hdr.Tie_Point_X_Offset, Dir_Survey_Hdr.Tie_Point_Y_Offset, Dir_Survey_Hdr.Tie_Point_Incl, Dir_Survey_Hdr.Tie_Point_Azim, Dir_Survey_Hdr.Remarks, Dir_Survey_Hdr.Created_By_ID, Dir_Survey_Hdr.Modified_By_ID	
                            ,Dir_Survey_Hdr.Date_Created, Dir_Survey_Hdr.Date_Modified, Dir_Survey_Hdr.Job_No	
                            ,Dir_Survey_Station.*,
                            TVDSS - <%= rt.ToString() %> AS 'TVD_elevationCode' 
                        FROM 
                            dbo.Dir_Survey_Hdr 
                            INNER JOIN Dir_Survey_Station ON Dir_Survey_Station.Dir_Survey_ID = Dir_Survey_Hdr.Dir_Survey_ID
                        WHERE 
                            well_id = <%= SqlGUID(wellDefn.WellId) %> AND 
                            hole_id = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            definitive_survey = 1
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            '//ARS-20120225
            'Generate custom properties
            Dim lat As String = String.Empty
            Dim longitude As String = String.Empty
            Dim easting As String = String.Empty
            Dim northing As String = String.Empty

            Dim bpLatitude As New List(Of BaseProperty.ValueObject)
            Dim bpLongitude As New List(Of BaseProperty.ValueObject)
            Dim bpEasting As New List(Of BaseProperty.ValueObject)
            Dim bpNorthing As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    'latitude
                    If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Lat_Deg"))) Then
                        lat = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(i).Item(dt.Columns("Lat_Deg"))))) + Chr(176)
                        lat += " " + String.Format("{0:00}", dt.Rows(0).Item(dt.Columns("Lat_Min"))) + "'"
                        lat += " " + String.Format("{0:00.000}", dt.Rows(i).Item(dt.Columns("Lat_Sec"))) + Chr(34)

                        If CInt(dt.Rows(i).Item(dt.Columns("Lat_Deg"))) < 0 Then
                            lat += " S" '" South"
                        Else
                            lat += " N" '" North"
                        End If

                        bpLatitude.Add(New BaseProperty.ValueObject(lat, False))
                    Else
                        bpLatitude.Add(New BaseProperty.ValueObject(lat, True))
                    End If

                    'longitude
                    If Not IsDBNull(dt.Rows(i).Item(dt.Columns("Long_Deg"))) Then
                        longitude = String.Format("{0:000}", Math.Abs(CInt(dt.Rows(i).Item(dt.Columns("Long_Deg"))))) + Chr(176)
                        longitude += " " + String.Format("{0:00}", dt.Rows(i).Item(dt.Columns("Long_Min"))) + "'"
                        longitude += " " + String.Format("{0:00.000}", dt.Rows(i).Item(dt.Columns("Long_Sec"))) + Chr(34)

                        If CInt(dt.Rows(i).Item(dt.Columns("Long_Deg"))) < 0 Then
                            longitude += " W" '" West"
                        Else
                            longitude += " E" '" East"
                        End If

                        bpLongitude.Add(New BaseProperty.ValueObject(longitude, False))
                    Else
                        bpLongitude.Add(New BaseProperty.ValueObject(longitude, True))
                    End If

                    ''easting
                    'Dim eastingValue = dt.Rows(i).Item(dt.Columns("UTM_X"))   '"Easting"
                    'If Not IsDBNull(eastingValue) Then
                    '    easting = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(eastingValue)), If(CDbl(eastingValue) < 0, "W", "E"))

                    '    bpEasting.Add(New BaseProperty.ValueObject(easting, False))
                    'Else
                    '    bpEasting.Add(New BaseProperty.ValueObject(easting, True))
                    'End If

                    ''northing
                    'Dim northingValue = dt.Rows(i).Item(dt.Columns("UTM_Y"))     '"Northing"
                    'If Not IsDBNull(northingValue) Then
                    '    northing = String.Format("{0:###,##0.000}m {1}", Math.Abs(CDbl(northingValue)), If(CDbl(northingValue) < 0, "S", "N"))
                    '    bpNorthing.Add(New BaseProperty.ValueObject(northing, False))
                    'Else
                    '    bpNorthing.Add(New BaseProperty.ValueObject(northing, True))
                    'End If


                Next
            End If

            PropertyList.Add(New StringProperty("Latitude", "Latitude", Me, bpLatitude))
            PropertyList.Add(New StringProperty("Longitude", "Longitude", Me, bpLongitude))
            'PropertyList.Add(New StringProperty("UTM_Easting", "Easting", Me, bpEasting))
            'PropertyList.Add(New StringProperty("UTM_Northing", "Northing", Me, bpNorthing))
            '//end of 20120225

            SetReportFormat("TVD_elevationCode", "0.0")
            SetColumnHeader("TVD_elevationCode", "TVD" & wellDefn.ElevationCode)
            SetKeyOverride("TVD_elevationCode", "Dir_Survey_Station" + "TVDSS")

            SetKeyOverride("Top_Depth_MD", "Dir_Survey_Hdr" + "Top_Depth_MD")
            SetKeyOverride("Base_Depth_MD", "Dir_Survey_Hdr" + "Base_Depth_MD")
            SetKeyOverride("Top_Depth_TVDRT", "Dir_Survey_Hdr" + "Top_Depth_TVDRT")
            SetKeyOverride("Base_Depth_TVDRT", "Dir_Survey_Hdr" + "Base_Depth_TVDRT")
            SetKeyOverride("CL_For_DogLeg", "Dir_Survey_Hdr" + "CL_For_DogLeg")
            SetKeyOverride("Magnetic_Decl", "Dir_Survey_Hdr" + "Magnetic_Decl")

            SetKeyOverride("Vert_Sect_Plane", "Dir_Survey_Hdr" + "Vert_Sect_Plane")
            SetKeyOverride("Tie_Point_MD", "Dir_Survey_Hdr" + "Tie_Point_MD")
            SetKeyOverride("Tie_Point_TVD", "Dir_Survey_Hdr" + "Tie_Point_TVD")
            SetKeyOverride("Tie_Point_X_Offset", "Dir_Survey_Hdr" + "Tie_Point_X_Offset")
            SetKeyOverride("Tie_Point_Y_Offset", "Dir_Survey_Hdr" + "Tie_Point_Y_Offset")
            SetKeyOverride("Tie_Point_Incl", "Dir_Survey_Hdr" + "Tie_Point_Incl")

            SetKeyOverride("Tie_Point_Azim", "Dir_Survey_Hdr" + "Tie_Point_Azim")

 

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Survey Depth"
                        bp.DisplayName = "MD"
                    Case "Local X"
                        bp.DisplayName = "+N/S-"
                    Case "Local Y"
                        bp.DisplayName = "+E/W-"
                    Case "UTM X"
                        bp.DisplayName = "Easting"  '"Northing"
                    Case "UTM Y"
                        bp.DisplayName = "Northing" '"Easting"
                    Case "DLS"
                        bp.DisplayName = "Dogleg"
                    Case "Vert Section"
                        bp.DisplayName = "Vert Sec"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Survey Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SurveySummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Dir_Survey_Station"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the survey summary data for a well"
        End Get
    End Property
End Class
