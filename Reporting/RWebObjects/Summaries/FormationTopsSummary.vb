Imports System.Data.SqlClient

Public Class FormationTopsSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)
        Try
            'TODO find out how the userSet is determined, settin to 1 for the moment
            Dim g_UserSet As Integer = 1

            Dim sql = <temp>
                        SELECT 
                            Well_Table.Rig_RT_above_Datum, 
                            tblSideTrack.WellID, 
                            tblSideTrack.HoleID, 
                            tblSideTrack.WellType, 
                            tblAdmin.FormationThicknessTVT, 
                            Well_Formation_Tops_Table.Seq, 
                            Well_Formation_Tops_Table.Actual_Prognosis_MD, 
                            Well_Formation_Tops_Table.Actual_Prognosis_TVD, 
                            Well_Formation_Tops_Table.ThicknessTVT, 
                            Well_Formation_Tops_Table.ThicknessMD, 
                            Well_Formation_Tops_Table.Comments, 
                            LU_Formations.Formation_Name, 
                            LU_UserSet.UserSetName 
                        FROM 
                            Well_Table AS Well_Table 
                            INNER JOIN tblSideTrack AS tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID
                            INNER JOIN tblAdmin AS tblAdmin ON Well_Table.DataSourceID = tblAdmin.SiteID
                            INNER JOIN Well_Formation_Tops_Table AS Well_Formation_Tops_Table ON tblSideTrack.HoleID = Well_Formation_Tops_Table.HoleId
                            INNER JOIN LU_Formations AS LU_Formations ON Well_Formation_Tops_Table.FormationID = LU_Formations.FormationID
                            INNER JOIN LU_UserSet AS LU_UserSet ON Well_Formation_Tops_Table.UserSetID = LU_UserSet.UserSetID
                        WHERE 
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            LU_UserSet.UserSetID = <%= g_UserSet %> 
                        ORDER BY 
                            sidetrack,
                            welltype,
                            Well_Formation_Tops_Table.Seq
                      </temp>.Value



            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate custom properties if required
            '
            Dim formationNames As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    If Not IsDBNull(r.Item(dt.Columns("Formation_Name"))) Then
                        formationNames.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Formation_Name")), False))
                    Else
                        formationNames.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Formation_Name")), True))
                    End If
                Next

            End If
            PropertyList.Add(New StringProperty("Formation_Name", "Formation Name", Me, formationNames))

            'Custom properties requires the format and lookupKey to be set
            Dim MDRTValues As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    If Not IsDBNull(r.Item(dt.Columns("Actual_Prognosis_MD"))) Then
                        MDRTValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Actual_Prognosis_MD")), False))
                    Else
                        MDRTValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Actual_Prognosis_MD")), True))
                    End If
                Next

            End If
            PropertyList.Add(New DoubleProperty("Actual_Prognosis_MD", "MDRT", Me, MDRTValues))
            SetLookupKey("Actual_Prognosis_MD")
            SetReportFormat("Actual_Prognosis_MD", "0.0")

            'Custom property
            Dim TVDRTValues As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    If Not IsDBNull(r.Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                        TVDRTValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Actual_Prognosis_TVD")), False))
                    Else
                        TVDRTValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Actual_Prognosis_TVD")), True))
                    End If
                Next

            End If
            PropertyList.Add(New DoubleProperty("Actual_Prognosis_TVD", "TVDRT", Me, TVDRTValues))
            SetLookupKey("Actual_Prognosis_TVD")
            SetReportFormat("Actual_Prognosis_TVD", "0.0")

            'Custom property
            Dim tvdHeader As String = "TVD" + wellDefn.ElevationCode
            Dim TVDElevationValues As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    If Not IsDBNull(r.Item(dt.Columns("Actual_Prognosis_TVD"))) Then
                        Dim calcVal As Double = (CDbl(r.Item(dt.Columns("Actual_Prognosis_TVD"))) - wellDefn.RigRtAboveDatum) * -1
                        TVDElevationValues.Add(New BaseProperty.ValueObject(calcVal, False))
                    Else
                        TVDElevationValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns("Actual_Prognosis_TVD")), True))
                    End If
                Next

            End If
            PropertyList.Add(New DoubleProperty("Actual_Prognosis_TVD_Calc", tvdHeader, Me, TVDElevationValues))
            SetLookupKey("Actual_Prognosis_TVD_Calc", "Actual_Prognosis_TVD")
            SetReportFormat("Actual_Prognosis_TVD_Calc", "0.0")



            'Custom property
            Dim ThicknessValues As New List(Of BaseProperty.ValueObject)
            Dim propName As String = String.Empty
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    If wellDefn.UseThicknessTvt Then
                        propName = "ThicknessTVT"
                        If Not IsDBNull(r.Item(dt.Columns(propName))) Then
                            ThicknessValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(propName)), False))
                        Else
                            ThicknessValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(propName)), True))
                        End If
                    Else
                        propName = "ThicknessMD"
                        If Not IsDBNull(r.Item(dt.Columns(propName))) Then
                            ThicknessValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(propName)), False))
                        Else
                            ThicknessValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(propName)), True))
                        End If
                    End If
                Next
            End If
            PropertyList.Add(New DoubleProperty(propName, "Thickness", Me, ThicknessValues))
            SetLookupKey(propName)
            SetReportFormat(propName, "0.0")

            'Custom property
            Dim CommentValues As New List(Of BaseProperty.ValueObject)
            propName = "Comments"
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    If Not IsDBNull(r.Item(dt.Columns(propName))) Then
                        CommentValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(propName)), False))
                    Else
                        CommentValues.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(propName)), True))
                    End If
                Next

            End If
            PropertyList.Add(New StringProperty(propName, "Comments", Me, CommentValues))
            SetLookupKey(propName)
            SetReportFormat(propName, "")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "MDRT"
                        bp.DisplayName = "Actual Depth MD"
                    Case "TVDRT"
                        bp.DisplayName = "Actual Depth TVD"

                    Case "TVDMSL"
                        bp.DisplayName = "Actual Depth TVD (calc)"

                    Case "Thickness"
                        bp.DisplayName = "Thickness MD"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Formation Tops Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "FormationTopsSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Formation_Tops_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the formation tops for a well"
        End Get
    End Property

End Class
