Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DgrBiostratigraphy
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            Dim wellSql = <temp>
                                    SELECT 
                                        Rig_RT_above_Datum
                                        , LU_Well_Elevations.Elevation_Code
                                    FROM 
                                        Well_Table
                                        LEFT OUTER JOIN LU_Well_Elevations ON Well_Table.WEAuto = LU_Well_Elevations.WEAuto
                                    WHERE 
                                        Seq = <%= BaseClass.SqlGUID(wellDefn.WellId) %>
                          </temp>.Value


            Dim wellTable = Me.Repository.GetDataTable(wellSql)
            Dim rigRtAboveDatum As Double
            Dim elevationCode As String = String.Empty
            If wellTable.Rows.Cast(Of DataRow).Any() Then
                If Not IsDBNull(wellTable.Rows(0).Item("Rig_RT_above_Datum")) Then
                    rigRtAboveDatum = CDbl(wellTable.Rows(0).Item("Rig_RT_above_Datum"))
                End If

                If Not IsDBNull(wellTable.Rows(0).Item("Elevation_Code")) Then
                    elevationCode = CStr(wellTable.Rows(0).Item("Elevation_Code"))
                End If
            End If

            Dim sql = <temp>
                        SELECT 
                            A.MRAuto AS 'FilterKey',
                            A.Report_Date, 
                            A.Top_Depth,
                            A.Bottom_Depth,
                            A.Top_Depth_TVDRT,
                            A.Bottom_Depth_TVDRT,
                            A.Top_Depth_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Top_Depth_TVD_ElevationCode', 
                            A.Bottom_Depth_TVDRT - <%= rigRtAboveDatum.ToString() %> AS 'Bottom_Depth_TVD_ElevationCode',
                            A.Biostrat_Zone,
                            A.Age,
                            C.Formation_Name,
                            A.Comments
                        FROM 
                            MR_Biostratigraphy_Table A
                            Left Join Well_Formation_Tops_Table B ON A.Litho_Stratigraphy_Id = B.FTAuto
                            Left Join LU_Formations C ON B.BasinID = C.BasinID AND B.FormationID = C.FormationID
                        WHERE 
                            <%= createSQLFilter("A.MRAuto") %> 
                        ORDER BY 
                            Top_Depth
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            PropertyList.Add(GenerateCustomStringProperty("Report_Date", "Report Date", dt))
            SetLookupKey("Report_Date")

            PropertyList.Add(GenerateCustomDoubleProperty("Top_Depth", "Top Depth", dt))
            SetLookupKey("Top_Depth")
            SetReportFormat("Top_Depth", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Bottom_Depth", "Bottom Depth", dt))
            SetLookupKey("Bottom_Depth")
            SetReportFormat("Bottom_Depth", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Top_Depth_TVDRT", "Top Depth TVDRT", dt))
            SetLookupKey("Top_Depth_TVDRT")
            SetReportFormat("Top_Depth_TVDRT", "0.00")

            PropertyList.Add(GenerateCustomDoubleProperty("Bottom_Depth_TVDRT", "Bottom Depth TVDRT", dt))
            SetLookupKey("Bottom_Depth_TVDRT")
            SetReportFormat("Bottom_Depth_TVDRT", "0.00")

            'SetReportFormat("Top_Depth", "0.0")
            'SetReportFormat("Bottom_Depth", "0.0")
            'SetReportFormat("Top_Depth_TVDRT", "0.0")
            'SetReportFormat("Bottom_Depth_TVDRT", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Top_Depth_TVD_ElevationCode", "Top Depth TVD" + elevationCode, dt))
            SetKeyOverride("Top_Depth_TVD_ElevationCode", BaseTableName + "Top_Depth_TVDRT")
            SetReportFormat("Top_Depth_TVD_ElevationCode", "0.0")

            PropertyList.Add(GenerateCustomDoubleProperty("Bottom_Depth_TVD_ElevationCode", "Bottom Depth TVD" + elevationCode, dt))
            SetKeyOverride("Bottom_Depth_TVD_ElevationCode", BaseTableName + "Bottom_Depth_TVDRT")
            SetReportFormat("Bottom_Depth_TVD_ElevationCode", "0.0")

            PropertyList.Add(GenerateCustomStringProperty("Biostrat_Zone", "Biostrat Zone", dt))
            SetLookupKey("Biostrat_Zone")

            PropertyList.Add(GenerateCustomStringProperty("Age", "Age", dt))
            SetLookupKey("Age")

            PropertyList.Add(GenerateCustomStringProperty("Formation_Name", "Formation Name", dt))
            SetLookupKey("Formation_Name")

            PropertyList.Add(GenerateCustomStringProperty("Comments", "Comments", dt))
            SetLookupKey("Comments")


            ''Custom properties
            Dim topDepth As BaseProperty = GetProperty("Top_Depth")
            Dim bottomDepth As BaseProperty = GetProperty("Bottom_Depth")



            Dim intervalPropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                Dim lbl As String = rep.Convertor.GetLabel("MR_Biostratigraphy_TableTop_Depth", wellDefn.WellUomType)

                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim td As Double = 0
                    Dim bd As Double = 0
                    Dim interval As String = String.Empty
                    If Not topDepth.BaseValues(i).ValueIsNull OrElse Not bottomDepth.BaseValues(i).ValueIsNull Then
                        If Not topDepth.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(topDepth.LookupKey, CDbl(topDepth.BaseValues(i).BaseValue), wellDefn.WellUomType, td)
                            interval = td.ToString("0.0")
                        Else
                            interval = "?"
                        End If
                        interval = interval & " - "
                        If Not bottomDepth.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(bottomDepth.LookupKey, CDbl(bottomDepth.BaseValues(i).BaseValue), wellDefn.WellUomType, bd)
                            interval += bd.ToString("0.0")
                        Else
                            interval += "?"
                        End If
                        interval += " " + lbl
                    End If


                    intervalPropList.Add(New BaseProperty.ValueObject(interval, False, topDepth.BaseValues(i).BaseKey))

                Next
                PropertyList.Add(New StringProperty("Interval", "Interval", Me, intervalPropList))

            End If

            'ADD default Filter
            Dim filterPropertyList As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = GetProperty("Top_Depth")
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next
            Next
            PropertyList.Add(New StringProperty("DGRBiostratigraphyFilter", "DGRBiostratigraphyFilter", Me, filterPropertyList))


            

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next


        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try




    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR Biostratigraphy"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRBiostratigraphy"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "MR_Biostratigraphy_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Daily Geological Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the daily geological report Biostratigraphy for a well"
        End Get
    End Property
End Class
