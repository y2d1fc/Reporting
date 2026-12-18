Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SummaryTemperatureData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            '//ARS-20111201
            'added columns are:
            '- TVDSS
            '- Since_Circ
            '- Sea_Bed_Temp

            Dim rt As Double = wellDefn.RigRtAboveDatum '//ARS-20111201

            Dim sql = <temp>
                        SELECT 
                            Wireline_Run_Table.WHAuto AS 'FilterKey', 
                            Wireline_Run_Table.Run_Number, 
                            Suite, 
                            Bit_Size AS 'Hole_Size', 
                            Wireline_Run_Table.Run_Date, 
                            Wireline_Run_Table.Tool_String,
                            Wireline_Run_Table.Date_Time_On_Bottom, 
                            Wireline_Run_Table.Max_BHT, 
                            Wireline_Run_Table.MaxBHTDepth,
                            Wireline_Run_Table.MaxBHTDepth - <%= rt.ToString() %> AS 'TVDSS',
                            Wireline_Header_Table.Sea_Bed_Temp,
                            Wireline_Mud_Table.Date_Mud_Check, 
                            Wireline_Mud_Table.Date_Time_Circ_Stopped, 
                            Wireline_Mud_Table.Circ_Time,
                            Wireline_Mud_Table.WMAuto, 
                            Wireline_Run_Table.Comments, 
                            Log_From_Depth, 
                            Log_To_Depth
                        FROM 
                            Wireline_Run_Table 
                            LEFT OUTER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto
                            LEFT OUTER JOIN Wireline_Mud_Table ON Wireline_Run_Table.WMAuto = Wireline_Mud_Table.WMAuto
                            INNER JOIN tblSidetrack ON Wireline_Header_Table.HoleId = tblSidetrack.HoleId 
                        WHERE 
                            tblSidetrack.holeid = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            suite, 
                            Date_Mud_Check,
                            Date_Time_On_Bottom
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Date_Time_Circ_Stopped", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Time_On_Bottom", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Max_BHT", "0.000")
            SetReportFormat("MaxBHTDepth", "0.0")

            SetReportFormat("TVDSS", "0.0") '//ARS-20111201
            SetKeyOverride("TVDSS", "Wireline_Run_TableMaxBHTDepth")   '//ARS-20111201
            SetReportFormat("Sea_Bed_Temp", "0.0")  '//ARS-20111201
            SetKeyOverride("Sea_Bed_Temp", "Wireline_Header_TableSea_Bed_Temp")   '//ARS-20111201

            SetReportFormat("Circ_Time", "0.00")
            SetLookupKeyFull("Circ_Time", "Wireline_Mud_Table")

            SetKeyOverride("Hole_Size", "Wireline_Header_TableBit_Size")
            SetReportFormat("Hole_Size", "0.000")
            'SetLookupKeyFull("Bit_Size", "Wireline_Header_Table")

            SetKeyOverride("Log_From_Depth", "Wireline_Run_TableLog_From_Depth")
            SetReportFormat("Log_From_Depth", "0.0")
            SetKeyOverride("Log_To_Depth", "Wireline_Run_TableLog_To_Depth")
            SetReportFormat("Log_To_Depth", "0.0")


            Dim keyProperty As BaseProperty = GetProperty("Suite")
            Dim filterkeyString As String = createSQLFilterForProperty(keyProperty)

            If Not keyProperty Is Nothing AndAlso keyProperty.BaseValues.Count > 0 Then

                Dim sql1 = "SELECT WHAuto,Date_Mud_Check,Date_Time_Circ_Stopped,Circ_Time" &
                      " FROM Wireline_Mud_Table" &
                      " WHERE WHAuto in " & filterkeyString &
                      " order by Date_Mud_Check"

                Dim dt1 = Me.Repository.GetDataTable(sql1)

                Dim Date_Time_Circ_StoppedProperty As BaseProperty = GetProperty("Date_Time_Circ_Stopped")
                Dim Date_Time_On_Bottom_Property As BaseProperty = GetProperty("Date_Time_On_Bottom")

                If Not dt1 Is Nothing AndAlso dt1.Rows.Count > 0 Then
                    Dim dateMudCheckProperty As BaseProperty = GetProperty("Date_Mud_Check")
                    If Not dateMudCheckProperty Is Nothing AndAlso dateMudCheckProperty.BaseValues.Count > 0 Then
                        For Each bv As ValueObject In dateMudCheckProperty.BaseValues
                            For Each r As DataRow In dt1.Rows
                                If bv.BaseKey.ToLower = r.Item("WHAuto").ToString.ToLower Then
                                    If Not IsDBNull(r.Item("Date_Mud_Check")) Then
                                        If bv.ValueIsNull Then
                                            bv.BaseValue = DateTime.Parse(CStr(r.Item("Date_Mud_Check")))
                                            bv.ValueIsNull = False
                                        End If

                                    End If

                                End If
                            Next

                        Next
                    End If


                    If Not Date_Time_Circ_StoppedProperty Is Nothing AndAlso Date_Time_Circ_StoppedProperty.BaseValues.Count > 0 Then
                        For Each bv As ValueObject In Date_Time_Circ_StoppedProperty.BaseValues
                            For Each r As DataRow In dt1.Rows
                                If bv.BaseKey.ToLower = r.Item("WHAuto").ToString.ToLower Then
                                    If Not IsDBNull(r.Item("Date_Time_Circ_Stopped")) Then
                                        If bv.ValueIsNull Then
                                            bv.BaseValue = DateTime.Parse(CStr(r.Item("Date_Time_Circ_Stopped")))
                                            bv.ValueIsNull = False
                                        End If

                                    End If

                                End If
                            Next

                        Next
                    End If

                    Dim Circ_TimeProperty As BaseProperty = GetProperty("Circ_Time")
                    If Not Circ_TimeProperty Is Nothing AndAlso Circ_TimeProperty.BaseValues.Count > 0 Then
                        For Each bv As ValueObject In Circ_TimeProperty.BaseValues
                            For Each r As DataRow In dt1.Rows
                                If bv.BaseKey.ToLower = r.Item("WHAuto").ToString.ToLower Then
                                    If Not IsDBNull(r.Item("Circ_Time")) Then
                                        If bv.ValueIsNull Then
                                            bv.BaseValue = r.Item("Circ_Time")
                                            bv.ValueIsNull = False
                                        End If
                                    End If

                                End If
                            Next

                        Next
                    End If
                End If


                'create calculated properties
                Dim MaxBHTProperty As BaseProperty = GetProperty("Max_BHT")
                'Date_Time_Circ_StoppedPropety()

                Dim BHTValues As New List(Of BaseProperty.ValueObject)
                Dim SinceCircValues As New List(Of BaseProperty.ValueObject)    '//ARS-20111201

                For i As Integer = 0 To MaxBHTProperty.BaseValues.Count - 1
                    Dim bhtstring As String = String.Empty
                    Dim sngTemp As Double = 0

                    If Not MaxBHTProperty.BaseValues(i).ValueIsNull Then
                        Dim newVal As Double
                        rep.Convertor.GetValue(MaxBHTProperty.LookupKey, CDbl(MaxBHTProperty.BaseValues(i).BaseValue), wellDefn.WellUomType, newVal)
                        If newVal <> 0 Then
                            bhtstring = newVal.ToString("0.000")
                        End If

                    End If
                    bhtstring += " / "




                    If Not Date_Time_Circ_StoppedProperty.BaseValues(i).ValueIsNull AndAlso Not Date_Time_On_Bottom_Property.BaseValues(i).ValueIsNull Then
                        sngTemp = DateDiff("n", DirectCast(Date_Time_Circ_StoppedProperty.BaseValues(i).BaseValue, DateTime), DirectCast(Date_Time_On_Bottom_Property.BaseValues(i).BaseValue, DateTime))
                        sngTemp = sngTemp / 60
                        bhtstring += sngTemp.ToString("0.00")
                    End If

                    If bhtstring = " / " Then
                        bhtstring = String.Empty
                    End If
                    BHTValues.Add(New BaseProperty.ValueObject(bhtstring, False))
                    SinceCircValues.Add(New BaseProperty.ValueObject(sngTemp, False))   '//ARS-20111201
                Next

                Dim bhtName As String = String.Format("BHT {0}F/Time Since Last Circ.", Chr(176))

                PropertyList.Add(New StringProperty("BHT_Since_Last_Circ", bhtName, Me, BHTValues))
                PropertyList.Add(New DoubleProperty("Since_Circ", "Since Circle", Me, SinceCircValues)) '//ARS-20111201
                SetReportFormat("Since_Circ", "0.00")   '//ARS-20111201


                'loggedf intervale
                Dim LoggedIntervalValues As New List(Of BaseProperty.ValueObject)
                Dim Log_From_DepthProperty As BaseProperty = GetProperty("Log_From_Depth")
                Dim Log_To_DepthProperty As BaseProperty = GetProperty("Log_To_Depth")

                For i As Integer = 0 To Log_From_DepthProperty.BaseValues.Count - 1
                    Dim logInterval As String = String.Empty

                    If Not Log_From_DepthProperty.BaseValues(i).ValueIsNull Then
                        Dim newVal As Double
                        rep.Convertor.GetValue(Log_From_DepthProperty.LookupKey, CDbl(Log_From_DepthProperty.BaseValues(i).BaseValue), wellDefn.WellUomType, newVal)
                        If newVal <> 0 Then
                            logInterval = newVal.ToString("0.0")
                        End If

                        logInterval += " - "


                    End If
                    If Not Log_To_DepthProperty.BaseValues(i).ValueIsNull Then
                        Dim newVal As Double
                        rep.Convertor.GetValue(Log_To_DepthProperty.LookupKey, CDbl(Log_To_DepthProperty.BaseValues(i).BaseValue), wellDefn.WellUomType, newVal)
                        If newVal <> 0 Then
                            logInterval += newVal.ToString("0.0")
                        End If

                    End If


                    LoggedIntervalValues.Add(New BaseProperty.ValueObject(logInterval, False))
                Next

                PropertyList.Add(New StringProperty("Logged_Interval", "Logged Interval", Me, LoggedIntervalValues))

            End If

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
            Return "Wireline Logging / Temperature Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SummaryTemperatureData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Run_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline temperature data for a well"
        End Get
    End Property
End Class
