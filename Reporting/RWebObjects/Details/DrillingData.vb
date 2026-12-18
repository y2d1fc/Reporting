Imports System.Data.SqlClient

Public Class DrillingData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT DISTINCT 
                            CASE WHEN B.SideTrack = 0 THEN C.Well ELSE B.WellType END AS Well, 
                            CAST(A.BitSize as char(15)) as BitSize  
                        FROM BitRunData A 
	                        INNER JOIN tblSideTrack B ON A.Hole_ID = B.HoleId
	                        INNER JOIN Well_Table C ON B.WellID = C.Seq
                        WHERE A.Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)
            'PropertyList.Add(GenerateCustomStringProperty("BitSize", "Bit Size", dt))
            'SetLookupKey("BitSize")

            PropertyList.Add(GenerateCustomStringProperty("Well", "Well Name", dt))

            PropertyList.Add(GenerateCustomDoubleProperty("BitSize", "Bit Size", dt))
            SetKeyOverride("BitSize", "BitRunDataBitSize")

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            Dim bitSize As BaseProperty = GetProperty("BitSize")
            Dim depthInList As New List(Of BaseProperty.ValueObject)
            Dim depthOutList As New List(Of BaseProperty.ValueObject)
            Dim intervalList As New List(Of BaseProperty.ValueObject)
            Dim mudTypeList As New List(Of BaseProperty.ValueObject)
            Dim mudWeightMinList As New List(Of BaseProperty.ValueObject)
            Dim mudWeightMaxList As New List(Of BaseProperty.ValueObject)
            Dim casingStringList As New List(Of BaseProperty.ValueObject)
            Dim casingShoeDepthList As New List(Of BaseProperty.ValueObject)

            Dim dateInList As New List(Of BaseProperty.ValueObject)
            Dim dateOutList As New List(Of BaseProperty.ValueObject)
            Dim durationList As New List(Of BaseProperty.ValueObject)

            Dim dblDepthIn As Double?
            Dim dblDepthOut As Double?
            Dim dblInterval As Double?

            Dim dateIn As DateTime
            Dim dateOut As DateTime
            Dim dblDuration As Double

            Dim mudType As String
            Dim dblMudWeightMin As Double?
            Dim dblMudWeightMax As Double?
            Dim casingString As String
            Dim dblCasingShoeDepth As Double?


            If dt.Rows.Count > 0 Then
                For Each vo As BaseProperty.ValueObject In bitSize.BaseValues
                    If Not vo.BaseValue Is Nothing Then
                        Dim sqlDepthIn = <temp>
                                            SELECT 
	                                            DepthIn  
                                            FROM BitRunData 
                                            WHERE Hole_ID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND CAST(BitSize as char(15)) = <%= vo.BaseValue %>
                                         </temp>.Value
                        Dim dtDepthIn = Me.Repository.GetDataTable(sqlDepthIn)
                        If dtDepthIn.Rows.Count > 0 Then
                            dblDepthIn = Nothing
                            For intI As Integer = 0 To dtDepthIn.Rows.Count - 1
                                If Not IsDBNull(dtDepthIn.Rows(intI)("DepthIn")) Then
                                    If dblDepthIn Is Nothing Then
                                        dblDepthIn = CDbl(dtDepthIn.Rows(intI)("DepthIn"))
                                    Else
                                        If dblDepthIn > CDbl(dtDepthIn.Rows(intI)("DepthIn")) Then
                                            dblDepthIn = CDbl(dtDepthIn.Rows(intI)("DepthIn"))
                                        End If
                                    End If
                                End If
                            Next
                        End If
                        depthInList.Add(New BaseProperty.ValueObject(dblDepthIn, False, vo.BaseKey))


                        Dim sqlDepthOut = <temp>
                                            SELECT 
	                                            DepthOut  
                                            FROM BitRunData 
                                            WHERE Hole_ID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND CAST(BitSize as char(15)) = <%= vo.BaseValue %>
                                          </temp>.Value
                        Dim dtDepthOut = Me.Repository.GetDataTable(sqlDepthOut)
                        If dtDepthOut.Rows.Count > 0 Then
                            dblDepthOut = Nothing
                            For intI As Integer = 0 To dtDepthOut.Rows.Count - 1
                                If Not IsDBNull(dtDepthOut.Rows(intI)("DepthOut")) Then
                                    If dblDepthOut Is Nothing Then
                                        dblDepthOut = CDbl(dtDepthOut.Rows(intI)("DepthOut"))
                                    Else
                                        If dblDepthOut < CDbl(dtDepthOut.Rows(intI)("DepthOut")) Then
                                            dblDepthOut = CDbl(dtDepthOut.Rows(intI)("DepthOut"))
                                        End If
                                    End If
                                End If
                            Next
                        End If
                        depthOutList.Add(New BaseProperty.ValueObject(dblDepthOut, False, vo.BaseKey))

                        dblInterval = dblDepthOut - dblDepthIn
                        intervalList.Add(New BaseProperty.ValueObject(dblInterval, False, vo.BaseKey))


                        Dim sqlDateIn = <temp>
                                            SELECT 
	                                            DateIn  
                                            FROM BitRunData 
                                            WHERE Hole_ID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND CAST(BitSize as char(15)) = <%= vo.BaseValue %>
                                        </temp>.Value
                        Dim dtDateIn = Me.Repository.GetDataTable(sqlDateIn)
                        dateIn = Nothing
                        If dtDateIn.Rows.Count > 0 Then
                            For intI As Integer = 0 To dtDateIn.Rows.Count - 1
                                If Not IsDBNull(dtDateIn.Rows(intI)("DateIn")) Then
                                    If dateIn = Nothing Then
                                        dateIn = Convert.ToDateTime(dtDateIn.Rows(intI)("DateIn"))
                                    Else
                                        If dateIn >= Convert.ToDateTime(dtDateIn.Rows(intI)("DateIn")) Then
                                            dateIn = Convert.ToDateTime(dtDateIn.Rows(intI)("DateIn"))
                                        End If
                                    End If
                                End If

                            Next
                        End If
                        dateInList.Add(New BaseProperty.ValueObject(dateIn, False, vo.BaseKey))


                        Dim sqlDateOut = <temp>
                                            SELECT 
	                                            DateOut  
                                            FROM BitRunData 
                                            WHERE Hole_ID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND CAST(BitSize as char(15)) = <%= vo.BaseValue %>
                                         </temp>.Value
                        Dim dtDateOut = Me.Repository.GetDataTable(sqlDateOut)
                        dateOut = Nothing
                        If dtDateOut.Rows.Count > 0 Then
                            For intI As Integer = 0 To dtDateOut.Rows.Count - 1
                                If Not IsDBNull(dtDateOut.Rows(intI)("DateOut")) Then
                                    If dateOut = Nothing Then
                                        dateOut = Convert.ToDateTime(dtDateOut.Rows(intI)("DateOut"))
                                    Else
                                        If dateOut <= Convert.ToDateTime(dtDateOut.Rows(intI)("DateOut")) Then
                                            dateOut = Convert.ToDateTime(dtDateOut.Rows(intI)("DateOut"))
                                        End If
                                    End If
                                End If

                            Next
                        End If
                        dateOutList.Add(New BaseProperty.ValueObject(dateOut, False, vo.BaseKey))

                        dblDuration = DateDiff(DateInterval.Day, dateIn, dateOut)
                        durationList.Add(New BaseProperty.ValueObject(dblDuration, False, vo.BaseKey))

                        Const flagMatch As String = "<="
                        mudType = Nothing
                        If dateOut <> Nothing Then
                            Dim sqlMudType = <temp>
                                            SELECT TOP 1
	                                            Mud_Type 
                                            FROM Morning_Report_Table  
                                            WHERE HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND Report_Date <%= flagMatch %> '<%= dateOut.ToString("yyyy/MM/dd") %>'
                                             ORDER BY Report_Date DESC
                                         </temp>.Value
                            Dim dtMudType = Me.Repository.GetDataTable(sqlMudType)

                            mudType = Nothing
                            If dtMudType.Rows.Count > 0 Then
                                mudType = dtMudType.Rows(0)("Mud_Type").ToString()
                            End If
                        End If
                        mudTypeList.Add(New BaseProperty.ValueObject(mudType, False, vo.BaseKey))

                        'Dim sqlMudType = <temp>
                        '                    SELECT TOP 1
                        '                     Mud_Type 
                        '                    FROM Morning_Report_Table  
                        '                    WHERE HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                        '                        AND Report_Date <%= flagMatch %> '<%= dateOut.ToString("yyyy/MM/dd") %>'
                        '                     ORDER BY Report_Date DESC
                        '                 </temp>.Value
                        'Dim dtMudType = Me.Repository.GetDataTable(sqlMudType)

                        'mudType = Nothing
                        'If dtMudType.Rows.Count > 0 Then
                        '    mudType = dtMudType.Rows(0)("Mud_Type").ToString()
                        'End If
                        'mudTypeList.Add(New BaseProperty.ValueObject(mudType, False, vo.BaseKey))

                        dblMudWeightMin = Nothing
                        If dateIn <> Nothing And dateOut <> Nothing Then
                            Dim sqlMudWeigthMin = <temp>
                                            SELECT
	                                            Mud_Weight 
                                            FROM Morning_Report_Table  
                                            WHERE HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND Report_Date BETWEEN '<%= dateIn.ToString("yyyy/MM/dd") %>' AND '<%= dateOut.ToString("yyyy/MM/dd") %>'
                                             ORDER BY Report_Date ASC
                                              </temp>.Value
                            Dim dtMudWeigthMin = Me.Repository.GetDataTable(sqlMudWeigthMin)
                            dblMudWeightMin = Nothing
                            If dtMudWeigthMin.Rows.Count > 0 Then
                                For intI As Integer = 0 To dtMudWeigthMin.Rows.Count - 1
                                    If Not IsDBNull(dtMudWeigthMin.Rows(intI)("Mud_Weight")) Then
                                        If dblMudWeightMin Is Nothing Then
                                            dblMudWeightMin = CDbl(dtMudWeigthMin.Rows(intI)("Mud_Weight"))
                                        Else
                                            If dblMudWeightMin > CDbl(dtMudWeigthMin.Rows(intI)("Mud_Weight")) Then
                                                dblMudWeightMin = CDbl(dtMudWeigthMin.Rows(intI)("Mud_Weight"))
                                            End If
                                        End If
                                    End If

                                Next
                            End If
                        End If

                        mudWeightMinList.Add(New BaseProperty.ValueObject(dblMudWeightMin, False, vo.BaseKey))

                        dblMudWeightMax = Nothing
                        If dateIn <> Nothing And dateOut <> Nothing Then
                            Dim sqlMudWeigthMax = <temp>
                                            SELECT
	                                            Mud_Weight 
                                            FROM Morning_Report_Table  
                                            WHERE HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
                                                AND Report_Date BETWEEN '<%= dateIn.ToString("yyyy/MM/dd") %>' AND '<%= dateOut.ToString("yyyy/MM/dd") %>'
                                             ORDER BY Report_Date ASC
                                              </temp>.Value
                            Dim dtMudWeigthMax = Me.Repository.GetDataTable(sqlMudWeigthMax)
                            dblMudWeightMax = Nothing
                            If dtMudWeigthMax.Rows.Count > 0 Then
                                For intI As Integer = 0 To dtMudWeigthMax.Rows.Count - 1
                                    If Not IsDBNull(dtMudWeigthMax.Rows(intI)("Mud_Weight")) Then
                                        If dblMudWeightMax Is Nothing Then
                                            dblMudWeightMax = CDbl(dtMudWeigthMax.Rows(intI)("Mud_Weight"))
                                        Else
                                            If dblMudWeightMax < CDbl(dtMudWeigthMax.Rows(intI)("Mud_Weight")) Then
                                                dblMudWeightMax = CDbl(dtMudWeigthMax.Rows(intI)("Mud_Weight"))
                                            End If
                                        End If
                                    End If
                                Next
                            End If
                        End If

                        mudWeightMaxList.Add(New BaseProperty.ValueObject(dblMudWeightMax, False, vo.BaseKey))

                        Dim sqlCasing = <temp>
                                            SELECT TOP 1
	                                            String, Shoe 
                                            FROM Well_Casing_Table 
                                            WHERE HoleID = <%= SqlGUID(wellDefn.HoleId) %> 
	                                            AND CAST(Hole_Size as char(15)) = <%= vo.BaseValue %>
                                        </temp>.Value
                        Dim dtCasing = Me.Repository.GetDataTable(sqlCasing)
                        casingString = Nothing
                        dblCasingShoeDepth = Nothing
                        If dtCasing.Rows.Count > 0 Then
                            casingString = dtCasing.Rows(0)("String").ToString()
                            If Not IsDBNull(dtCasing.Rows(0)("Shoe")) Then
                                dblCasingShoeDepth = CDbl(dtCasing.Rows(0)("Shoe"))
                            End If
                        End If
                        casingStringList.Add(New BaseProperty.ValueObject(casingString, False, vo.BaseKey))
                        casingShoeDepthList.Add(New BaseProperty.ValueObject(dblCasingShoeDepth, False, vo.BaseKey))
                    End If
                Next

                PropertyList.Add(New DoubleProperty("DepthIn", "Depth In", Me, depthInList))
                SetKeyOverride("DepthIn", "BitRunDataDepthIn")

                PropertyList.Add(New DoubleProperty("DepthOut", "Depth Out", Me, depthOutList))
                SetKeyOverride("DepthOut", "BitRunDataDepthOut")

                PropertyList.Add(New DoubleProperty("Interval", "Interval", Me, intervalList))
                SetKeyOverride("Interval", "BitRunDataDepthIn")

                PropertyList.Add(New DateTimeProperty("DateIn", "Date In", Me, dateInList))
                SetReportFormat("DateIn", "dd/MM/yyyy HH:mm")

                PropertyList.Add(New DateTimeProperty("DateOut", "Date Out", Me, dateOutList))
                SetReportFormat("DateOut", "dd/MM/yyyy HH:mm")

                PropertyList.Add(New StringProperty("Duration", "Duration", Me, durationList))
                'SetKeyOverride("Duration", "BitRunDataDepthIn")

                PropertyList.Add(New StringProperty("MudType", "Mud Type", Me, mudTypeList))

                PropertyList.Add(New DoubleProperty("MudWeigthMin", "Mud Weigth Min", Me, mudWeightMinList))
                SetKeyOverride("MudWeigthMin", "Morning_Report_TableMud_Weight")

                PropertyList.Add(New DoubleProperty("MudWeigthMax", "Mud Weigth Max", Me, mudWeightMaxList))
                SetKeyOverride("MudWeigthMax", "Morning_Report_TableMud_Weight")

                PropertyList.Add(New StringProperty("CasingString", "Casing String", Me, casingStringList))

                PropertyList.Add(New DoubleProperty("CasingShoeDepth", "Casing Shoe Depth", Me, casingShoeDepthList))
                SetKeyOverride("CasingShoeDepth", "Well_Casing_TableShoe")
            End If

            'Dim bitSize As BaseProperty = GetProperty("BitSize")
            'Dim depthInList As New List(Of BaseProperty.ValueObject)
            'If dt.Rows.Count > 0 Then
            '    Dim minDateIn As Double = 0
            '    For i As Integer = 0 To dt.Rows.Count - 1
            '        If Not bitSize.BaseValues(i).ValueIsNull Then
            '            Dim sqlDateIn = <temp>
            '                                SELECT 
            '                                 DepthIn  
            '                                FROM BitRunData 
            '                                WHERE Hole_ID = <%= SqlGUID(wellDefn.HoleId) %> 
            '                                    AND CAST(BitSize as char(15)) = <%= bitSize.BaseValues(i).BaseValue %>
            '                            </temp>.Value

            '            Dim dtDepthIn = Me.Repository.GetDataTable(sqlDateIn)
            '            If i = 0 Then
            '                GenerateDefaultProperties(dtDepthIn)
            '            End If

            '            LoadData(dtDepthIn)
            '            Dim depthIn As BaseProperty = GetProperty("DepthIn")
            '            If dtDepthIn.Rows.Count > 0 Then
            '                minDateIn = 0
            '                For iDateIn As Integer = 0 To dtDepthIn.Rows.Count - 1
            '                    If iDateIn = 0 Then
            '                        minDateIn = CDbl(depthIn.BaseValues(iDateIn).BaseValue)
            '                    ElseIf minDateIn > CDbl(depthIn.BaseValues(iDateIn).BaseValue) Then
            '                        minDateIn = CDbl(depthIn.BaseValues(iDateIn).BaseValue)
            '                    End If
            '                Next
            '            End If

            '            depthInList.Add(New BaseProperty.ValueObject(minDateIn, False, bitSize.BaseValues(i).BaseKey))
            '        End If
            '    Next

            '    PropertyList.Add(New StringProperty("DepthIn", "Depth In", Me, depthInList))
            'End If


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                'Select Case bp.DisplayName
                '    Case "Dates"
                '        bp.DisplayName = "Event Date"
                'End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Drilling Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DrillingData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Diary_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the drilling data"
        End Get
    End Property
End Class
