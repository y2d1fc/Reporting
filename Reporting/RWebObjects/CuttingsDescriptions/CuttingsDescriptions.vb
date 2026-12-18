Imports System.Data.SqlClient

Public Class CuttingsDescriptions
    Inherits BaseClass

    'Private Sub UpdateTable(ByVal dtNew As DataTable, ByVal dtSource As DataTable, ByRef drNew As DataRow, ByVal intRow As Integer, ByVal intCol As Integer, ByRef depth As Double)
    '    'If dtNew.Columns(intCol).ColumnName.Trim = fieldName Then
    '    If depth = 0 Or depth <> CDbl(dtSource.Rows(intRow)(intCol)) Then
    '        depth = CDbl(dtSource.Rows(intRow)(intCol))
    '        drNew(dtNew.Columns(intCol).ColumnName) = depth
    '    ElseIf depth = CDbl(dtSource.Rows(intRow)(intCol)) Then
    '        drNew(dtNew.Columns(intCol).ColumnName) = DBNull.Value
    '    End If
    '    'Else
    '    'drNew(dtNew.Columns(intCol).ColumnName) = dtSource.Rows(intRow)(intCol)
    '    'End If
    'End Sub

    Private Function UpdateDataTable(ByVal dt As DataTable) As DataTable
        Dim interval As String = String.Empty

        Dim top_depth As Double = 0
        Dim bottom_depth As Double = 0

        Dim interval_key As Double = 0


        Dim dtTable As DataTable = New DataTable ' dt
        Dim dcTable As DataColumn
        Dim drTable As DataRow

        For intI As Integer = 0 To dt.Columns.Count - 2
            dcTable = New DataColumn(dt.Columns(intI).ColumnName)
            dcTable.DataType = dt.Columns(intI).DataType
            dtTable.Columns.Add(dcTable)
        Next

        Dim blnFieldNull As Boolean = False

        For intI As Integer = 0 To dt.Rows.Count - 1
            drTable = dtTable.NewRow

            If interval_key = 0 Or interval_key <> CDbl(dt.Rows(intI)(14)) Then
                interval_key = CDbl(dt.Rows(intI)(14))
                blnFieldNull = False
            ElseIf interval_key = CDbl(dt.Rows(intI)(14)) Then
                blnFieldNull = True
            End If

            For intJ As Integer = 0 To dt.Columns.Count - 2
                If blnFieldNull Then
                    If dtTable.Columns(intJ).ColumnName.Trim = "Interval_Top_Depth" Or dtTable.Columns(intJ).ColumnName.Trim = "Interval_Bottom_Depth" Then
                        drTable(dtTable.Columns(intJ).ColumnName) = DBNull.Value
                    Else
                        drTable(dtTable.Columns(intJ).ColumnName) = dt.Rows(intI)(intJ)
                    End If
                Else
                    drTable(dtTable.Columns(intJ).ColumnName) = dt.Rows(intI)(intJ)
                End If

                'If dtTable.Columns(intJ).ColumnName.Trim = "Interval_Top_Depth" Then
                '    UpdateTable(dtTable, dt, drTable, intI, intJ, top_depth)
                'ElseIf dtTable.Columns(intJ).ColumnName.Trim = "Interval_Bottom_Depth" Then
                '    UpdateTable(dtTable, dt, drTable, intI, intJ, bottom_depth)
                'Else
                '    drTable(dtTable.Columns(intJ).ColumnName) = dt.Rows(intI)(intJ)
                'End If

                'If dtTable.Columns(intJ).ColumnName.Trim = "Interval_Top_Depth" Then
                '    If top_depth = 0 Or top_depth <> CDbl(dt.Rows(intI)(intJ)) Then
                '        top_depth = CDbl(dt.Rows(intI)(intJ))
                '        drTable(dtTable.Columns(intJ).ColumnName) = top_depth
                '    ElseIf top_depth = bottom_depth Then
                '        drTable(dtTable.Columns(intJ).ColumnName) = DBNull.Value
                '    End If
                'ElseIf dtTable.Columns(intJ).ColumnName.Trim = "Interval_Bottom_Depth" Then
                '    If bottom_depth = 0 Or bottom_depth <> CDbl(dt.Rows(intI)(intJ)) Then
                '        bottom_depth = CDbl(dt.Rows(intI)(intJ))
                '        drTable(dtTable.Columns(intJ).ColumnName) = bottom_depth
                '    ElseIf bottom_depth = top_depth Then
                '        drTable(dtTable.Columns(intJ).ColumnName) = DBNull.Value
                '    End If
                'Else
                '    drTable(dtTable.Columns(intJ).ColumnName) = dt.Rows(intI)(intJ)
                'End If



                'If dtTable.Columns(intJ).ColumnName.Trim = "Interval_Top_Depth" Then
                '    If top_depth = 0 Or top_depth <> CDbl(dt.Rows(intI)(intJ)) Then
                '        top_depth = CDbl(dt.Rows(intI)(intJ))
                '        drTable(dtTable.Columns(intJ).ColumnName) = top_depth
                '    ElseIf top_depth = CDbl(dt.Rows(intI)(intJ)) Then
                '        drTable(dtTable.Columns(intJ).ColumnName) = DBNull.Value
                '    End If
                'Else
                '    drTable(dtTable.Columns(intJ).ColumnName) = dt.Rows(intI)(intJ)
                'End If

                'If dtTable.Columns(intJ).ColumnName.Trim = "Interval_Bottom_Depth" Then
                '    If bottom_depth = 0 Or bottom_depth <> CDbl(dt.Rows(intI)(intJ)) Then
                '        bottom_depth = CDbl(dt.Rows(intI)(intJ))
                '        drTable(dtTable.Columns(intJ).ColumnName) = bottom_depth
                '    ElseIf bottom_depth = CDbl(dt.Rows(intI)(intJ)) Then
                '        drTable(dtTable.Columns(intJ).ColumnName) = DBNull.Value
                '    End If
                'Else
                '    drTable(dtTable.Columns(intJ).ColumnName) = dt.Rows(intI)(intJ)
                'End If

            Next
            dtTable.Rows.Add(drTable)
        Next

        Return dtTable
    End Function

    

    Public Sub New(ByVal rep As DataRepository) ', ByVal wellDefn As WellDefinition) ', ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep) ', plist)

        Dim wellDefn As WellDefinition = rep.CurrentWell.WellDefn

        ',
        '                    Convert(NVarChar(50),CDH.Interval_Top_Depth) + ' - ' + Convert(NVarChar(50),CDH.Interval_Bottom_Depth) as Interval 

        Try
            ''Dim sql = <temp>
            ''            SELECT 
            ''                CDH.HoleID As 'FilterKey',
            ''                WellType,
            ''                CL.Lithology_pc,
            ''                CL.Descriptions,
            ''                CL.Fluorescence, 
            ''                CL.Fluorescence_PC, 
            ''                CDH.CDAuto, 
            ''                CDH.Interval_Top_Depth,
            ''                CDH.Interval_Bottom_Depth,
            ''                CDH.Calcimetry_Ca,
            ''                CDH.Calcimetry_mg, 
            ''                CDH.Comments,
            ''                LU_Litho_Dictionary.Long_Desc AS QualDesc,
            ''                LU_Litho_Dictionary_1.Long_Desc AS LithDesc,
            ''                CDH.Interval_Top_Depth + CDH.Interval_Bottom_Depth As Interval_Key
            ''            FROM
            ''                Cuttings_Lithology_Table AS CL 
            ''                INNER JOIN Cuttings_Description_Header_Table AS CDH ON CL.CDAuto = CDH.CDAuto
            ''                LEFT OUTER JOIN LU_Litho_Dictionary ON CL.Lithology_Qualifier = LU_Litho_Dictionary.Litho_Id
            ''                INNER JOIN LU_Litho_Dictionary AS LU_Litho_Dictionary_1 ON CL.Lithology = LU_Litho_Dictionary_1.Litho_Id
            ''                INNER JOIN tblSideTrack ON CDH.HoleID = tblSideTrack.HoleID
            ''                INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq
            ''            WHERE 
            ''                <%= createSQLFilter("CDH.HoleID") %>
            ''            ORDER BY 
            ''                tblSideTrack.WellType ASC, 
            ''                CDH.Interval_Top_Depth ASC, 
            ''                CL.Lithology_pc DESC
            ''          </temp>.Value

            Dim sql As String
            If rep.CurrentWell.WellDefn.DepthFrom = Nothing Or rep.CurrentWell.WellDefn.DepthTo = Nothing Then
                sql = <temp>
                            SELECT 
                                WellType,
                                CL.Lithology_pc,
                                CL.Descriptions,
                                CL.Fluorescence, 
                                CL.Fluorescence_PC, 
                                CDH.CDAuto, 
                                CDH.Interval_Top_Depth,
                                CDH.Interval_Bottom_Depth,
                                CDH.Calcimetry_Ca,
                                CDH.Calcimetry_mg, 
                                CDH.Comments,
                                LU_Litho_Dictionary.Long_Desc AS QualDesc,
                                LU_Litho_Dictionary_1.Long_Desc AS LithDesc,
                                CDH.Interval_Top_Depth + CDH.Interval_Bottom_Depth As Interval_Key
                            FROM
                                Cuttings_Lithology_Table AS CL 
                                INNER JOIN Cuttings_Description_Header_Table AS CDH ON CL.CDAuto = CDH.CDAuto
                                LEFT OUTER JOIN LU_Litho_Dictionary ON CL.Lithology_Qualifier = LU_Litho_Dictionary.Litho_Id
                                INNER JOIN LU_Litho_Dictionary AS LU_Litho_Dictionary_1 ON CL.Lithology = LU_Litho_Dictionary_1.Litho_Id
                                INNER JOIN tblSideTrack ON CDH.HoleID = tblSideTrack.HoleID
                                INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq
                            WHERE 
                                <%= createSQLFilterMulti("CDH.HoleID", wellDefn) %>
                            ORDER BY 
                                tblSideTrack.WellType ASC, 
                                CDH.Interval_Top_Depth ASC, 
                                CL.Lithology_pc DESC
                          </temp>.Value
            Else
                Dim strTanda1 = "<="
                Dim strTanda2 = ">="
                sql = <temp>
                        SELECT 
                            WellType,
                            CL.Lithology_pc,
                            CL.Descriptions,
                            CL.Fluorescence, 
                            CL.Fluorescence_PC, 
                            CDH.CDAuto, 
                            CDH.Interval_Top_Depth,
                            CDH.Interval_Bottom_Depth,
                            CDH.Calcimetry_Ca,
                            CDH.Calcimetry_mg, 
                            CDH.Comments,
                            LU_Litho_Dictionary.Long_Desc AS QualDesc,
                            LU_Litho_Dictionary_1.Long_Desc AS LithDesc,
                            CDH.Interval_Top_Depth + CDH.Interval_Bottom_Depth As Interval_Key
                        FROM
                            Cuttings_Lithology_Table AS CL 
                            INNER JOIN Cuttings_Description_Header_Table AS CDH ON CL.CDAuto = CDH.CDAuto
                            LEFT OUTER JOIN LU_Litho_Dictionary ON CL.Lithology_Qualifier = LU_Litho_Dictionary.Litho_Id
                            INNER JOIN LU_Litho_Dictionary AS LU_Litho_Dictionary_1 ON CL.Lithology = LU_Litho_Dictionary_1.Litho_Id
                            INNER JOIN tblSideTrack ON CDH.HoleID = tblSideTrack.HoleID
                            INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq
                        WHERE 
                            <%= createSQLFilterMulti("CDH.HoleID", wellDefn) %> AND CDH.Interval_Top_Depth <%= strTanda2 %><%= rep.CurrentWell.WellDefn.DepthFrom %>  AND CDH.Interval_Bottom_Depth <%= strTanda1 %><%= rep.CurrentWell.WellDefn.DepthTo %>
                        ORDER BY 
                            tblSideTrack.WellType ASC, 
                            CDH.Interval_Top_Depth ASC, 
                            CL.Lithology_pc DESC
                      </temp>.Value
            End If
            

            

            Dim dtOriginal = Me.Repository.GetDataTable(sql)

            Dim dt = dtOriginal ' UpdateDataTable(dtOriginal)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Lithology_pc", "0.0")
            SetReportFormat("Calcimetry_mg", "0.0")
            SetReportFormat("Calcimetry_Ca", "0.0")

            'Generate custom properties if required

            ' ''Custom properties
            Dim Fluorescence_PC As BaseProperty = GetProperty("Fluorescence_PC")
            Dim fluorescenceList As New List(Of BaseProperty.ValueObject)


            Dim Lithology_pc As BaseProperty = GetProperty("Lithology_pc")
            Dim LithologyList As New List(Of BaseProperty.ValueObject)
            Dim descriptions As BaseProperty = GetProperty("Descriptions")
            Dim qualDesc As BaseProperty = GetProperty("QualDesc")
            Dim lithDesc As BaseProperty = GetProperty("LithDesc")


            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim fpc As Double = 0
                    Dim fpcStr As String = String.Empty
                    Dim fpcKata As String = String.Empty
                    fpcKata = "Fluorescence"
                    
                    If Not Fluorescence_PC.BaseValues(i).ValueIsNull Then
                        fpc = CDbl(Fluorescence_PC.BaseValues(i).BaseValue)
                        If fpc <> 0 Then
                            If fpc > 0.1 Then
                                fpcStr = fpcKata + ": (" & Format(fpc) & "%)"
                            ElseIf fpc = 0.1 Then
                                fpcStr = fpcKata + ": (Trace)"
                            Else
                                fpcStr = fpcKata + ": (Nil Direct)"
                            End If
                        End If
                    End If
                    fluorescenceList.Add(New BaseProperty.ValueObject(fpcStr, False, Fluorescence_PC.BaseValues(i).BaseKey))


                    Dim lpc As Double = 0
                    Dim lpcStr As String = String.Empty
                    If Not descriptions.BaseValues(i).ValueIsNull Then
                        If Not qualDesc.BaseValues(i).ValueIsNull Then
                            lpcStr = qualDesc.BaseValues(i).BaseValue.ToString.ToUpper & " "
                        End If

                        lpcStr += lithDesc.BaseValues(i).BaseValue.ToString.ToUpper & ": "
                        If Not Lithology_pc.BaseValues(i).ValueIsNull Then
                            lpc = CDbl(Lithology_pc.BaseValues(i).BaseValue)
                            If lpc = 0.1 Then
                                lpcStr = lpcStr & "(Trace) "
                            Else
                                lpcStr = lpcStr & "(" & lpc.ToString("0") & "%) "
                            End If
                            lpcStr &= CStr(descriptions.BaseValues(i).BaseValue)

                        End If

                    End If
                    LithologyList.Add(New BaseProperty.ValueObject(lpcStr, False, Lithology_pc.BaseValues(i).BaseKey))
                Next

                PropertyList.Add(New StringProperty("FluorescenceSummary", "Fluorescence Summary", Me, fluorescenceList))
                PropertyList.Add(New StringProperty("LithologySummary", "Lithology Summary", Me, LithologyList))
            End If

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "Lithology pc"
                        bp.DisplayName = "Lithology %"

                    Case "Fluorescence PC"
                        bp.DisplayName = "Fluorescence %"

                    Case "QualDesc"
                        bp.DisplayName = "Lithology Qualifier"

                    Case "LithDesc"
                        bp.DisplayName = "Lithology Description"



                End Select

                bp.ParentName = InternalName

            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Cuttings Descriptions"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "CuttingsDescriptions"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Cuttings_Description_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Cuttings Descriptions"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the cuttings descriptions for a well"
        End Get
    End Property
End Class
