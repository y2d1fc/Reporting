Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class RotarySwcDescription
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim sql = <temp>
                        SELECT 
                            C.WRAuto AS 'FilterKey',
                            Wireline_Header_Table.Suite,
                            R.Run_number, 
                            C.MCAuto,
                            CD.Lithology_PC, 
                            CD.Descriptions, 
                            CD.Fluorescence, 
                            CD.Fluorescence_PC, 
                            C.coreno, 
                            C.core_depth, 
                            LD.Long_Desc AS LithDesc, 
                            LD1.Long_Desc AS QualDesc
                        FROM  
                            tblMCoreDescriptions AS CD 
                            INNER JOIN tblMcores AS C ON CD.MCAuto = C.MCAuto
                            INNER JOIN LU_Litho_Dictionary AS LD ON CD.Lithology = LD.Litho_Id
                            LEFT OUTER JOIN LU_Litho_Dictionary AS LD1 ON CD.Lithology_Qualifier = LD1.Litho_Id
                            INNER JOIN Wireline_Run_Table AS R ON C.WRAuto = R.WRAuto
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = R.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("C.WRAuto") %>  AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            C.WRAuto, 
                            C.coreno
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("core_depth", "0.0")
            SetKeyOverride("core_depth", "Well_TableWater_Depth")



            ''Custom properties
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
                    If Not Fluorescence_PC.BaseValues(i).ValueIsNull Then
                        fpc = CDbl(Fluorescence_PC.BaseValues(i).BaseValue)
                        If fpc <> 0 Then
                            If fpc > 0.1 Then
                                fpcStr = "Fluorescence : (" & Format(fpc) & "%)"
                            ElseIf fpc = 0.1 Then
                                fpcStr = "Fluorescence : (Trace)"
                            Else
                                fpcStr = "Fluorescence : (Nil Direct)"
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
                    Case "Lithology PC"
                        bp.DisplayName = "Lithology %"
                    Case "Fluorescence PC"
                        bp.DisplayName = "Fluorescence %"

                    Case "coreno"
                        bp.DisplayName = "Core #"

                    Case "LithDesc"
                        bp.DisplayName = "Lithology Description"

                    Case "QualDesc"
                        bp.DisplayName = "Lithology Qualifier"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Rotary SWC Description"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "RotarySWCDescription"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "tblMCoreDescriptions"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Rotary SWC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Rotary SWC Descriptions for a well"
        End Get
    End Property
End Class
