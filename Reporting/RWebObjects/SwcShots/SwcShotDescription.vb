Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SwcShotDescription
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                        SELECT 
                            S.WRAuto AS 'FilterKey',
                            D.Lithology_PC, 
                            D.Descriptions, 
                            D.Fluorescence, 
                            D.Fluorescence_PC, 
                            S.Shot_Number,
                            S.SWC_Number, 
                            S.SWC_Depth, 
                            S.Shot_Type, 
                            S.Recovery_Length, 
                            LD.Long_Desc AS LithDesc,
                            LD1.Long_Desc AS QualDesc
                        FROM  
                            SWC_Descriptions_Table AS D 
                            INNER JOIN SWC_Shot_Table AS S ON D.SWCAuto = S.SWCAuto
                            INNER JOIN Wireline_Run_Table AS R ON S.WRAuto = R.WRAuto
                            INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto 
                            INNER JOIN tblSideTrack AS ST ON B.HoleID = ST.HoleID
                            INNER JOIN LU_Litho_Dictionary AS LD ON D.Lithology = LD.Litho_Id
                            LEFT OUTER JOIN LU_Litho_Dictionary AS LD1 ON D.Lithology_Qualifier = LD1.Litho_Id
                        WHERE 
                            <%= createSQLFilter("S.WRAuto") %> AND ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            S.WRAuto, 
                            S.Shot_Number
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("SWC_Depth", "0.0")
            SetReportFormat("Recovery_Length", "0.0")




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
                            lpcStr += CStr(descriptions.BaseValues(i).BaseValue)

                        End If

                    End If
                    LithologyList.Add(New BaseProperty.ValueObject(lpcStr, False, Lithology_pc.BaseValues(i).BaseKey))
                Next

                PropertyList.Add(New StringProperty("FluorescenceSummary", "Fluorescence Summary", Me, fluorescenceList))
                PropertyList.Add(New StringProperty("LithologySummary", "Lithology Summary", Me, LithologyList))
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
            Return "SWC Shot Descriptions"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SWCShotDescriptionData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "SWC_Shot_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "SWC Shots"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the SWC Shot descriptions for a well"
        End Get
    End Property
End Class
