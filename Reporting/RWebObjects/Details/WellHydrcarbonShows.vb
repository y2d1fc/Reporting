Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class Well_HydrocarbonShows
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            ST.HoleID,
                            Top_Depth,
                            Bottom_Depth,
                            Percent_Range,
                            Shows
                        FROM 
                            MR_Shows_Table AS S, 
                            Morning_Report_Table AS MR, 
                            tblSidetrack AS ST 
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            MR.HoleID = ST.HoleID AND 
                            S.MRAuto = MR.MRAuto 
                        ORDER BY 
                            S.Top_Depth
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)


            SetReportFormat("Top_Depth", "0.0")
            SetReportFormat("Bottom_Depth", "0.0")


            ''Custom properties
            Dim topDepth As BaseProperty = GetProperty("Top_Depth")
            Dim bottomDepth As BaseProperty = GetProperty("Bottom_Depth")
            Dim percentRange As BaseProperty = GetProperty("Percent_Range")
            Dim shows As BaseProperty = GetProperty("Shows")


            Dim summaryPropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                Dim lbl As String = rep.Convertor.GetLabel("MR_Shows_TableTop_Depth", wellDefn.WellUomType)

                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim td As Double = 0
                    Dim bd As Double = 0
                    Dim summary As String = String.Empty
                    If Not topDepth.BaseValues(i).ValueIsNull OrElse Not bottomDepth.BaseValues(i).ValueIsNull Then
                        If Not topDepth.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(topDepth.LookupKey, CDbl(topDepth.BaseValues(i).BaseValue), wellDefn.WellUomType, td)
                            summary = td.ToString("0.0")
                        Else
                            summary = "?"
                        End If
                        summary = summary & " to "
                        If Not bottomDepth.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(bottomDepth.LookupKey, CDbl(bottomDepth.BaseValues(i).BaseValue), wellDefn.WellUomType, bd)
                            summary += bd.ToString("0.0")
                        Else
                            summary += "?"
                        End If
                        summary += " " + lbl
                    End If

                    If Not percentRange.BaseValues(i).ValueIsNull Then
                        summary += String.Format(" ({0})", percentRange.BaseValues(i).BaseValue)
                    End If

                    If Not shows.BaseValues(i).ValueIsNull Then
                        summary = summary.Trim + " " + CStr(shows.BaseValues(i).BaseValue)
                    End If

                    summaryPropList.Add(New BaseProperty.ValueObject(summary, False, topDepth.BaseValues(i).BaseKey))

                Next
                PropertyList.Add(New StringProperty("ShowSummary", "Show Summary", Me, summaryPropList))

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
            Return "Well Hydrocarbon Shows"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellHydrocarbonShows"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "MR_Shows_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Hydrocarbon Shows for a well"
        End Get
    End Property
End Class
