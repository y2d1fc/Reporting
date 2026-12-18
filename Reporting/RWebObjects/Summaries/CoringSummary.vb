Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class CoringSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)



        Try
            'Ensure to set the filterKey for parameterised datasets
            Dim sql = <temp>
                        SELECT 
                            Core_Header_Table.Core_Date,
                            Core_Header_Table.Core_Number,
                            Core_Header_Table.Start_Depth, 
                            Core_Header_Table.End_Depth,
                            Core_Header_Table.Recovery_Length,
                            Core_Header_Table.Comments, 
                            tblSideTrack.WellID,
                            tblSideTrack.WellType 
                        FROM 
                            Core_Header_Table AS Core_Header_Table 
                            INNER JOIN tblSideTrack AS tblSideTrack ON Core_Header_Table.HoleId = tblSideTrack.HoleId
                        WHERE 
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)



            SetReportFormat("Start_Depth", "0.0")
            SetReportFormat("End_Depth", "0.0")
            SetReportFormat("Recovery_Length", "0.0")



            'Custom properties
            Dim startDepth As BaseProperty = GetProperty("Start_Depth")
            Dim endDepth As BaseProperty = GetProperty("End_Depth")
            Dim recoveryLength As BaseProperty = GetProperty("Recovery_Length")


            Dim cutLengthPropList As New List(Of BaseProperty.ValueObject)
            Dim recoveryPercentPropList As New List(Of BaseProperty.ValueObject)


            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim dblStart As Double = 0
                    Dim dblEnd As Double = 0

                    If Not startDepth.BaseValues(i).ValueIsNull Then
                        dblStart = CDbl(startDepth.BaseValues(i).BaseValue)
                    End If
                    If Not endDepth.BaseValues(i).ValueIsNull Then
                        dblEnd = CDbl(endDepth.BaseValues(i).BaseValue)
                    End If
                    Dim dblCut As Double = dblEnd - dblStart

                    cutLengthPropList.Add(New BaseProperty.ValueObject(dblCut, False))



                    Dim dblRecoveryLen As Double = 0
                    Dim recoveryPercent As Double = 0
                    If dblCut > 0 Then
                        If Not recoveryLength.BaseValues(i).ValueIsNull Then
                            dblRecoveryLen = CDbl(recoveryLength.BaseValues(i).BaseValue)
                        End If
                        recoveryPercent = (dblRecoveryLen / dblCut) * 100
                        recoveryPercentPropList.Add(New BaseProperty.ValueObject(recoveryPercent, False))
                    Else
                        recoveryPercentPropList.Add(New BaseProperty.ValueObject(recoveryPercent, True))
                    End If

                Next



                PropertyList.Add(New DoubleProperty("CutLength", "Cut length", Me, cutLengthPropList))
                PropertyList.Add(New DoubleProperty("RecoveryPercent", "Recovery %", Me, recoveryPercentPropList))

            End If
            SetReportFormat("RecoveryPercent", "0.00")
            SetKeyOverride("CutLength", BaseTableName + "Start_Depth")
            SetReportFormat("CutLength", "0.00")
            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try




    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Coring Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "CoringSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Core_Header_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the coring summary data for a well"
        End Get
    End Property
End Class
