Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class PlannedDepth
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT Depth, Duration, Comment 
                        FROM Well_Planning
                        WHERE IsActual = 0 AND HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY Seq
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Depth", "0.0")
            SetReportFormat("Duration", "0.0")

            Dim depthPointer As BaseProperty = GetProperty("Duration")
            Dim cummDurationPropList As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                Dim cummDuration As Double = 0
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not depthPointer.BaseValues(i).ValueIsNull Then
                        cummDuration += CDbl(depthPointer.BaseValues(i).BaseValue)
                    End If

                    cummDurationPropList.Add(New BaseProperty.ValueObject(cummDuration, False, depthPointer.BaseValues(i).BaseKey))
                Next
            End If

            PropertyList.Add(New DoubleProperty("CummDuraion", "Cumm Duration", Me, cummDurationPropList))
            SetLookupKey("CummDuraion")
            SetReportFormat("CummDuraion", "0.00")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "Well_Planning"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "TDC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the planned depth"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "Planned Depth"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "PlannedDepth"
        End Get
    End Property
End Class
