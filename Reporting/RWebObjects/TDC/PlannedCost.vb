Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class PlannedCost
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            'SELECT Activity, Duration, Cost, Comment FROM Well_Planning_Cost
            'WHERE IsActual = 0 AND HoleID = <%= SqlGUID(wellDefn.HoleId) %>
            'ORDER BY Seq

            'Dim sql = <temp>
            '            (SELECT 0 as Seq, '' as Activity, 24 as Duration, PreDrilling_Cost as Cost, 'Pre-Drilling Cost' as Comment  from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
            '            WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %> )
            '            UNION
            '            (SELECT Seq, Activity, Duration, Cost, Comment FROM Well_Planning_Cost
            '            WHERE IsActual = 0 AND HoleID = <%= SqlGUID(wellDefn.HoleId) %> )
            '            UNION
            '            (SELECT (SELECT Count(Seq) + 1 FROM Well_Planning_Cost
            '            WHERE IsActual = 0 AND HoleID = <%= SqlGUID(wellDefn.HoleId) %> ) as Seq,  '' as Activity, 24 as Duration, PostDrilling_Cost as Cost, 'Post-Drilling Cost' as Comment  from Well_Table a inner join tblSideTrack b on a.Seq = b.WellID 
            '            WHERE b.HoleID  = <%= SqlGUID(wellDefn.HoleId) %> )
            '            ORDER BY Seq
            '          </temp>.Value

            Dim sql = <temp>
                        (SELECT Seq, Activity, Duration, Cost, Comment FROM Well_Planning_Cost
                        WHERE IsActual = 0 AND HoleID = <%= SqlGUID(wellDefn.HoleId) %> )
                        ORDER BY Seq
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Generate custom properties if required
            '
            SetReportFormat("Duration", "0.0")
            SetReportFormat("Cost", "C")

            Dim durrPointer As BaseProperty = GetProperty("Duration")
            Dim cummDurationPropList As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                Dim cummDuration As Double = 0
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not durrPointer.BaseValues(i).ValueIsNull Then
                        cummDuration += CDbl(durrPointer.BaseValues(i).BaseValue)
                    End If

                    cummDurationPropList.Add(New BaseProperty.ValueObject(cummDuration, False, durrPointer.BaseValues(i).BaseKey))
                Next
            End If

            PropertyList.Add(New DoubleProperty("CummDuraion", "Cumm Duration", Me, cummDurationPropList))
            SetLookupKey("CummDuraion")
            SetReportFormat("CummDuraion", "0.0")

            Dim costPointer As BaseProperty = GetProperty("Cost")
            Dim cummCostPropList As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                Dim cummCost As Double = 0
                For i As Integer = 0 To dt.Rows.Count - 1
                    If Not costPointer.BaseValues(i).ValueIsNull Then
                        cummCost += CDbl(costPointer.BaseValues(i).BaseValue)
                    End If

                    cummCostPropList.Add(New BaseProperty.ValueObject(cummCost, False, costPointer.BaseValues(i).BaseKey))
                Next
            End If

            PropertyList.Add(New DoubleProperty("CummCost", "Cumm Cost", Me, cummCostPropList))
            SetLookupKey("CummCost")
            SetReportFormat("CummCost", "C")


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
            Return "Well_Planning_Cost"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "TDC"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the planned cost"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "Planned Cost"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "PlannedCost"
        End Get
    End Property
End Class
