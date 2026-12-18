Imports System.Collections.ObjectModel
Imports System.Text
Imports System.ComponentModel
Imports RWebObjects
Imports RWebReporting.State
Imports TXTextControl.DocumentServer.Fields
Imports TXTextControl
Imports System.Windows.Forms.DataVisualization.Charting

Namespace TextUtility
    Public Class ChardField
        Private sctChartType As SeriesChartType
        Private iWidth As Integer
        Private iHeight As Integer
        Private sName As String
        Private bLegend As Boolean
        Private sDataPointString As String
        Private afApplicationField As ApplicationField
        Private dpPoints As List(Of DataPoint) = New List(Of DataPoint)

        Public Sub New(ByVal ApplicationField As ApplicationField)
            afApplicationField = ApplicationField
            If (ApplicationField.TypeName <> "MERGEFIELD") Or (afApplicationField.Parameters(0).StartsWith("chart:") = False) Then
                Exit Sub
            End If

            GetParameters()

        End Sub

        Public Property ApplicationField As ApplicationField
            Get
                Return afApplicationField
            End Get
            Set(ByVal value As ApplicationField)
                afApplicationField = value
            End Set
        End Property

        Public Property DataPoints As List(Of DataPoint)
            Get
                Return dpPoints
            End Get
            Set(ByVal value As List(Of DataPoint))
                dpPoints = value
            End Set
        End Property

        Public Property ChartType As SeriesChartType
            Get
                Return sctChartType
            End Get
            Set(ByVal value As SeriesChartType)
                sctChartType = value
            End Set
        End Property
          
        Public Property Width As Integer
            Get
                Return iWidth
            End Get
            Set(ByVal value As Integer)
                iWidth = value
            End Set
        End Property

        Public Property Height As Integer
            Get
                Return iHeight
            End Get
            Set(ByVal value As Integer)
                iHeight = value
            End Set
        End Property

        Public Property Legend As Boolean
            Get
                Return bLegend
            End Get
            Set(ByVal value As Boolean)
                bLegend = value
            End Set
        End Property

        Public Property DataPointString As String
            Get
                Return sDataPointString
            End Get
            Set(ByVal value As String)
                sDataPointString = value
                SetDataPoints(sDataPointString)
            End Set
        End Property

        Private Sub GetParameters()
            If (Me.ApplicationField.Parameters Is DBNull.Value) Then
                Exit Sub
            End If

            sName = Me.ApplicationField.Parameters(0).Substring(6)

            For Each parameter As String In Me.ApplicationField.Parameters
                If (parameter.Contains("\\t")) Then
                    sctChartType = SeriesChartType.Doughnut
                ElseIf (parameter.Contains("\\w")) Then
                    iWidth = Convert.ToInt32(parameter.Substring(3, parameter.Length - 3))
                ElseIf (parameter.Contains("\\l")) Then
                    bLegend = True
                ElseIf (parameter.Contains("\\h")) Then
                    iHeight = Convert.ToInt32(parameter.Substring(3, parameter.Length - 3))
                ElseIf (parameter.Contains("\\p")) Then
                    SetDataPoints(parameter.Substring(3, parameter.Length - 3))
                End If
            Next
        End Sub

        Public Sub SetDataPoints(ByVal DataPointString As String)
            dpPoints.Clear()
            Dim points() As String
            points = Split(DataPointString, ",")

            For Each point As String In points
                Dim dp As DataPoint = New DataPoint()
                Dim strYValues As String
                Dim dblYValues As Double
                Dim font As System.Drawing.Font = New System.Drawing.Font("Arial", 10, System.Drawing.FontStyle.Bold)

                dp.Font = font
                strYValues = Split(point, "|")(1).Trim(New Char()) ' point.Split('|')[1].Trim(new char[] { ' ', '"' })
                dblYValues = Convert.ToDouble(strYValues.ToString())
                dp.YValues = New Double() {dblYValues}
                dp.LegendText = Split(point.Trim, "|")(0).Trim(New Char()) '+ " : " + strYValues + "%"
                dp.Label = "" + strYValues + "%" 'Split(point.Trim, "|")(0).Trim(New Char()) + " : " + strYValues + "%" 'point.Split('|')[0].Trim(new char[] { ' ', '"' }) + ':' + strYValues + '%';


                dpPoints.Add(dp)
            Next
        End Sub
     
    End Class
End Namespace

