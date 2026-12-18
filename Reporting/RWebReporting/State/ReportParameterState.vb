Option Strict On

Imports RWebObjects

Namespace State
    Public Class ReportParameterState
        Public Sub New()

        End Sub

        Public Sub New(ByVal p As ReportParameter)
            Me.HoleIdKey = p.HoleIdKey

            Me.MineralogyTable = p.MineralogyTable
            Me.MineralogyChart = p.MineralogyChart
            Me.MineralogyPlot = p.MineralogyPlot

            Me.OrganicTable = p.OrganicTable
            Me.OrganicChart = p.OrganicChart
            Me.OrganicPlot = p.OrganicPlot

            Me.BrittlenessTable = p.BrittlenessTable
            Me.BrittlenessChart = p.BrittlenessChart
            Me.BrittlenessPlot = p.BrittlenessPlot
        End Sub


        Public Property HoleIdKey() As String

        Public Property MineralogyTable() As Boolean
        Public Property MineralogyChart() As Boolean
        Public Property MineralogyPlot() As Boolean

        Public Property OrganicTable() As Boolean
        Public Property OrganicChart() As Boolean
        Public Property OrganicPlot() As Boolean

        Public Property BrittlenessTable() As Boolean
        Public Property BrittlenessChart() As Boolean
        Public Property BrittlenessPlot() As Boolean

    End Class
End Namespace

