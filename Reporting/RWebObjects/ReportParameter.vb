Imports System.ComponentModel

<CLSCompliant(True)>
Public Class ReportParameter
    Implements INotifyPropertyChanged

    'YFC 20141020
    Public Sub New(ByVal pHoleIdKey As String, ByVal pOrganicTable As Boolean, ByVal pOrganicChart As Boolean, ByVal pOrganicPlot As Boolean,
                   ByVal pMineralogyTable As Boolean, ByVal pMineralogyChart As Boolean, ByVal pMineralogyPlot As Boolean,
                   ByVal pBrittlenessTable As Boolean, ByVal pBrittlenessChart As Boolean, ByVal pBrittlenessPlot As Boolean)

        _holeIdKey = pHoleIdKey

        _organicTable = pOrganicTable
        _organicChart = pOrganicChart
        _organicPlot = pOrganicPlot

        _mineralogyTable = pMineralogyTable
        _mineralogyChart = pMineralogyChart
        _mineralogyPlot = pMineralogyPlot

        _brittlenessTable = pBrittlenessTable
        _brittlenessChart = pBrittlenessChart
        _brittlenessPlot = pBrittlenessPlot
    End Sub

    Private _holeIdKey As String
    Public ReadOnly Property HoleIdKey() As String
        Get
            Return _holeIdKey
        End Get
    End Property


    Private _organicTable As Boolean
    Public ReadOnly Property OrganicTable() As Boolean
        Get
            Return _organicTable
        End Get
    End Property

    Private _organicChart As Boolean
    Public ReadOnly Property OrganicChart() As Boolean
        Get
            Return _organicChart
        End Get
    End Property

    Private _organicPlot As Boolean
    Public ReadOnly Property OrganicPlot() As Boolean
        Get
            Return _organicPlot
        End Get
    End Property


    Private _mineralogyTable As Boolean
    Public ReadOnly Property MineralogyTable() As Boolean
        Get
            Return _mineralogyTable
        End Get
    End Property

    Private _mineralogyChart As Boolean
    Public ReadOnly Property MineralogyChart() As Boolean
        Get
            Return _mineralogyChart
        End Get
    End Property

    Private _mineralogyPlot As Boolean
    Public ReadOnly Property MineralogyPlot() As Boolean
        Get
            Return _mineralogyPlot
        End Get
    End Property


    Private _brittlenessTable As Boolean
    Public ReadOnly Property BrittlenessTable() As Boolean
        Get
            Return _brittlenessTable
        End Get
    End Property

    Private _brittlenessChart As Boolean
    Public ReadOnly Property BrittlenessChart() As Boolean
        Get
            Return _brittlenessChart
        End Get
    End Property

    Private _brittlenessPlot As Boolean
    Public ReadOnly Property BrittlenessPlot() As Boolean
        Get
            Return _brittlenessPlot
        End Get
    End Property


    Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
