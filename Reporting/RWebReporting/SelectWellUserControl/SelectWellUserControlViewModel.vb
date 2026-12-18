Imports RWebObjects
Imports System.Collections.ObjectModel
Imports System.ComponentModel

Public Class SelectWellUserControlViewModel
    Public Property WellSelectionRequired As Boolean
    Public Property ProjectList As IEnumerable(Of ProjectViewModel)

    Public Sub New()
        Me.ProjectList = Enumerable.Empty(Of ProjectViewModel)()
        Me.WellSelectionRequired = False
    End Sub

    Public Sub New(ByVal projectList As ObservableCollection(Of Project))
        Me.ProjectList = projectList.Select(Function(p) New ProjectViewModel(p)).ToList
        For Each well In Me.ProjectList.SelectMany(Function(p) p.Wells)
            well.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)
        Next
        Me.WellSelectionRequired = True
    End Sub

    Public ReadOnly Property SelectedWell As WellDefinition
        Get
            If Me.ProjectList IsNot Nothing Then
                Return Me.ProjectList.SelectMany(Function(p) p.AllWellsAndSidetracks).Where(Function(w) w.IsSelected).Select(Function(w) w.WellDefinition).SingleOrDefault()
            Else
                Return Nothing
            End If
        End Get
    End Property

    Public Event WellDefinitionSelected(ByVal sender As Object, ByVal e As WellDefinitionSelectedEventArgs)

    Private Sub WellDefinitionViewModel_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
        Dim well = TryCast(sender, WellDefinitionViewModel)
        If well IsNot Nothing AndAlso e.PropertyName = "IsSelected" AndAlso well.IsSelected Then
            RaiseEvent WellDefinitionSelected(Me, New WellDefinitionSelectedEventArgs(DirectCast(sender, WellDefinitionViewModel)))
        End If
    End Sub
End Class

Public Class WellDefinitionSelectedEventArgs
    Inherits EventArgs

    Public Sub New(ByVal wellDefinition As WellDefinitionViewModel)
        Me.WellDefinition = wellDefinition
    End Sub

    Public Property WellDefinition As WellDefinitionViewModel
End Class

Public Class ProjectViewModel
    Public Property IsSelected As Boolean
    Public Property Wells As IEnumerable(Of WellDefinitionViewModel)
    Public Property Name As String

    Public Sub New(ByVal project As Project)
        If project.WellDefintionList IsNot Nothing Then
            Me.Wells = project.WellDefintionList.Select(Function(wd) New WellDefinitionViewModel(wd)).ToList
        Else
            Me.Wells = Enumerable.Empty(Of WellDefinitionViewModel)().ToList
        End If
        Me.Name = project.ProjectName
    End Sub

    Public ReadOnly Property AllWellsAndSidetracks As IEnumerable(Of WellDefinitionViewModel)
        Get
            Return Enumerable.Concat(Me.Wells, Me.Wells.SelectMany(Function(w) w.AllSidetracks))
        End Get
    End Property
End Class

Public Class WellDefinitionViewModel
    Implements INotifyPropertyChanged

    Private _IsSelected As Boolean
    Public Property IsSelected As Boolean
        Get
            Return _IsSelected
        End Get
        Set(ByVal value As Boolean)
            If value <> _IsSelected Then
                _IsSelected = value
                Me.NotifyPropertyChanged("IsSelected")
            End If
        End Set
    End Property
    Public Property Sidetracks As IEnumerable(Of WellDefinitionViewModel)
    Public Property Name As String
    Public Property Location As String

    Public Property WellDefinition As WellDefinition

    Public Sub New(ByVal wellDefinition As WellDefinition)
        Me.WellDefinition = wellDefinition

        If wellDefinition.SideTracks IsNot Nothing Then
            Me.Sidetracks = wellDefinition.SideTracks.Select(Function(st) New WellDefinitionViewModel(st)).ToList
        Else
            Me.Sidetracks = Enumerable.Empty(Of WellDefinitionViewModel)().ToList
        End If
        Me.Name = wellDefinition.WellName
        Me.Location = wellDefinition.WellLocation
    End Sub

    Public Sub AddRecursivePropertyChangedHandler(ByVal handler As PropertyChangedEventHandler)
        AddHandler Me.PropertyChanged, handler
        For Each sidetrack In Me.Sidetracks
            sidetrack.AddRecursivePropertyChangedHandler(handler)
        Next
    End Sub

    Public ReadOnly Property AllSidetracks As IEnumerable(Of WellDefinitionViewModel)
        Get
            Return Enumerable.Concat(Me.Sidetracks, Me.Sidetracks.SelectMany(Function(w) w.AllSidetracks))
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
        If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class