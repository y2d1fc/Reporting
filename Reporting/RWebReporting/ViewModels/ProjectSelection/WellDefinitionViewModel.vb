Imports RWebObjects
Imports System.ComponentModel

Namespace ViewModels.ProjectSelection
    Public Class WellDefinitionViewModel
        Inherits ViewModelBase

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

        Private _IsExpandedd As Boolean
        Public Property IsExpandedd As Boolean
            Get
                Return _IsExpandedd
            End Get
            Set(ByVal value As Boolean)
                If value <> _IsExpandedd Then
                    _IsExpandedd = value
                    Me.NotifyPropertyChanged("IsExpandedd")
                End If
            End Set
        End Property

        Private _IsCheckWell As Boolean
        Public Property IsCheckWell As Boolean
            Get
                Return _IsCheckWell
            End Get
            Set(ByVal value As Boolean)
                If value <> _IsCheckWell Then
                    _IsCheckWell = value
                    Me.NotifyPropertyChanged("IsCheckWell")
                End If
            End Set
        End Property

        'Private _IsCheckEnableWell As Boolean
        'Public Property IsCheckEnableWell As Boolean
        '    Get
        '        Return _IsCheckEnableWell
        '    End Get
        '    Set(ByVal value As Boolean)
        '        If value <> _IsCheckEnableWell Then
        '            _IsCheckEnableWell = value
        '            Me.NotifyPropertyChanged("IsCheckEnableWell")
        '        End If
        '    End Set
        'End Property

        Public Property Sidetracks As IEnumerable(Of WellDefinitionViewModel)
        Public Property Name As String
        Public Property Location As String
        Public Property WellDefinition As WellDefinition

        Public Sub New(ByVal wellDefinition As WellDefinition)
            Me.WellDefinition = wellDefinition

            If wellDefinition.SideTracks IsNot Nothing Then
                Me.Sidetracks = Aggregate st In wellDefinition.SideTracks
                                Select New WellDefinitionViewModel(st)
                                Into ToList()
            Else
                Me.Sidetracks = Aggregate w In Enumerable.Empty(Of WellDefinitionViewModel)()
                                Into ToList()
            End If

            If TypeOf wellDefinition Is SideTrackDefinition Then
                Me.Name = wellDefinition.WellType
            Else
                Me.Name = wellDefinition.WellName
            End If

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
    End Class
End Namespace