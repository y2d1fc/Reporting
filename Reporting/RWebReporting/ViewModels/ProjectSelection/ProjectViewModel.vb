Imports RWebObjects
Imports System.ComponentModel

Namespace ViewModels.ProjectSelection
    Public Class ProjectViewModel
        Inherits ViewModelBase

        'Public Property IsSelected As Boolean
        Public Property Wells As IEnumerable(Of WellDefinitionViewModel)
        Public Property Name As String

        'YFC 20130213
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
        '-----------------------------------------------------

        'Private Function GetFolder(ByVal path As String) As List(Of String)
        '    Dim _list As New List(Of String)
        '    Dim di As DirectoryInfo = New DirectoryInfo(path) '"C:\Program Files (x86)\RWEB5\Reports\")
        '    Dim dirInfos As DirectoryInfo() = di.GetDirectories("*.*")

        '    For i As Integer = 0 To dirInfos.Count - 1
        '        _list.Add(dirInfos(i).Name)
        '    Next

        '    Return _list
        'End Function

        Public Sub New(ByVal project As Project)
            If project.WellDefintionList IsNot Nothing Then
                Me.Wells = project.WellDefintionList.Select(Function(wd) New WellDefinitionViewModel(wd)).ToList
            Else
                Me.Wells = Enumerable.Empty(Of WellDefinitionViewModel)().ToList
            End If

            Me.Name = project.ProjectName
            'Me.GroupList = GetFolder("C:\Program Files\RWEB5\Reports\").ToList()
        End Sub

        'YFC 20130213
        Public Sub ProjectPropertyChangedHandler(ByVal handler As PropertyChangedEventHandler)
            AddHandler Me.PropertyChanged, handler
        End Sub
        '----------------------------------------------------------------------------------------

        Public ReadOnly Property AllWellsAndSidetracks As IEnumerable(Of WellDefinitionViewModel)
            Get
                Return Enumerable.Concat(Me.Wells, Me.Wells.SelectMany(Function(w) w.AllSidetracks))
            End Get
        End Property
    End Class
End Namespace