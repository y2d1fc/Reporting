Imports RWebObjects
Imports System.ComponentModel

Namespace ViewModels.ProjectSelection
    Public Class GroupTemplateViewModel
        Inherits ViewModelBase

        Public Property FolderName As String
        Public Property PathTemplate As String

        Public Sub New(ByVal groupTemplate As GroupTemplate)
            Me.FolderName = groupTemplate.FolderName
            Me.PathTemplate = groupTemplate.PathTemplate
        End Sub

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

        Public Sub GroupTemplatePropertyChangedHandler(ByVal handler As PropertyChangedEventHandler)
            AddHandler Me.PropertyChanged, handler
        End Sub
    End Class
End Namespace

