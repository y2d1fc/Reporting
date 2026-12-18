Namespace ViewModels.FieldExplorer
    Public Class NewSortColumnViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal availableFields As IList(Of TextUtility.FieldDefinition))
            _AvailableFields = availableFields
        End Sub

        Private _AvailableFields As IList(Of TextUtility.FieldDefinition)
        Public ReadOnly Property AvailableFields As IList(Of TextUtility.FieldDefinition)
            Get
                Return _AvailableFields
            End Get
        End Property

        Private _SelectedIndex As Integer
        Public Property SelectedIndex As Integer
            Get
                Return _SelectedIndex
            End Get
            Set(ByVal value As Integer)
                If value <> _SelectedIndex Then
                    _SelectedIndex = value
                    Me.NotifyPropertyChanged("SelectedIndex")
                End If
            End Set
        End Property
        Public Property SelectedField As TextUtility.FieldDefinition
            Get
                Return Me.AvailableFields(Me.SelectedIndex)
            End Get
            Set(ByVal value As TextUtility.FieldDefinition)
                Me.SelectedIndex = Me.AvailableFields.IndexOf(value)
            End Set
        End Property

        Private Sub NewSortColumnViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "SelectedIndex"
                    Me.NotifyPropertyChanged("SelectedField")
            End Select
        End Sub

        Private ReadOnly _Add As ICommand = New AddCommand(Me)
        Public ReadOnly Property Add As ICommand
            Get
                Return _Add
            End Get
        End Property

        Public Event AddMe(ByVal sender As Object, ByVal e As EventArgs)

        Private Sub RaiseAdd()
            RaiseEvent AddMe(Me, EventArgs.Empty)
        End Sub

        Private Class AddCommand
            Inherits ViewModelCommandBase(Of NewSortColumnViewModel)

            Public Sub New(ByVal model As NewSortColumnViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Me.Model.RaiseAdd()
            End Sub
        End Class
    End Class
End Namespace