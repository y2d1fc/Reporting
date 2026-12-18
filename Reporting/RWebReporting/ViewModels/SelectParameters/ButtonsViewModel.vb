Namespace ViewModels.SelectParameters
    Public Class ButtonsViewModel
        Inherits ViewModelBase

        Public Property SelectAllCommand As ICommand = New SelectAllButtonCommand(Me)

        Private Sub SelectAllExecuted(ByVal parameter As Boolean)
            If parameter Then
                RaiseEvent SelectAll(Me, EventArgs.Empty)
            Else
                RaiseEvent DeselectAll(Me, EventArgs.Empty)
            End If
        End Sub

        Public Event SelectAll(ByVal sender As Object, ByVal e As EventArgs)
        Public Event DeselectAll(ByVal sender As Object, ByVal e As EventArgs)

        Public Class SelectAllButtonCommand
            Inherits ViewModelCommandBase(Of ButtonsViewModel)

            Public Sub New(ByVal model As ButtonsViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Me.Model.SelectAllExecuted(CBool(parameter))
            End Sub
        End Class
    End Class
End Namespace