Namespace ViewModels
    Public MustInherit Class OkDialogViewModelBase
        Inherits ViewModelBase

        Public Event Closed(ByVal sender As Object, ByVal e As EventArgs)
        Private Sub Close(ByVal value As Boolean)
            RaiseEvent Closed(Me, EventArgs.Empty)
        End Sub

        Public Property OkCommand As ICommand = New DialogOkCommand(Me)
        Public Class DialogOkCommand
            Implements ICommand

            Private WithEvents _VM As OkDialogViewModelBase

            Public Sub New(ByVal vm As OkDialogViewModelBase)
                _VM = vm
            End Sub

            Public Function CanExecute(ByVal parameter As Object) As Boolean Implements ICommand.CanExecute
                Return True
            End Function

            Public Event CanExecuteChanged(ByVal sender As Object, ByVal e As System.EventArgs) Implements ICommand.CanExecuteChanged

            Public Sub Execute(ByVal parameter As Object) Implements ICommand.Execute
                _VM.Close(True)
            End Sub
        End Class

    End Class
End Namespace