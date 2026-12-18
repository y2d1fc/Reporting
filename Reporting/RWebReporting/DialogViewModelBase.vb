Public Class DialogViewModelBase
    Public Property OkCommand As ICommand = New DialogOkCommand(Me)
    Public Property CancelCommand As ICommand = New DialogCancelCommand(Me)

    Protected Overridable Function Validate() As Boolean
        Return True
    End Function

    Public Event Closed(ByVal sender As Object, ByVal e As DialogViewModelBase.ClosedEventArgs)
    Private Sub Close(ByVal value As Boolean)
        RaiseEvent Closed(Me, New ClosedEventArgs With {.Value = value})
    End Sub
    Public Class ClosedEventArgs
        Inherits EventArgs
        Public Property Value As Boolean
    End Class

    Public Event ValidateChanged(ByVal sender As Object, ByVal e As EventArgs)
    Protected Sub SendValidateChanged()
        RaiseEvent ValidateChanged(Me, EventArgs.Empty)
    End Sub

    Public Class DialogOkCommand
        Implements ICommand

        Private WithEvents _VM As DialogViewModelBase

        Public Sub New(ByVal vm As DialogViewModelBase)
            _VM = vm
        End Sub

        Public Function CanExecute(ByVal parameter As Object) As Boolean Implements ICommand.CanExecute
            Return True
            'Return _VM.Validate()
        End Function

        Public Event CanExecuteChanged(ByVal sender As Object, ByVal e As System.EventArgs) Implements ICommand.CanExecuteChanged

        Public Sub Execute(ByVal parameter As Object) Implements ICommand.Execute
            If _VM.Validate() Then
                _VM.Close(True)
            End If
        End Sub

        Private Sub _VM_ValidateChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles _VM.ValidateChanged
            RaiseEvent CanExecuteChanged(Me, EventArgs.Empty)
        End Sub
    End Class
    Public Class DialogCancelCommand
        Implements ICommand

        Private _VM As DialogViewModelBase

        Public Sub New(ByVal vm As DialogViewModelBase)
            _VM = vm
        End Sub

        Public Function CanExecute(ByVal parameter As Object) As Boolean Implements ICommand.CanExecute
            Return True
        End Function

        Public Event CanExecuteChanged(ByVal sender As Object, ByVal e As System.EventArgs) Implements ICommand.CanExecuteChanged

        Public Sub Execute(ByVal parameter As Object) Implements ICommand.Execute
            _VM.Close(False)
        End Sub
    End Class
End Class
