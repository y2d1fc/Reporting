Public MustInherit Class ViewModelCommandBase(Of T)
    Implements ICommand

    Protected Sub New(ByVal model As T)
        _Model = model
    End Sub

    Private ReadOnly _Model As T
    Protected ReadOnly Property Model As T
        Get
            Return _Model
        End Get
    End Property

    Public MustOverride Function CanExecute(ByVal parameter As Object) As Boolean Implements System.Windows.Input.ICommand.CanExecute

    Public Event CanExecuteChanged(ByVal sender As Object, ByVal e As System.EventArgs) Implements System.Windows.Input.ICommand.CanExecuteChanged

    Public MustOverride Sub Execute(ByVal parameter As Object) Implements System.Windows.Input.ICommand.Execute

    Protected Sub RaiseCanExecuteChanged()
        RaiseEvent CanExecuteChanged(Me, EventArgs.Empty)
    End Sub
End Class
