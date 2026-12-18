Imports RWebReporting.ViewModels.FormatPageNumber
Imports RWebReporting.ViewModels

Public Class InsertPageNumberDialog

    Private WithEvents _Model As InsertPageNumberDialogViewModel

    Public Sub New(ByVal model As InsertPageNumberDialogViewModel)
        Me.InitializeComponent()

        _Model = model
        Me.DataContext = model
    End Sub

    Private Sub _Model_Closed(ByVal sender As Object, ByVal e As OkCancelDialogViewModelBase.ClosedEventArgs) Handles _Model.Closed
        Me.DialogResult = e.Value
        Me.Close()
    End Sub
End Class
