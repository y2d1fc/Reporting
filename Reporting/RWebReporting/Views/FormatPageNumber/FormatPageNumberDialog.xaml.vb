Imports RWebReporting.ViewModels.FormatPageNumber
Imports RWebReporting.ViewModels

Public Class FormatPageNumberDialog

    Private WithEvents _Model As FormatPageNumberDialogViewModel

    Public Sub New(ByVal model As FormatPageNumberDialogViewModel)
        Me.InitializeComponent()

        _Model = model
        Me.DataContext = model
    End Sub

    Private Sub _Model_Closed(ByVal sender As Object, ByVal e As OkCancelDialogViewModelBase.ClosedEventArgs) Handles _Model.Closed
        Me.DialogResult = e.Value
        Me.Close()
    End Sub
End Class
