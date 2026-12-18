Imports RWebObjects
Imports System.IO
Imports System.Collections.ObjectModel

Partial Public Class ProjectSelectionWindow

    Private WithEvents _Model As ProjectSelectionDialogViewModel

    Public Sub New(ByVal model As ProjectSelectionDialogViewModel)
        Me.InitializeComponent()

        _Model = model
        Me.DataContext = model
    End Sub

    Private Sub _Model_Closed(ByVal sender As Object, ByVal e As ProjectSelectionDialogViewModel.ClosedEventArgs) Handles _Model.Closed
        Me.DialogResult = e.Value
        Me.Close()
    End Sub
End Class
