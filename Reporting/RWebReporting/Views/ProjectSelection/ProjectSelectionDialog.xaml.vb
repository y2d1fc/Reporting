Imports RWebReporting.ViewModels
Imports RWebReporting.ViewModels.ProjectSelection

Partial Public Class ProjectSelectionWindow
    Public Sub New()
        Me.InitializeComponent()
    End Sub

    Public Sub New(ByVal model As ProjectSelectionDialogViewModel)
        Me.InitializeComponent()

        If Not Application.IsInDesignMode Then
            AddHandler Me.Loaded, Sub(s, e) Me.DataContext = model
            AddHandler model.Closed, AddressOf Me._Model_Closed
        End If
    End Sub

    Private Sub _Model_Closed(ByVal sender As Object, ByVal e As OkCancelDialogViewModelBase.ClosedEventArgs)
        Me.DialogResult = e.Value
        Me.Close()
    End Sub


End Class
