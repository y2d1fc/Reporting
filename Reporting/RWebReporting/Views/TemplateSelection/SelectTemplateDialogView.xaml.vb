Imports RWebReporting.ViewModels
Imports RWebReporting.ViewModels.TemplateSelection

Partial Public Class SelectTemplateDialogView
    Inherits Window

    Public Sub New()
        MyBase.New()
        Me.InitializeComponent()
    End Sub

    Public Sub New(ByVal model As SelectTemplateDialogViewModel)
        MyBase.New()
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

    Private Sub TemplateListView1_Loaded(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles TemplateListView1.Loaded

    End Sub
End Class
