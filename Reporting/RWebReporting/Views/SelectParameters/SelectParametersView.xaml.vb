Imports RWebReporting.ViewModels

Partial Public Class SelectParametersView
    Inherits Window

    Public Sub New()
        Me.InitializeComponent()
    End Sub

    Public Sub New(ByVal model As SelectParameters.SelectParametersViewModel)
        Me.InitializeComponent()

        If Not Application.IsInDesignMode Then
            AddHandler Me.Loaded, Sub(s, e) Me.DataContext = model
            AddHandler model.Closed, AddressOf Me._Model_Closed
        End If
    End Sub

    Private Sub _Model_Closed(ByVal sender As Object, ByVal e As EventArgs)
        Me.DialogResult = True
        Me.Close()
    End Sub
End Class
