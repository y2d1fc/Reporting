Imports System.Data.Linq.Mapping
Imports RWebReporting.TextUtility
Imports TXTextControl.DocumentServer.Fields
Imports RWebReporting.ViewModels.FieldExplorer

Partial Public Class ucFieldExplorer
    Public Sub New()
        InitializeComponent()
    End Sub

    Public Sub New(ByVal model As FieldExplorerViewModel)
        Me.InitializeComponent()

        If Not Application.IsInDesignMode Then
            AddHandler Me.Loaded, Sub(s, e) Me.DataContext = model
        End If
    End Sub


End Class
