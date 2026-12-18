Imports RWebReporting.ViewModels
Imports RWebReporting.ViewModels.TemplateSelection

Partial Public Class SelectTemplateAndWellDialogView
    Inherits Window

    Public Sub New()
        MyBase.New()
        Me.InitializeComponent()
    End Sub

    Private Property _model As SelectTemplateAndWellDialogViewModel

    Public Sub New(ByVal model As SelectTemplateAndWellDialogViewModel)
        MyBase.New()
        Me.InitializeComponent()
        _model = model
        If Not Application.IsInDesignMode Then
            AddHandler Me.Loaded, Sub(s, e) Me.DataContext = model
            'Me.DataContext = model
            AddHandler model.Closed, AddressOf Me._Model_Closed
        End If
    End Sub


    Private Sub _Model_Closed(ByVal sender As Object, ByVal e As OkCancelDialogViewModelBase.ClosedEventArgs)
        Me.DialogResult = e.Value
        Me.Close()
    End Sub

    Private Sub SelectTemplateAndWellDialogView_PreviewKeyDown(ByVal sender As Object, ByVal e As System.Windows.Input.KeyEventArgs) Handles Me.PreviewKeyDown
        If e.Key = Key.F5 Then
            If System.Windows.MessageBox.Show("Refreshing template list would take a few seconds, do you want to continue?", "", MessageBoxButton.YesNo, MessageBoxImage.Question) = vbYes Then
                TemplateManager.Instance.RefreshTemplates()
                Me.DataContext = Nothing
                Me.DataContext = TemplateManager.Instance.LoadTemplatesToGrid(_model, _model.DgrHideRequired)
            End If
        End If
    End Sub


    Private Sub ExpandButton_Click(sender As System.Object, e As System.Windows.RoutedEventArgs)
        Dim dg As DependencyObject = templateListView1.dgTemplateList
        Dim lst As IEnumerable(Of DependencyObject) = FindVisualChildren(dg)
        For Each item In lst
            If TypeOf (item) Is Expander Then
                CType(item, Expander).IsExpanded = True
            End If
        Next
    End Sub

    Private Sub CollapseButton_Click(sender As System.Object, e As System.Windows.RoutedEventArgs)
        Dim dg As DependencyObject = templateListView1.dgTemplateList
        Dim lst As IEnumerable(Of DependencyObject) = FindVisualChildren(dg)
        For Each item In lst
            If TypeOf (item) Is Expander Then
                CType(item, Expander).IsExpanded = False
            End If
        Next
    End Sub

    Public Shared Function FindVisualChildren(ByVal obj As DependencyObject) As IEnumerable(Of DependencyObject)
        Dim result As List(Of DependencyObject) = New List(Of DependencyObject)()
        If obj IsNot Nothing Then
            For i As Integer = 0 To VisualTreeHelper.GetChildrenCount(obj) - 1
                Dim child As DependencyObject = VisualTreeHelper.GetChild(obj, i)
                If child IsNot Nothing Then
                    result.Add(child)
                End If
                For Each subChild In FindVisualChildren(child)
                    result.Add(subChild)
                Next
            Next
        End If
        Return result
    End Function
End Class
