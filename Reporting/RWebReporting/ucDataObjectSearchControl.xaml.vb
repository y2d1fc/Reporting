Option Strict On

Imports System.Data.Linq.Mapping
Imports System.ComponentModel
Imports System.Collections.ObjectModel
Imports System.Data
Imports Microsoft.Windows.Controls
Imports TXTextControl.DocumentServer.Fields
Imports RWebObjects
Imports RWebReporting.TextUtility

Partial Public Class ucDataObjectSearchControl

    Public Sub New()

        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

    End Sub

    Dim view As ICollectionView
    Private initialLoad As Boolean = True

    Public ReadOnly Property MainWindow() As RWebReportingWindow
        Get
            Return CType(Application.Current.MainWindow, RWebReportingWindow)
        End Get
    End Property



    Public Sub SetUpDataObjectList()
        view = CollectionViewSource.GetDefaultView(lbDatabaseObjects.ItemsSource)
        view.Filter = New Predicate(Of Object)(AddressOf FilterItems)

        view.Refresh()
    End Sub

    Private Sub objSearch_TextChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.TextChangedEventArgs)
        If Not view Is Nothing Then
            view.Refresh()
        End If

    End Sub

    Private Sub lbDatabaseObjects_SelectionChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.SelectionChangedEventArgs)
        'One selection of data object set display on item defintion control
        If Not initialLoad Then
            If Not lbDatabaseObjects.SelectedItem Is Nothing Then
                Dim bc = TryCast(lbDatabaseObjects.SelectedItem, BaseClass)
                If bc IsNot Nothing Then
                    MainWindow.DataExplorer.Display(bc)
                Else
                    Dim bp = TryCast(lbDatabaseObjects.SelectedItem, BaseProperty)
                    If bp IsNot Nothing Then
                        MainWindow.DataExplorer.Display(bp)
                    End If
                End If
            End If
        Else
            initialLoad = False
        End If
    End Sub

    Private Sub tvDatasets_SelectedItemChanged(ByVal sender As System.Object, ByVal e As System.Windows.RoutedPropertyChangedEventArgs(Of System.Object))
        If Not tvDatasets.SelectedItem Is Nothing Then
            If TypeOf tvDatasets.SelectedItem Is ReportCategory Then
                MainWindow.DataExplorer.ClearParameterList()
            Else
                Dim bc = TryCast(tvDatasets.SelectedItem, BaseClass)
                If bc IsNot Nothing Then
                    'Update YFC 20121226
                    If bc.Category = "Discussions" Then
                        bc.PropertyList(1).DisplayName = bc.Description
                    End If

                    MainWindow.DataExplorer.Display(bc)
                Else
                    Dim bp = TryCast(tvDatasets.SelectedItem, BaseProperty)
                    If bp IsNot Nothing Then
                        MainWindow.DataExplorer.Display(bp)
                    End If
                End If
            End If

        End If

    End Sub

    Private Function FilterItems(ByVal param As Object) As Boolean

        Dim retValue As Boolean
        If String.IsNullOrEmpty(Me.objSearch.Text) Then
            Return False
        End If



        If TypeOf param Is BaseProperty Then
            If DirectCast(param, BaseProperty).DisplayName.ToLower.Contains(Me.objSearch.Text.ToLower) Then
                Return True
            End If
        ElseIf TypeOf param Is BaseClass Then
            If DirectCast(param, BaseClass).Lable.ToLower.Contains(Me.objSearch.Text.ToLower) Then
                Return True
            End If
        End If
        Return retValue

    End Function

End Class
