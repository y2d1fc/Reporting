Option Strict Off

Imports Microsoft.Windows.Controls
Imports RWebObjects
Imports RWebReporting.TextUtility
Imports RWebReporting.ViewModels.DataExplorer
Imports System.Data
Imports System.ComponentModel
Imports System.Collections.Specialized
Imports System.Collections.ObjectModel



Partial Public Class ucDataExplorer

    'Dim reporting As RWebReporting.ucDataExplorer

    Public Sub New()
        Me.InitializeComponent()
    End Sub

    Public Sub New(ByVal model As DataExplorerViewModel)
        Me.InitializeComponent()

        _Model = model

        If Not Application.IsInDesignMode Then
            AddHandler Me.Loaded, Sub(s, e) Me.DataContext = model
        End If
    End Sub

    Private WithEvents _Model As DataExplorerViewModel

    Public ReadOnly Property MainWindow() As RWebReportingWindow
        Get
            Return CType(Application.Current.MainWindow, RWebReportingWindow)
        End Get
    End Property

   

#Region "Single Click Editing"

    Private Sub DataGridCell_PreviewMouseLeftButtonDown(ByVal sender As Object, ByVal e As MouseButtonEventArgs)
        Dim cell As DataGridCell = TryCast(sender, DataGridCell)
        If cell IsNot Nothing AndAlso Not cell.IsEditing Then
            If Not cell.IsFocused Then
                cell.Focus()
            End If
            Dim dataGrid As DataGrid = FindVisualParent(Of DataGrid)(cell)
            If dataGrid IsNot Nothing Then
                If dataGrid.SelectionUnit <> DataGridSelectionUnit.FullRow Then
                    If Not cell.IsSelected Then
                        cell.IsSelected = True
                    End If
                Else
                    Dim row As DataGridRow = FindVisualParent(Of DataGridRow)(cell)
                    If row IsNot Nothing AndAlso Not row.IsSelected Then
                        row.IsSelected = True
                    End If
                End If
            End If
        End If


    End Sub



    Private Shared Function FindVisualParent(Of T As UIElement)(ByVal element As UIElement) As T
        Dim parent As UIElement = element
        While parent IsNot Nothing
            Dim correctlyTyped As T = TryCast(parent, T)
            If correctlyTyped IsNot Nothing Then
                Return correctlyTyped
            End If

            parent = TryCast(VisualTreeHelper.GetParent(parent), UIElement)
        End While
        Return Nothing
    End Function

#End Region

    Private Sub chkInclude_Checked(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        'Add YFC 20120705
        If _Model.WorkingFieldDefinitionCollection IsNot Nothing Then
            If _Model.WorkingFieldDefinitionCollection.Count > 0 Then
                If _Model.WorkingFieldDefinitionCollection(0).TableName.EndsWith("CrossTab") Then
                    For Each item As FieldDefinition In _Model.WorkingFieldDefinitionCollection
                        item.Include = True
                    Next
                End If
            End If
            
        End If

        _Model.ShowPreview()
    End Sub

    Private Sub lbParameters_SelectedCellsChanged(ByVal sender As System.Object, ByVal e As Microsoft.Windows.Controls.SelectedCellsChangedEventArgs)

        If Not lbParameters.SelectedItems Is Nothing Then
            For Each dp As DatasetParameter In lbParameters.SelectedItems
                dp.Include = Not dp.Include
            Next
        End If

    End Sub

    Private Sub tbClear_Click(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs)

        lbDefinitions.SelectedItems.Clear()

        If Not _Model.WorkingFieldDefinitionCollection Is Nothing Then
            For Each item As FieldDefinition In _Model.WorkingFieldDefinitionCollection
                item.Include = False
            Next
            _Model.ShowPreview()
        End If

    End Sub

    Private Sub tbSelect_Click(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs)
        If Not lbDefinitions.SelectedItems Is Nothing Then
            For Each fd As FieldDefinition In lbDefinitions.SelectedItems
                fd.Include = True
            Next
            _Model.ShowPreview()
        End If

    End Sub

    ' Everything below this point is strictly View logic and should not be 
    ' moved to DataExplorerViewModel.
    Private Sub ucDataExplorer_Loaded(ByVal sender As Object, ByVal e As RoutedEventArgs) Handles Me.Loaded
        Try
            'MessageBox.Show("Awal Try Error: " & My.Settings.CategoryTemplate.ToString() & " " & My.Settings.PathFileReport)

            lvPreviewList.View = Me.CreateEmptyPreviewGridView()

            If My.Settings.CategoryTemplate <> String.Empty Then
                If My.Settings.CategoryTemplate = "RWEB5" Then
                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    Dim reporting As RWebReporting.ucDataExplorer = CType(sender, RWebReporting.ucDataExplorer)

                    If My.Settings.LastUomFromRWeb5 = "MetricUnits_Id" Then
                        reporting.MainWindow.cmdMetric.IsChecked = True
                        reporting.MainWindow.cmdImperial.IsChecked = False
                        reporting.MainWindow.cmdAPI.IsChecked = False
                        reporting.MainWindow.cmdCustom.IsChecked = False

                    ElseIf My.Settings.LastUomFromRWeb5 = "ImperialUnits_Id" Then
                        reporting.MainWindow.cmdMetric.IsChecked = False
                        reporting.MainWindow.cmdImperial.IsChecked = True
                        reporting.MainWindow.cmdAPI.IsChecked = False
                        reporting.MainWindow.cmdCustom.IsChecked = False

                    ElseIf My.Settings.LastUomFromRWeb5 = "API_Units_Id" Then
                        reporting.MainWindow.cmdMetric.IsChecked = False
                        reporting.MainWindow.cmdImperial.IsChecked = False
                        reporting.MainWindow.cmdAPI.IsChecked = True
                        reporting.MainWindow.cmdCustom.IsChecked = False

                    ElseIf My.Settings.LastUomFromRWeb5 = "CustomUnits_Id" Then
                        reporting.MainWindow.cmdMetric.IsChecked = False
                        reporting.MainWindow.cmdImperial.IsChecked = False
                        reporting.MainWindow.cmdAPI.IsChecked = False
                        reporting.MainWindow.cmdCustom.IsChecked = True

                    End If

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    'Isi well hole id multi
                    reporting.MainWindow.CurrentWellDefinition.HoleIdMulti = New ObservableCollection(Of String)
                    If My.Settings.LastHoleIdMulti IsNot Nothing And My.Settings.LastHoleIdMulti <> "" Then
                        Dim holeIdMulti As String() = My.Settings.LastHoleIdMulti.Split(New Char() {"|"c})
                        For Each holeId As String In holeIdMulti
                            reporting.MainWindow.CurrentWellDefinition.HoleIdMulti.Add(holeId)
                        Next
                        reporting.MainWindow.CurrentWellDefinition.MultiWellFromRWEB5 = "RWEB5"
                    Else
                        Dim idGuid As String = String.Empty
                        idGuid = reporting.MainWindow.CurrentWellDefinition.HoleId
                        reporting.MainWindow.CurrentWellDefinition.HoleIdMulti.Add(idGuid)
                        reporting.MainWindow.CurrentWellDefinition.MultiWellFromRWEB5 = Nothing
                    End If
                    'Dim dataSource As String() = parms(0).Split(New Char() {"="c})

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    reporting.MainWindow.CurrentWellDefinition.WellNameMulti = New ObservableCollection(Of String)
                    If reporting.MainWindow.CurrentWellDefinition.WellType.ToUpper.Trim = "MAIN" Then
                        reporting.MainWindow.CurrentWellDefinition.WellNameMulti.Add(reporting.MainWindow.CurrentWellDefinition.WellName)
                    Else
                        reporting.MainWindow.CurrentWellDefinition.WellNameMulti.Add(reporting.MainWindow.CurrentWellDefinition.WellType)
                    End If

                    'If My.Settings.LastPrimary IsNot Nothing Then
                    '    reporting.MainWindow.CurrentWellDefinition.QueryLessonLearned = "LU_Cat_Primary.""CatID"" = " & BaseClass.SqlGUID(My.Settings.LastPrimary) & " AND LU_Cat_Main.""CatMainID"" = " & BaseClass.SqlGUID(My.Settings.LastMain) & " AND LU_Cat_Minor.""CatMinorID"" = " & BaseClass.SqlGUID(My.Settings.LastMinor) & ""
                    'End If

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    If My.Settings.LastIntervalCuttingsFrom IsNot Nothing Then
                        reporting.MainWindow.CurrentWellDefinition.DepthFrom = CDbl(My.Settings.LastIntervalCuttingsFrom)
                    End If

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    If My.Settings.LastIntervalCuttingsTo IsNot Nothing Then
                        reporting.MainWindow.CurrentWellDefinition.DepthTo = CDbl(My.Settings.LastIntervalCuttingsTo)
                    End If

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    reporting.MainWindow.Repository.CurrentHoleId = My.Settings.LastHoleID
                    reporting.MainWindow.Repository.AddWellObjectCache(reporting.MainWindow.CurrentWellDefinition)

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    reporting.MainWindow.NewReportDefaultRweb5()

                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    My.Settings.CategoryTemplate = String.Empty


                    If My.Settings.GeominType <> "Report" Then
                        If Not Application.Current Is Nothing Then Application.Current.Shutdown()
                        reporting.MainWindow.Repository.WordApplication.Activate()
                        If DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Maximum = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value Then
                            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.Close()
                        End If

                        reporting.MainWindow.Close()
                    End If

                Else
                    Dim reporting As RWebReporting.ucDataExplorer = CType(sender, RWebReporting.ucDataExplorer)

                    reporting.MainWindow.NewReport()

                    My.Settings.CategoryTemplate = String.Empty

                    If My.Settings.GeominType <> "Report" Then
                        reporting.MainWindow.Close()
                        If Not Application.Current Is Nothing Then Application.Current.Shutdown()
                    End If
                End If


                'Remark Sementara
                'My.Settings.CategoryTemplate = String.Empty

                'If My.Settings.GeominType <> "Report" Then
                '    'Application.Current.Shutdown()
                '    'reporting.MainWindow.GetCurrentEditor.Close()
                '    reporting.MainWindow.Close()
                '    'reporting = Nothing
                '    If Not Application.Current Is Nothing Then Application.Current.Shutdown()
                'End If
                'Remark Sementara
            End If
        Catch ex As Exception
            'MessageBox.Show("Masuk Error Logger: " & My.Settings.CategoryTemplate.ToString() & " " & My.Settings.PathFileReport)
            'MessageBox.Show("Eh Masuk Error: " & ex.Message.ToString)

            RWebReportingWindow.MessageLogger(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    ' This handler was added to allow lvPreviewList to have columns generated 
    ' dynamically from _Model.PreviewList, as this cannot be specified in XAML.
    ' See http://social.msdn.microsoft.com/Forums/en-US/wpf/thread/5d1713e3-8c04-4e95-8a21-13a79bc6fe8f/
    Private Sub _Model_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles _Model.PropertyChanged
        Select Case e.PropertyName
            Case "PreviewList"
                Dim previewList = _Model.PreviewList
                If previewList IsNot Nothing Then
                    Dim gridView = Me.CreatePreviewGridView(previewList)
                    lvPreviewList.View = gridView

                    AddHandler gridView.Columns.CollectionChanged, AddressOf Me.GridViewColumnsCollectionChanged
                Else
                    lvPreviewList.View = Me.CreateEmptyPreviewGridView()
                End If

                '\\YFC 20120425
                If _Model.WorkingFieldDefinitionCollection.Count > 0 Then
                    Dim currentTable As String = String.Empty
                    For Each x In _Model.WorkingFieldDefinitionCollection
                        currentTable = x.TableName
                        Exit For
                    Next



                    If currentTable = "GeothermalGradient" Or currentTable = "GeothermalGradientCorrection" Or currentTable = "GeothermalGradientNormalize" Then
                        _Model.AllowInsertTable = False

                        btnTemplate1.IsEnabled = False
                        btnTemplate2.IsEnabled = False

                        'btnInsertFormattedTable.IsEnabled = False
                        'btnInsertTableTemplate.IsEnabled = False

                        ''Add YFC 20120702
                        'btnInsertTableCrossTab.IsEnabled = False
                        'btnInsertChart.IsEnabled = False
                    Else
                        _Model.AllowInsertTable = True

                        If currentTable.EndsWith("CrossTab") Then
                            btnTemplate1.IsEnabled = False
                            btnTemplate2.IsEnabled = True

                            'btnInsertFormattedTable.IsEnabled = False
                            'btnInsertTableTemplate.IsEnabled = False

                            ''Add YFC 20120702
                            'btnInsertTableCrossTab.IsEnabled = True
                            'btnInsertChart.IsEnabled = True
                        Else
                            btnTemplate1.IsEnabled = True
                            btnTemplate2.IsEnabled = False

                            'btnInsertFormattedTable.IsEnabled = True
                            'btnInsertTableTemplate.IsEnabled = True

                            ''Add YFC 20120702
                            'btnInsertTableCrossTab.IsEnabled = False
                            'btnInsertChart.IsEnabled = False
                        End If


                    End If


                End If
        End Select
    End Sub



    Private Function CreatePreviewGridView(ByVal previewList As PreviewListViewModel) As GridView
        Dim view = Me.CreateEmptyPreviewGridView()

        For i = 0 To previewList.Columns.Count - 1
            Dim caption = previewList.Columns(i).Caption
            Dim binding = New Binding(String.Format("[{0}]", i))

            Dim gridViewColumn = New GridViewColumn() With {.Header = caption,
                                                            .DisplayMemberBinding = binding}

            view.Columns.Add(gridViewColumn)
        Next

        Return view
    End Function

    Private Function CreateEmptyPreviewGridView() As GridView
        Dim view = New GridView()

        Return view
    End Function

    Private Sub GridViewColumnsCollectionChanged(ByVal sender As Object, ByVal e As NotifyCollectionChangedEventArgs)
        Select Case e.Action
            Case NotifyCollectionChangedAction.Move
                Dim previewList = _Model.PreviewList

                previewList.MoveColumn(e.OldStartingIndex, e.NewStartingIndex)
        End Select
    End Sub


    Private Sub btnField1_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnField1.Click
        btnField1.ContextMenu.IsEnabled = True
        btnField1.ContextMenu.PlacementTarget = btnField1
        btnField1.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom
        btnField1.ContextMenu.IsOpen = True
    End Sub

    Private Sub btnField2_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnField2.Click
        btnField2.ContextMenu.IsEnabled = True
        btnField2.ContextMenu.PlacementTarget = btnField2
        btnField2.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom
        btnField2.ContextMenu.IsOpen = True
    End Sub

    Private Sub btnTemplate1_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnTemplate1.Click
        btnTemplate1.ContextMenu.IsEnabled = True
        btnTemplate1.ContextMenu.PlacementTarget = btnTemplate1
        btnTemplate1.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom
        btnTemplate1.ContextMenu.IsOpen = True
    End Sub

    Private Sub btnTemplate2_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnTemplate2.Click
        btnTemplate2.ContextMenu.IsEnabled = True
        btnTemplate2.ContextMenu.PlacementTarget = btnTemplate2
        btnTemplate2.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom
        btnTemplate2.ContextMenu.IsOpen = True
    End Sub
End Class
