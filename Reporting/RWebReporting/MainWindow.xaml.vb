Imports System.Windows.Forms.Integration
Imports System.Data.Linq.Mapping
Imports System.Data
Imports Microsoft.Windows.Controls.Ribbon
Imports System.Collections.ObjectModel
Imports RWebDB
Imports RWebObjects
Imports RWebReporting.TextUtility

Partial Public Class MainWindow
    'TODO look at the connection settings as this will need to be refactored

    'Private WithEvents BaseEditor As New TextUtility.ucBaseEditor
    Private currentBaseEditor As ucBaseEditor


    Public Sub New()

        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

        'AddHandler Me.BaseEditor.MergeFieldEntered, AddressOf MergeFieldEntered


    End Sub

    Private Sub initialiseRibbon()
        Dim dp As RWebDB.DataProvider = New RWebDB.DataProvider(My.Settings.LastConnectionStringUsed)
        'load the wells
        For Each w As RWebDB.Well_Table In dp.GetWells
            Dim ci As New RibbonComboBoxItem()
            ci.Tag = w
            ci.Content = w.Well
            ci.ToolTip = String.Format("{0} located at {1}", w.Well, w.Location)
            Me.cboWells.Items.Add(ci)
        Next

        'load the reports from my documents...
        Dim mi As New MenuItem()
        AddHandler mi.Click, AddressOf menuClicked
        ' mi.it = TryFindResource("MenuItem_Report")
        ' mi.Icon = New BitmapImage(New Uri("Images/ReportSmall16.png", UriKind.Relative))
        'TODO add icons
        mi.Header = "Wells Report"
        Me.cmdReportDropDown.Items.Add(mi)
        Dim m2 As New MenuItem()
        AddHandler m2.Click, AddressOf menuClicked
        m2.Header = "Wells Diary Report"
        Me.cmdReportDropDown.Items.Add(m2)
        Dim m3 As New MenuItem()
        AddHandler m3.Click, AddressOf menuClicked
        m3.Header = "Wells Location Report"
        Me.cmdReportDropDown.Items.Add(m3)

        Me.cmdReportDropDown.Items.Add(New Separator)
        Dim m4 As New MenuItem()
        AddHandler m4.Click, AddressOf menuClicked
        m4.Header = "Geospatial Report"
        Me.cmdReportDropDown.Items.Add(m4)

    End Sub

    Private Sub MergeFieldEntered()
        'mergePopup.IsOpen = True
    End Sub

#Region "Home Commands"


    Private Sub PasteCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        'Me.BaseEditor.txControl.Focus()
        'TODO different paste formats
        ' Me.BaseEditor.txControl.Paste(TXTextControl.ClipboardFormat.PlainText)
    End Sub
    Private Sub PasteCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        ' e.CanExecute = Me.BaseEditor.txControl.CanPaste
    End Sub

    Private Sub CopyCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        ' Me.BaseEditor.txControl.Focus()
        ' Me.BaseEditor.txControl.Copy()
    End Sub
    Private Sub CopyCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub


    Private Sub CutCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        'Me.BaseEditor.txControl.Focus()
        ' Me.BaseEditor.txControl.Cut()

    End Sub

    Private Sub CutCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

#End Region

#Region "Application Commands"
    Private Sub FileNewCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        'Me.BaseEditor.txControl.SelectAll()
        'Me.Editor.BaseEditor.txControl.Selection = Me.Editor.BaseEditor.txControl.SelectAll()
        'Me.BaseEditor.txControl.Cut()

    End Sub

    Private Sub FileNewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub SaveCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        '  Me.BaseEditor.Save()
    End Sub

    Private Sub SaveCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub OpenCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        '  Me.BaseEditor.Open()
    End Sub

    Private Sub OpenCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub SaveAsCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        '   Me.BaseEditor.SaveAs()
    End Sub

    Private Sub SaveAsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub ExportAsPDFCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        '  Me.BaseEditor.ExportToPDF()
    End Sub

    Private Sub ExportAsPDFCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

#End Region

#Region "TemplateCommands"
    Private Sub NewTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        loadNewTemplate()
    End Sub

    Private Sub NewTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub SavetemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        currentBaseEditor.SaveTemplate()
    End Sub

    Private Sub SavetemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub OpenTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        loadNewTemplate()
        currentBaseEditor.OpenTemplate()
        For Each t As TabItem In Me.templateTab.Items
            If t.IsSelected Then
                t.Header = currentBaseEditor.DocumentFileName
            End If
        Next
    End Sub

    Private Sub OpenTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub


    Private Sub CloseTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        CloseControlTab()
    End Sub

    Private Sub CloseTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub


    Private Sub TestMergeFieldCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        ' Me.BaseEditor.InsertMergeField("last_name", "last_name")
    End Sub

    Private Sub TestMergeFieldCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub TestMergeBlockCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        ' Me.BaseEditor.InsertMergeBlock("wells")
    End Sub

    Private Sub TestMergeBlockCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub DoMergeCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        ' Me.BaseEditor.DoMerge()
    End Sub

    Private Sub DoMergeCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub




    Private Sub MergeTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        merge()
    End Sub

    Private Sub MergeTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

#End Region


    Private Sub RibbonHighlightingList_MostRecentFileSelected(ByVal sender As Object, ByVal e As MostRecentFileSelectedEventArgs)
        'this.FileName = (string)e.SelectedItem;
        'this.Title = this.FileName;

    End Sub

    Private Sub merge()
        Dim processor As New TextUtility.TemplateProcessor
        processor.Generate("C:\Users\joe\Documents\RWebDocuments\Template1.docx")
    End Sub

    Private Sub cboWells_SelectionChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.SelectionChangedEventArgs)

    End Sub

    Private Sub MainWindow_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles Me.Loaded
        initialiseRibbon()

        'TODO test
        RWebObjects.LocationDetails.LoadView()
    End Sub


#Region "Tab Control"
    Private Sub templateTab_SelectionChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.SelectionChangedEventArgs)
        For Each t As TabItem In Me.templateTab.Items
            If t.IsSelected Then
                currentBaseEditor = DirectCast(t.Content, WindowsFormsHost).Child
            End If
        Next
    End Sub

    Private Sub loadReport(ByVal reportName As String)
        Dim tp As New TabItem
        tp.Header = reportName
        Dim host As New WindowsFormsHost
        host.Child = New TextUtility.ucBaseEditor
        tp.Content = host
        Me.containerTab.Items.Add(tp)
        Me.containerTab.Focus()
        Me.containerTab.SelectedItem = tp
        tp.Content.focus()

        currentBaseEditor = host.Child

    End Sub

    Private Sub loadNewTemplate()
        Dim tp As New TabItem
        tp.Header = "untitled"
        Dim host As New WindowsFormsHost
        host.Child = New TextUtility.ucBaseEditor
        tp.Content = host
        Me.templateTab.Items.Add(tp)
        Me.templateTab.Focus()
        Me.templateTab.SelectedItem = tp
        tp.Content.focus()

        currentBaseEditor = host.Child

    End Sub

    Private Sub menuClicked(ByVal sender As Object, ByVal e As RoutedEventArgs)

        loadReport(DirectCast(sender, MenuItem).Header)
    End Sub

#End Region

    Private Sub mainRibbon_SelectedTabChanged(ByVal sender As System.Object, ByVal e As System.Windows.DependencyPropertyChangedEventArgs)
        If mainRibbon.SelectedTab.Label = "Template Editor" Then
            Me.reportsGrid.Visibility = Windows.Visibility.Collapsed
            Me.workSpaceGrid.Visibility = Windows.Visibility.Visible

        ElseIf mainRibbon.SelectedTab.Label = "Reports" Then
            Me.workSpaceGrid.Visibility = Windows.Visibility.Collapsed
            Me.reportsGrid.Visibility = Windows.Visibility.Visible

        End If
    End Sub


    Private Sub cmdInsertField_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Dim col As MetaDataMember = Me.databaseExplorer.tvDatabaseSchema.SelectedItem
        'c.DeclaringType.Table   
        Dim fieldName As String = String.Format("{0}.{1}", col.DeclaringType.Table.TableName, col.Name)

        fieldName = String.Format("{0}.{1}", col.DeclaringType.Name, col.Name)
        Dim fieldText As String = col.Name
        '        currentBaseEditor.InsertMergeField(fieldName, fieldText)
    End Sub

    Private Sub cmdPreviewDoc_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        'TODO add preview to ui
        If Me.cboWells.SelectedItem Is Nothing Then
            MessageBox.Show("No Well selected")
            Return
        End If
        Dim wellID As String = DirectCast(DirectCast(Me.cboWells.SelectedItem, RibbonComboBoxItem).Tag, Well_Table).Seq.ToString
        Me.currentBaseEditor.Merge(wellID)


        'Dim dt As DataTable = LocationDetails.GetLocationsDetailsView(wellID)
        'Me.currentBaseEditor.DoMerge(dt)



    End Sub

    Private Sub cmdInsertTable_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Dim selectedTableDefinitions As New ObservableCollection(Of TableDefinition)

        For Each td As TableDefinition In dgDatabaseItems.ItemsSource
            If td.Include = True Then
                selectedTableDefinitions.Add(td)
            End If
        Next
        If selectedTableDefinitions.Count = 0 Then
            MessageBox.Show("No columns have been selected")
            dgDatabaseItems.Focus()
            Return
        End If

        currentBaseEditor.insertTable(selectedTableDefinitions)
    End Sub

    Public Sub TreeViewItemSelected(ByVal sender As Object)
        'TODO change to datagrid
        Dim tv As TreeView = sender
        If Not tv.SelectedItem Is Nothing Then
            If TypeOf tv.SelectedItem Is MetaTable Then
                Dim tableDefnCol As New ObservableCollection(Of TableDefinition)
                Dim pos As Integer = 0
                For Each m As MetaDataMember In DirectCast(tv.SelectedItem, MetaTable).RowType.DataMembers
                    pos += 1
                    Dim td As New TableDefinition(pos, m)
                    tableDefnCol.Add(td)

                Next
                dgDatabaseItems.ItemsSource = tableDefnCol
                'dgDatabaseItems.ItemsSource = DirectCast(tv.SelectedItem, MetaTable).RowType.DataMembers
                'lvDatabaseItems.ItemsSource = DirectCast(tv.SelectedItem, MetaTable).RowType.DataMembers
            End If
        End If

    End Sub

    Private Sub cmdRevert_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.currentBaseEditor.RevertMerge()
    End Sub

    Private Sub CloseControlTab()
        If Not Me.templateTab.SelectedItem Is Nothing Then
            Me.currentBaseEditor.txControl.ResetContents()
            Me.currentBaseEditor.txControl = Nothing
            Me.currentBaseEditor.close()
            Me.currentBaseEditor = Nothing
            Me.templateTab.Items.Remove(Me.templateTab.SelectedItem)
        End If
    End Sub
End Class
