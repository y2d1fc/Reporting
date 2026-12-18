Option Strict Off

Imports AvalonDock
Imports Microsoft.Windows.Controls.Ribbon
Imports RWebObjects
Imports RWebReporting.State
Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports System.Data.Linq.Mapping
Imports System.Drawing.Text
Imports System.IO
Imports System.Windows.Forms
Imports System.Windows.Forms.Integration
Imports TXTextControl
Imports TXTextControl.DocumentServer.Fields
Imports RWebReporting.ViewModels.TemplateSelection



Partial Public Class RWebReportingWindow
    Implements IRWebReportingWindow

    Public Property Repository As DataRepository Implements IRWebReportingWindow.Repository
    Public ucDataItemSearchControl As ucDataObjectSearchControl
    Public ucItemDefinitionControl As ucDataExplorer
    Public Property FieldExplorer As ViewModels.FieldExplorer.FieldExplorerViewModel
    Public Property DataExplorer As ViewModels.DataExplorer.DataExplorerViewModel

    Private _currentWellDefintion As WellDefinition
    Private _firstCurrentWellDefintion As WellDefinition

    Public currentRWebUser As RWebUser
    Public ApplicationSettings As New UserSettingManager
    Private worker As BackgroundWorker

    Public DefaultDir As String
    Public WellTemplateDir As String
    Public MasterTemplateDir As String

    'Private livePreviewState As Boolean = False

    Public Property WorkingDGRDateParameter As DatasetParameter

    Public Shared ViewLoadParameterLastDGR As Boolean = False

    Private WithEvents editor As New TextUtility.ucBaseEditor

    'Private WithEvents EventRefreshCombo As New ViewModels.FieldExplorer.MergeCustomViewModel






    
    Public Sub New()
        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.
    End Sub

    Public Event CurrentEditorChanged(ByVal sender As Object, ByVal e As EventArgs) Implements IRWebReportingWindow.CurrentEditorChanged

    Public ReadOnly Property CurrentUOMType() As UnitConvertor.UnitMeasurmentType Implements IRWebReportingWindow.CurrentUOMType
        Get
            If cmdMetric.IsChecked Then
                Return UnitConvertor.UnitMeasurmentType.Metric
            ElseIf cmdImperial.IsChecked Then
                Return UnitConvertor.UnitMeasurmentType.Imperial
            ElseIf cmdCustom.IsChecked Then
                Return UnitConvertor.UnitMeasurmentType.Custom
            ElseIf cmdAPI.IsChecked Then
                Return UnitConvertor.UnitMeasurmentType.API
            End If
        End Get
    End Property

    Public Property CurrentWellDefinition() As WellDefinition
        Get
            Return _currentWellDefintion
        End Get
        Set(ByVal value As WellDefinition)
            _currentWellDefintion = value
            If Not value Is Nothing Then
                initialiseCurrentWell()
            End If
        End Set
    End Property

    Public Property FirstCurrentWellDefinition() As WellDefinition
        Get
            Return _firstCurrentWellDefintion
        End Get
        Set(ByVal value As WellDefinition)
            _firstcurrentWellDefintion = value
        End Set
    End Property

    Private ReadOnly Property UserIsAdministrator As Boolean
        Get
            Return currentRWebUser IsNot Nothing AndAlso currentRWebUser.UserSecurityLevel.Level = 1
        End Get
    End Property

    'Private Sub RWebReportingWindow_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Activated
    '    Me.NewReport(False)
    'End Sub

    Private Sub RWebReportingWindow_Closed(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Closed
        Me.Close()
        Application.Current.Shutdown()
    End Sub

    Private Sub RWebReportingWindow_Closing(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Me.Closing

        'YFC 20121113
        Dim editor As TextUtility.ucBaseEditor = Nothing
        If Me.documentsHost.Items.Count > 0 Then
            For intI As Integer = 0 To Me.documentsHost.Items.Count - 1
                Dim dc As DocumentContent = documentsHost.Items(intI)
                Dim host As WindowsFormsHost = dc.Content
                editor = host.Child

                dc.Focus()

                
                If Not editor Is Nothing Then

                    If editor.FileManager.DocumentDirty Then

                        Select Case System.Windows.MessageBox.Show("Save changes " & dc.Title & " ?", "", MessageBoxButton.YesNoCancel, MessageBoxImage.Question)

                            Case MessageBoxResult.Cancel
                                e.Cancel = True
                            Case MessageBoxResult.Yes
                                If Not String.IsNullOrEmpty(editor.FileManager.DocumentFileName) Then
                                    editor.Save()
                                Else
                                    'all templates are saved to known locations
                                    If editor.IsReportTemplate Then
                                        saveReportTemplate(editor, False)
                                    Else
                                        editor.Save()

                                    End If
                                End If

                        End Select

                    End If

                End If
            Next
        End If

    End Sub



    'Private Sub RWebReportingWindow_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles Me.Loaded
    '    'initialise the repository
    '    setUpDataRepository()

    '    'setup background worker
    '    worker = New BackgroundWorker()
    '    AddHandler worker.DoWork, AddressOf backgroundWellDataLoad
    '    AddHandler worker.RunWorkerCompleted, AddressOf backgroundWellDataLoadCompleted
    '    worker.WorkerSupportsCancellation = True

    '    Dim mainWindow As RWebReportingWindow = DirectCast(Application.Current.MainWindow, RWebReportingWindow)
    '    Me.txtVersion.Text = "Version " & System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString

    '    'show login
    '    If validUser() Then

    '        Repository.InitialiseRepository(currentRWebUser)

    '        'LoadMostRecentFiles()
    '        updateStatusBar()
    '        setUpDataExplorer()
    '        setUpFieldExplorer()

    '        'load the last well
    '        If Not String.IsNullOrEmpty(My.Settings.LastWellID) AndAlso Not String.IsNullOrEmpty(My.Settings.LastHoleID) Then
    '            Dim lastWellDefn As WellDefinition = Repository.GetWellDefinition(My.Settings.LastWellID, My.Settings.LastHoleID)

    '            If Not lastWellDefn Is Nothing Then
    '                CurrentWellDefinition = lastWellDefn
    '                wellSelectionChanged()
    '            End If
    '        End If

    '        'By default set the template folder to ProgramFiles\RWeb\Reports

    '        Dim um As New UserSettingManager
    '        If String.IsNullOrEmpty(My.Settings.TemplateRootDirectory) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplateRootDirectory) Then

    '            Dim defaultPath As String = System.Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) & "\RWeb5\Reports"

    '            If Not um.SetRootTemplateFolderLocation(defaultPath) Then
    '                Application.Current.Shutdown()
    '            End If
    '        Else
    '            um.SetupTemplateDirectories()
    '        End If
    '    Else
    '        Application.Current.Shutdown()
    '    End If

    '    Me.dockManager.ToggleAutoHide(Me.dpWellExplorer)
    '    Me.dockManager.ToggleAutoHide(Me.dpFieldExplorer)
    '    Me.dockManager.ToggleAutoHide(Me.dpDataExplorer)

    'End Sub



    Private objTemplateManager As TemplateManager
    'Public WithEvents mainWindow As RWebReportingWindow
    
    'Public Event RefreshDataCombo(ByRef e As ExecutedRoutedEventArgs)

    'Protected Sub OnRefreshDataCombo(ByRef e As ExecutedRoutedEventArgs)
    '    RaiseEvent RefreshDataCombo(e)
    'End Sub

    

    Private TemplateDirectoryName As String = "WellReports"

    Private Sub RWebReportingWindow_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles Me.Loaded
        'initialise the repository
        Me.MaxHeight = SystemParameters.MaximizedPrimaryScreenHeight

        'selalu di top YFC
        Me.Topmost = False


        setUpDataRepository()

        ''YFC 20121113
        'AddHandler Me.Closed, AddressOf RWebReportingWindow_Closed


        'Diremark YFC 20151006, Tujuan Agar saat load awal tidak populate data
        'setup background worker
        worker = New BackgroundWorker()
        AddHandler worker.DoWork, AddressOf backgroundWellDataLoad
        AddHandler worker.RunWorkerCompleted, AddressOf backgroundWellDataLoadCompleted
        worker.WorkerSupportsCancellation = True

        Dim mainWindow As RWebReportingWindow = DirectCast(Application.Current.MainWindow, RWebReportingWindow)
        'mainWindow = DirectCast(Application.Current.MainWindow, RWebReportingWindow)
        Me.txtVersion.Text = "Version " & System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString

        'show login
        If validUser() Then

            'Repository.CategoryTemplate = My.Settings.CategoryTemplate
            Repository.InitialiseRepository(currentRWebUser)



            'LoadMostRecentFiles()
            updateStatusBar()
            setUpDataExplorer()
            setUpFieldExplorer()

            'load the last well
            If Not String.IsNullOrEmpty(My.Settings.LastWellID) AndAlso Not String.IsNullOrEmpty(My.Settings.LastHoleID) Then
                Dim lastWellDefn As WellDefinition = Repository.GetWellDefinition(My.Settings.LastWellID, My.Settings.LastHoleID)

                If Not lastWellDefn Is Nothing Then
                    FirstCurrentWellDefinition = lastWellDefn
                    CurrentWellDefinition = FirstCurrentWellDefinition 'lastWellDefn
                    'wellSelectionChanged()
                End If
            End If

            'By default set the template folder to ProgramFiles\RWeb\Reports
            '=================================================================================================
            'Ini di remark karena seharusnya ambil dari default saat di installer AppDataXXXXX
            '=================================================================================================

            'Jika tidak ada folder reporting.config maka harus di create folder tersebut
            Dim configFilePath As String
            Dim sDBPath As String
            configFilePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), FileHandler.RWeb6SettingFolderName, FileHandler.ReportingSettingFileName) 'System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "RWEB6", "Reporting.config")
            If Not System.IO.File.Exists(configFilePath) Then

                'System.IO.File.Create(configFilePath)

                sDBPath = UserSettingManager.GetPathReportingInRweb6Adtg()
                UserSettingManager.GetSavePathReportingConfig(configFilePath, sDBPath, TemplateDirectoryName)
            End If

            Dim um As New UserSettingManager
            If String.IsNullOrEmpty(My.Settings.TemplateRootDirectory) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplateRootDirectory) Then
                '-----------------------------------------------------------------------------------------------------
                'Add YFC 20241213 Template Root Directory dengan default path reporting in RWEB5
                '-----------------------------------------------------------------------------------------------------
                
                Dim defaultPath As String = UserSettingManager.GetPathReportingInRweb6Adtg() 'System.Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) & "\RWeb5\Reports"
                My.Settings.TemplateRootDirectory = defaultPath
                um.SetupTemplateDirectories()
                '-----------------------------------------------------------------------------------------------------

                '------------------------------------------------------------------------------------------------------
                'Remark Tidak Muncul Lagi Form Dialog Penentuan Path Reporting (Dibuat Default Setting RWEB5)
                '------------------------------------------------------------------------------------------------------
                'If Not um.SetRootTemplateFolderLocation(defaultPath) Then
                '    Application.Current.Shutdown()
                'End If
                '------------------------------------------------------------------------------------------------------
            Else
                um.SetupTemplateDirectories()
            End If
            '=================================================================================================

            'Load all templates
            Dim objTemplateManager As TemplateManager = TemplateManager.Instance
            '_TemplateCollection = TemplateManager.Instance.GetMasterTemplates()
            '_TemplateCollectionDGR = TemplateManager.Instance.GetMasterDgrTemplates()
            '_ReportCollection = TemplateManager.Instance.GetReportTemplates()
            '_ReportCollectionDGR = TemplateManager.Instance.GetReportDgrTemplates()



        Else
            Application.Current.Shutdown()
        End If

        AddHandler Repository.ClassError, AddressOf Repository_ClassError   'ARS-20121008
        'AddHandler EventRefreshCombo.RefreshCombo, AddressOf RWebReportingWindow_RefreshCombo


        Me.dockManager.ToggleAutoHide(Me.dpWellExplorer)
        Me.dockManager.ToggleAutoHide(Me.dpFieldExplorer)
        Me.dockManager.ToggleAutoHide(Me.dpDataExplorer)

        'MessageBox.Show(CurrentWellDefinition.HoleId.ToString())

        'Me.Close()
        'Application.Current.Shutdown()
    End Sub

    Private Function validUser() As Boolean
        Dim login As New LoginWindow

        If My.Settings.CommandLineStart Then
            If login.SetCurrentUser() Then
                Return True
            End If
        End If


        If login.ShowDialog = True Then
            Return True
        Else
            Return False
        End If
    End Function

    Private Sub updateStatusBar()
        '===========================================================================================
        'Update Encrypt Database Connection (YFC)
        '===========================================================================================
        Dim cripto As New TextUtility.Cryptograph
        Dim lastConnectionStringUsedDesc = cripto.Decrypt(My.Settings.LastConnectionStringUsed)
        '===========================================================================================
        Dim databaseString() = lastConnectionStringUsedDesc.Split(";")
        Me.txtDBConnection.Text = String.Format("{0}  {1}", databaseString(0), databaseString(1))

        'Dim databaseString() = My.Settings.LastConnectionStringUsed.Split(";")
        'Me.txtDBConnection.Text = String.Format("{0}  {1}", databaseString(0), databaseString(1))

    End Sub
    Private Sub setUpDataRepository()
        '===========================================================================================
        'Update Encrypt Database Connection (YFC)
        '===========================================================================================
        Dim cripto As New TextUtility.Cryptograph
        Dim lastConnectionStringUsedDesc = cripto.Decrypt(My.Settings.LastConnectionStringUsed)
        '===========================================================================================

        Repository = New DataRepository(lastConnectionStringUsedDesc)
        'Repository = New DataRepository(My.Settings.LastConnectionStringUsed)
    End Sub



    Private Sub initialiseCurrentWell()
        txtCurrentWell.Text = String.Format("Well: {0}", CurrentWellDefinition.WellName)
    End Sub

    Private Sub SetCurrentMeasurementType(ByVal forUOMType As UnitConvertor.UnitMeasurmentType)
        Dim cmd As RoutedCommand
        Select Case forUOMType
            Case UnitConvertor.UnitMeasurmentType.Custom
                cmd = Me.mainRibbon.TryFindResource("CustomCommand")
                cmd.Execute(Nothing, Me)
            Case UnitConvertor.UnitMeasurmentType.Imperial
                cmd = Me.mainRibbon.TryFindResource("ImperialCommand")
                cmd.Execute(Nothing, Me)
            Case UnitConvertor.UnitMeasurmentType.Metric
                cmd = Me.mainRibbon.TryFindResource("MetricCommand")
                cmd.Execute(Nothing, Me)
            Case UnitConvertor.UnitMeasurmentType.API
                cmd = Me.mainRibbon.TryFindResource("APICommand")
                cmd.Execute(Nothing, Me)
        End Select
    End Sub


    Private Sub wellSelectionChanged()
        If Me.CurrentWellDefinition IsNot Nothing Then
            My.Settings.LastWellID = CurrentWellDefinition.WellId
            My.Settings.LastHoleID = CurrentWellDefinition.HoleId
            'Add YFC 20120721
            My.Settings.LastDGRDate = CurrentWellDefinition.DGRDate
            My.Settings.LastDGRDateKey = CurrentWellDefinition.DGRDateKey 'YFC 20130107 

            My.Settings.LastQueryLessonLearned = CurrentWellDefinition.QueryLessonLearned 'YFC 20130522
            'My.Settings.LastReportVersion = CurrentWellDefinition.ReportVersion 'YFC 20130522

            My.Settings.Save()

            ucDataItemSearchControl.progressGrid.Visibility = Windows.Visibility.Visible
            Repository.DataObjectList.Clear()
            Repository.DataObjectList = New ObservableCollection(Of Object)
            'build a well object then pass to repository

            'YFC 20150311
            If worker IsNot Nothing Then
                If Not worker.IsBusy Then
                    worker.RunWorkerAsync(Repository)
                End If
            End If
        Else
            txtCurrentWell.Text = String.Empty
            CurrentWellDefinition = Nothing
        End If
    End Sub

    Public LoadingDatabase As Boolean = False
    'Public LoadingAwal As Boolean = True

    Private Sub backgroundWellDataLoad(ByVal sender As Object, ByVal e As System.ComponentModel.DoWorkEventArgs)
        'YFC 20151006
        'If Not LoadingAwal Then
        LoadingDatabase = True
        Dim rep As DataRepository = e.Argument


        rep.PopulateCategories(CurrentWellDefinition, True)
        'End If
    End Sub

    Private Sub backgroundWellDataLoadCompleted(ByVal sender As Object, ByVal e As System.ComponentModel.RunWorkerCompletedEventArgs)
        'YFC 20151006
        'If Not LoadingAwal Then
        refreshSearchControl()
        LoadingDatabase = False
        ucDataItemSearchControl.progressGrid.Visibility = Windows.Visibility.Collapsed
        'SyncDocumentToWellObject() '//ARS-20120210
        'End If
    End Sub

    'Private Sub SyncDocumentToWellObject(ByRef editor As ucBaseEditor)
    '    If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing AndAlso editor.IsReportTemplate Then
    '        'Ensure document state is kept in sybc with current well definition
    '        If Me.CurrentWellDefinition IsNot Nothing Then
    '            editor.DocumentWellDefinition = CurrentWellDefinition
    '            editor.TemplateState.MainDocumentState.WellId = CurrentWellDefinition.WellId
    '            editor.TemplateState.MainDocumentState.HoleID = CurrentWellDefinition.HoleId
    '        End If

    '        editor.UpdateDataParametersForCurrentWell()     '//disini parameter jadi 0
    '    End If

    '    If Repository.CurrentWell.DGRCategory.DatasetParameterList IsNot Nothing Then
    '        Me.UpdateDataExplorerParameters()
    '    End If

    '    If editor IsNot Nothing Then
    '        If editor.TemplateState IsNot Nothing Then
    '            If editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template Then
    '                Me.SyncDgrTemplate(editor)
    '            ElseIf editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate Then
    '                Me.SyncDgrMasterTemplate(editor)
    '            End If

    '        End If
    '    End If
    'End Sub

    'Private Sub SyncDocumentToWellObject()
    '    Dim editor As ucBaseEditor = Nothing 'Me.GetCurrentEditor()
    '    editor = Me.GetCurrentEditor()

    '    If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing AndAlso editor.IsReportTemplate Then
    '        'Ensure document state is kept in sybc with current well definition
    '        If Me.CurrentWellDefinition IsNot Nothing Then
    '            editor.DocumentWellDefinition = CurrentWellDefinition
    '            editor.TemplateState.MainDocumentState.WellId = CurrentWellDefinition.WellId
    '            editor.TemplateState.MainDocumentState.HoleID = CurrentWellDefinition.HoleId
    '            'Add YFC 20120721
    '            If editor.TemplateState.MainDocumentState.DGRTemplate And editor.TemplateState.MainDocumentState.DocType <> ucBaseEditor.DocumentType.MasterTemplate Then
    '                CurrentWellDefinition.DGRDate = editor.TemplateState.MainDocumentState.DGRDate
    '                editor.TemplateState.MainDocumentState.DGRDate = CurrentWellDefinition.DGRDate
    '            Else
    '                editor.TemplateState.MainDocumentState.DGRDate = Nothing
    '            End If


    '        End If

    '        editor.UpdateDataParametersForCurrentWell()     '//disini parameter jadi 0
    '    End If

    '    If Repository.CurrentWell.DGRCategory.DatasetParameterList IsNot Nothing Then
    '        Me.UpdateDataExplorerParameters()
    '    End If

    '    If editor IsNot Nothing Then
    '        If editor.TemplateState IsNot Nothing Then
    '            If editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template Then
    '                Me.SyncDgrTemplate(editor)
    '            ElseIf editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate Then
    '                Me.SyncDgrMasterTemplate(editor)
    '            End If

    '        End If
    '    End If
    'End Sub

    Private Sub SyncDocumentToWellObject()
        Try
            Dim editor As ucBaseEditor = Nothing 'Me.GetCurrentEditor()
            editor = Me.GetCurrentEditor()

            If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing AndAlso editor.IsReportTemplate Then
                'Ensure document state is kept in sybc with current well definition
                If Me.CurrentWellDefinition IsNot Nothing Then
                    editor.DocumentWellDefinition = CurrentWellDefinition
                    editor.TemplateState.MainDocumentState.WellId = CurrentWellDefinition.WellId
                    editor.TemplateState.MainDocumentState.HoleID = CurrentWellDefinition.HoleId

                    editor.TemplateState.MainDocumentState.HoleIDMulti = CurrentWellDefinition.HoleIdMulti

                    'editor.TemplateState.MainDocumentState.ReportVersion = CurrentWellDefinition.ReportVersion 'YFC 20130522
                    editor.TemplateState.MainDocumentState.QueryLessonLearned = CurrentWellDefinition.QueryLessonLearned 'YFC 20130522

                    'Add YFC 20120721
                    If editor.TemplateState.MainDocumentState.DGRTemplate And editor.TemplateState.MainDocumentState.DocType <> ucBaseEditor.DocumentType.MasterTemplate Then
                        'CurrentWellDefinition.DGRDate = editor.TemplateState.MainDocumentState.DGRDate
                        editor.TemplateState.MainDocumentState.DGRDate = CurrentWellDefinition.DGRDate

                        editor.TemplateState.MainDocumentState.DGRDateKey = CurrentWellDefinition.DGRDateKey 'YFC 20130107

                        'If editor.TemplateState.MainDocumentState.DGRDateKey IsNot Nothing Then
                        '    CurrentWellDefinition.DGRDateKey = editor.TemplateState.MainDocumentState.DGRDateKey 'YFC 20130107
                        '    editor.TemplateState.MainDocumentState.DGRDateKey = CurrentWellDefinition.DGRDateKey 'YFC 20130107
                        'Else
                        '    editor.TemplateState.MainDocumentState.DGRDateKey = CurrentWellDefinition.DGRDateKey 'YFC 20130107
                        'End If


                    Else
                        editor.TemplateState.MainDocumentState.DGRDate = Nothing 'YFC 20130107
                        editor.TemplateState.MainDocumentState.DGRDateKey = Nothing 'YFC 20130107
                        'CurrentWellDefinition.DGRDate = Nothing 'YFC 20130107
                        'CurrentWellDefinition.DGRDateKey = Nothing 'YFC 20130107
                    End If


                End If

                editor.UpdateDataParametersForCurrentWell()     '//disini parameter jadi 0
            End If

            If Repository.CurrentWell.DGRCategory IsNot Nothing Then    'ARS-20121008
                If Repository.CurrentWell.DGRCategory.DatasetParameterList IsNot Nothing Then
                    Me.UpdateDataExplorerParameters()
                End If
            End If

            If editor IsNot Nothing Then
                If editor.TemplateState IsNot Nothing Then
                    If editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template Then
                        Me.SyncDgrTemplate(editor)
                    ElseIf editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate Then
                        Me.SyncDgrMasterTemplate(editor)
                    End If

                End If
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub UpdateDataExplorerParameters()
        Try
            Me.DataExplorer.Parameters = New ObservableCollection(Of DatasetParameter)(Repository.CurrentWell.DGRCategory.DatasetParameterList)
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub SyncDgrTemplate(ByVal editor As ucBaseEditor)
        Try
            Dim intCountMergeTableList As Integer = 0
            Dim intCountDeleteTableList As Integer = 0

            If editor.DefaultDGRParameter Is Nothing Then
                Me.SyncDgrTemplateWhenDefaultDgrParameterNull(editor)
            Else
                Me.SyncDgrTemplateWhenDefaultDgrParameterNotNull(editor)
            End If

            If editor.DefaultDGRHide IsNot Nothing Then
                Me.HideDGRProperty(editor)
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
        
    End Sub

    Private Sub clearTXControl(ByVal editor As ucBaseEditor, ByVal length As Integer)
        editor.txControl.Selection.Start = editor.txControl.Selection.Start
        editor.txControl.Selection.Length = length
        editor.txControl.Focus()
        editor.txControl.Clear()
    End Sub

    Private Sub HideDGRProperty(ByVal editor As ucBaseEditor)
        'YFC 20130106
        
        ''Fluorescence Section
        If editor.DefaultDGRHide.HideDGR_FS Then
            'Hide Label Header
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Fluorescence_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "DGRHydrocarbonFluorescence" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Mudlogging Section
        If editor.DefaultDGRHide.HideDGR_MS Then
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Mudloging_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Mud_Logging_Equipment" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Sampling Section
        If editor.DefaultDGRHide.HideDGR_SS Then
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Sampling_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Sample_Quality" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Gas Section
        If editor.DefaultDGRHide.HideDGR_GS Then
            'Hide Label Header
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Gas_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "DGRGasSummary" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If



        ''Lithology Section
        If editor.DefaultDGRHide.HideDGR_LS Then
            'Hide Label Header
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Lithology_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "DGRLithologyIntervals" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Wireline Section
        If editor.DefaultDGRHide.HideDGR_WS Then
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Wireline_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            'For Each mt As MergeTable In editor.MergeTableList
            '    If mt.DataTableName = "DGROperationsSummary" Then
            '        editor.LocateTable(mt)
            '        editor.DeleteTable(mt)
            '        Exit For
            '    End If
            'Next

            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Wireline" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Fm Pressure Section
        If editor.DefaultDGRHide.HideDGR_FPS Then
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Fm_Pressure_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Formation_Pressure_Estimation" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Formation Tops Section
        If editor.DefaultDGRHide.HideDGR_FTS Then
            'Hide Label Header
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Formation_Tops_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "FormationTops" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "FormationTopsDefined" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "FormationTopsFiltered" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If


        ''Remarks Section
        If editor.DefaultDGRHide.HideDGR_RS Then
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Remarks_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Remarks" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If


        ''MWD Section
        If editor.DefaultDGRHide.HideDGR_MWDS Then
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "MWD_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "MWD" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Calcimetry Section
        If editor.DefaultDGRHide.HideDGR_CS Then
            'Hide Label Header
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Calcimetry_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "DGRCalcimetry" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        ''Survey
        If editor.DefaultDGRHide.HideDGR_S Then
            'Hide Label Header
            For Each mt As MergeFieldItem In editor.FieldsCollection
                If mt.FieldName = "Survey_Label" Then
                    editor.Locate(mt.FieldId)
                    editor.DeleteMergeField(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next

            For Each mt As MergeTable In editor.MergeTableList
                If mt.DataTableName = "DGRLast5Survey" Then
                    editor.LocateTable(mt)
                    editor.DeleteTable(mt)
                    clearTXControl(editor, 1)
                    Exit For
                End If
            Next
        End If

        



    End Sub

    'Public Sub HapusTableIfEmptyData(ByVal editor As ucBaseEditor)
    '    If editor.DefaultDGRHide.HideDGR_GS Then
    '        For Each mt As MergeTable In editor.MergeTableList
    '            If mt.DataTableName = "DGRGasSummary" Then
    '                editor.LocateTable(mt)
    '                editor.DeleteTable(mt)
    '                Exit For
    '            End If
    '        Next
    '    End If
    'End Sub

    Private Sub SyncDgrTemplateWhenDefaultDgrParameterNull(ByVal editor As ucBaseEditor)
        Dim cat = Me.Repository.CurrentWell.DGRCategory


        If cat IsNot Nothing Then
            If cat.DatasetParameterList.Any() Then

                Dim selectedParameter = Me.GetDgrSelectionWindowResult(cat, Me.Repository.CurrentWell)

                If selectedParameter IsNot Nothing Then
                    editor.DefaultDGRParameter = selectedParameter

                    For Each dp As DatasetParameter In cat.DatasetParameterList
                        dp.Include = (dp.ParameterKey = editor.DefaultDGRParameter.ParameterKey)
                    Next

                    Me.TrySendUpdateParametersMessage(cat, cat.DatasetParameterList)

                    Me.DataExplorer.IsDgrEnabled = False
                    Me.txtDGRDate.Text = "DGR: " & editor.DefaultDGRParameter.ParameterDescription
                    Me.sbiDGRDate.Visibility = Windows.Visibility.Visible
                    If editor.DefaultDGRParameter IsNot Nothing Then
                        Me.DataExplorer.SelectedParameter = editor.DefaultDGRParameter
                    End If
                Else
                    If documentsHost IsNot Nothing Then
                        documentsHost.RemoveContent(documentsHost.Items.Count - 1)
                    End If
                End If
            End If

        End If
    End Sub

    Private Function GetDgrSelectionWindowResult(ByVal cat As ReportCategory, Optional ByVal currentWell As RWebObjects.WellObject = Nothing) As DatasetParameter
        Dim win As New DGRSelectionWindow() With {.Owner = Application.Current.MainWindow}

        'Update YFC 20120724 (hide windows dialog parameter)
        win.dgrListBox.ItemsSource = cat.DatasetParameterList
        'win.dgrListBox.SelectedItem = cat.DatasetParameterList.LastOrDefault()
        If Not currentWell.WellDefn.DGRDate Is Nothing Then
            Dim intIndex As Integer = 0
            Dim Description As Object = Nothing
            For i As Integer = 0 To win.dgrListBox.Items.Count - 1
                If win.dgrListBox.Items(i).ParameterDescription.ToString.Trim = currentWell.WellDefn.DGRDate.Trim Then
                    intIndex = i
                    Description = win.dgrListBox.Items(i)
                    Exit For
                End If
            Next
            win.dgrListBox.SelectedItem = Description

            Return win.dgrListBox.SelectedItem
        Else
            win.dgrListBox.SelectedItem = cat.DatasetParameterList.LastOrDefault()

            win.dgrListBox.ScrollIntoView(win.dgrListBox.SelectedItem)
            win.dgrListBox.Focus()

            If win.ShowDialog() Then
                Return win.dgrListBox.SelectedItem
            Else
                Return Nothing
            End If
        End If


        'win.dgrListBox.ScrollIntoView(win.dgrListBox.SelectedItem)
        'win.dgrListBox.Focus()

        'If win.ShowDialog() Then
        '    Return win.dgrListBox.SelectedItem
        'Else
        '    Return Nothing
        'End If
    End Function

    Private Sub SyncDgrTemplateWhenDefaultDgrParameterNotNull(ByVal editor As ucBaseEditor)
        Me.DataExplorer.IsDgrEnabled = False
        Me.txtDGRDate.Text = "DGR: " & editor.DefaultDGRParameter.ParameterDescription
        Me.sbiDGRDate.Visibility = Windows.Visibility.Visible

        For Each dp As DatasetParameter In Repository.CurrentWell.DGRCategory.DatasetParameterList
            dp.Include = (dp.ParameterKey = editor.DefaultDGRParameter.ParameterKey)
        Next

        Me.DataExplorer.SelectedParameter = editor.DefaultDGRParameter

        Me.TrySendUpdateParametersMessage(Repository.CurrentWell.DGRCategory, Repository.CurrentWell.DGRCategory.DatasetParameterList)
    End Sub

    Private Sub SyncDgrMasterTemplate(ByVal editor As ucBaseEditor)
        Try
            If WorkingDGRDateParameter IsNot Nothing Then
                Dim updateParameters As Boolean = False
                If Me.DataExplorer.Parameters IsNot Nothing Then

                    Dim matchingParameter = Aggregate dp In Me.DataExplorer.Parameters
                                            Where dp.ParameterKey = WorkingDGRDateParameter.ParameterKey
                                            Into FirstOrDefault()

                    If matchingParameter IsNot Nothing Then
                        Me.DataExplorer.SelectedParameter = matchingParameter

                        Me.TrySendUpdateParametersMessage(Repository.CurrentWell.DGRCategory, Repository.CurrentWell.DGRCategory.DatasetParameterList)
                    End If
                End If
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub TrySendUpdateParametersMessage(ByVal selectedCategory As ReportCategory, ByVal parameterList As List(Of DatasetParameter))
        Try
            If parameterList IsNot Nothing Then
                Dim msg = New UpdateParametersMessage() With {.SelectedCategory = selectedCategory,
                                                              .ParameterList = parameterList}
                RWebReportingWindow.UpdateDocumentParametersCommand.Execute(msg, Application.Current.MainWindow)
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try        
    End Sub

    Private Sub refreshSearchControl()
        ucDataItemSearchControl.tvDatasets.ItemsSource = Repository.CurrentWell.CategoryList
        ucDataItemSearchControl.lbDatabaseObjects.ItemsSource = Repository.DataObjectList
        'load data items into the ucDataItemSearchControl
        ucDataItemSearchControl.SetUpDataObjectList()
        Me.DataExplorer.ClearParameterList()
    End Sub

    Private Sub setUpDataExplorer()
        'initialise the data item search control
        ucDataItemSearchControl = New ucDataObjectSearchControl
        Me.dcWellExplorer.Content = ucDataItemSearchControl

        Me.DataExplorer = New ViewModels.DataExplorer.DataExplorerViewModel(Me)
        ucItemDefinitionControl = New ucDataExplorer(Me.DataExplorer)
        Me.dcDataExplorer.Content = ucItemDefinitionControl
    End Sub

    
    Private Sub setUpFieldExplorer()


        Me.FieldExplorer = New ViewModels.FieldExplorer.FieldExplorerViewModel(Me)
        Me.dcFieldExplorer.Content = New ucFieldExplorer(Me.FieldExplorer)
    End Sub



#Region "Application Commands"

    Private Sub ExitApplicationCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.Close()
        Application.Current.Shutdown()
    End Sub

    Private Sub ExitApplicationCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub ApplicationOptionsCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        showOptionsWindow1()
    End Sub

    Private Sub ApplicationOptionsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        If Not currentRWebUser Is Nothing Then
            If currentRWebUser.UserSecurityLevel.Level = 1 Then
                e.CanExecute = True
            Else
                e.CanExecute = False
            End If
        Else
            e.CanExecute = False
        End If
    End Sub
#End Region

    Private Sub NewReport(ByVal isDgr As Boolean)
        Try
            
            Dim selection = Me.SelectTemplateAndWell(isDgr)
            If selection Is Nothing Then
                Exit Sub
            End If

            Mouse.OverrideCursor = Input.Cursors.Wait 'YFC Awal Cursor Wait

            Dim wellDefinition = selection.WellDefinition

            selection.WellDefinition.HoleIdMulti = New ObservableCollection(Of String)
            selection.WellDefinition.WellNameMulti = New ObservableCollection(Of String)
            'selection.WellDefinition.FirstParameterMultiWell = True 'Add YFC 20151008
            Dim idGUid As String = String.Empty
            For intI As Integer = 0 To selection.WellDefinitionMulti.Count - 1
                If idGUid <> selection.WellDefinitionMulti(intI).HoleId Then
                    idGUid = selection.WellDefinitionMulti(intI).HoleId

                    selection.WellDefinition.HoleIdMulti.Add(selection.WellDefinitionMulti(intI).HoleId)
                    selection.WellDefinition.WellNameMulti.Add(IIf(selection.WellDefinitionMulti(intI).WellType.ToUpper.Trim = "MAIN", selection.WellDefinitionMulti(intI).WellName, selection.WellDefinitionMulti(intI).WellType))
                End If
            Next

            'ARS-20120430
            'Me.CurrentWellDefinition = wellDefinition

            Me.LoadNewTemplate(ucBaseEditor.DocumentType.Template, wellDefinition, isDgr)

            Dim editor = Me.GetCurrentEditor()

            'Add YFC 20121108
            editor.FileManager.DocumentDirty = True
            editor.OpenFileStream(selection.TemplateFilename)

            'editor.Publish("docx", Me.Repository)

            'Add YFC 20130524
            If editor.TemplateState.SavedInVersion <> System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString Then
                Mouse.OverrideCursor = Input.Cursors.Arrow 'YFC Akhir Cursor Wait
                If MsgBox("You are attempting to load a template created by different version of R-WEB Reporting." & vbCrLf & "Please contact R-WEB support if you can not preview or publish the report. " & vbCrLf & "Report Version is " & editor.TemplateState.SavedInVersion & ".", MsgBoxStyle.OkCancel, "Confirmation") = vbCancel Then
                    Dim dc As DocumentContent = documentsHost.SelectedItem
                    dc.Close()
                    Exit Sub
                End If
                Mouse.OverrideCursor = Input.Cursors.Wait 'YFC Awal Cursor Wait
            End If

            Me.SetCurrentMeasurementType(wellDefinition.WellUomType)
            editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template
            editor.TemplateState.MainDocumentState.DGRTemplate = isDgr

            If isDgr Then
                editor.DefaultDGRParameter = selection.DgrParameter

                'YFC 20130104
                editor.DefaultDGRHide = selection.DgrHide
            End If

            'YFC Remark Sementara
            editor.ForceRechooseParameters()
            refreshSearchControl() 'Add YFC Untuk Refresh Field Definition

            'editor.UpdateDataParametersForCurrentWell()

            Me.SyncDocumentToWellObject()       '//setelah lewat sini, parameter jadi 0


            ''//ARS-20120210
            'If Me.CurrentWellDefinition IsNot Nothing Then
            '    Me.wellSelectionChanged()
            'End If

            Me.RefreshDocumentsContainer()


            '//disini sdh ada parameter di doc pane (new well report)
            '//tapi di editor parameter 0
            RaiseEvent CurrentEditorChanged(Me, EventArgs.Empty)
            If My.Settings.AutomaticLivePreview Then
                Me.QueueChangeLivePreview(editor, True)
            End If

        Catch ex As Exception
            'Logger.Log(ex)
            'MsgBox(String.Format("Could not create new report: {0}", ex.Message))

            MessageLogger(ex, documentsHost)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If documentsHost.SelectedItem IsNot Nothing Then
            '    documentsHost.RemoveContent(documentsHost.SelectedIndex)
            'End If

            'Windows.MessageBox.Show("Failed to generate template, please see reporting log file.", "R-Web Reporting")

        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow 'YFC Akhir Cursor Wait
        End Try
    End Sub


    'YFC 20150310 -- Tested Report
    Public Sub NewReport()
        Try
            Me.NewReportTest()

            'If Not My.Settings.GeominType = "Report" Then
            '    Me.NewReportTest()
            'Else
            '    Me.NewReport(False)
            'End If


        Catch ex As Exception
            'Logger.Log(ex)
            'MsgBox(String.Format("Could not create new report: {0}", ex.Message))

            MessageLogger(ex, documentsHost)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If documentsHost.SelectedItem IsNot Nothing Then
            '    documentsHost.RemoveContent(documentsHost.SelectedIndex)
            'End If
            'Windows.MessageBox.Show("Failed to generate template, please see reporting log file.", "R-Web Reporting")

        End Try
    End Sub

    Public Sub NewReportDefaultRweb5()
        Try
            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

            Dim selection As Object
            Dim folder = My.Settings.DefaultTemplatesFolderLocation
            Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, False, Me.CurrentWellDefinition)

            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

            selection = New TemplateAndWellSelection(model)

            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1


            If selection Is Nothing Then
                Exit Sub
            End If

            Dim editor As ucBaseEditor

            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

            Dim templateDocumentState As TemplateFileState = New TemplateFileState
            templateDocumentState.MainDocumentState = New DocumentState(ucBaseEditor.DocumentType.Template, selection.WellDefinition, False)
            editor = New TextUtility.ucBaseEditor(templateDocumentState, selection.WellDefinition)

            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

            editor.NewFile()
            editor.OpenFileStream(selection.TemplateFilename)

            DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

            editor.PublishTest(Me.Repository)

        Catch ex As Exception

            MessageLogger(ex, documentsHost)
        End Try
    End Sub

    Private Sub NewReportTest()
        Try
            Dim selection = Me.SelectTemplateAndWellTest()
            If selection Is Nothing Then
                Exit Sub
            End If

            Dim editor As ucBaseEditor

            If My.Settings.GeominType = "Report" Then
                Dim wellDefinition = selection.WellDefinition

                selection.WellDefinition.HoleIdMulti = New ObservableCollection(Of String)
                selection.WellDefinition.WellNameMulti = New ObservableCollection(Of String)
                Dim idGuid As String = String.Empty
                For intI As Integer = 0 To selection.WellDefinitionMulti.Count - 1
                    If idGuid <> selection.WellDefinitionMulti(intI).HoleId Then
                        idGuid = selection.WellDefinitionMulti(intI).HoleId
                        selection.WellDefinition.HoleIdMulti.Add(selection.WellDefinitionMulti(intI).HoleId)
                        selection.WellDefinition.WellNameMulti.Add(IIf(selection.WellDefinitionMulti(intI).WellType.ToUpper.Trim = "MAIN", selection.WellDefinitionMulti(intI).WellName, selection.WellDefinitionMulti(intI).WellType))
                    End If
                    
                Next

                Me.LoadNewTemplate(ucBaseEditor.DocumentType.Template, wellDefinition, False)
                editor = Me.GetCurrentEditor()

                'Add YFC 20121108
                editor.FileManager.DocumentDirty = True
                editor.OpenFileStream(selection.TemplateFilename)

                'Add YFC 20130524
                If editor.TemplateState.SavedInVersion <> System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString Then
                    If MsgBox("You are attempting to load a template created by different version of R-WEB Reporting." & vbCrLf & "Please contact R-WEB support if you can not preview or publish the report. " & vbCrLf & "Report Version is " & editor.TemplateState.SavedInVersion & ".", MsgBoxStyle.OkCancel, "Confirmation") = vbCancel Then
                        Dim dc As DocumentContent = documentsHost.SelectedItem
                        dc.Close()
                        Exit Sub
                    End If
                End If

                Me.SetCurrentMeasurementType(wellDefinition.WellUomType)
                editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template
                editor.TemplateState.MainDocumentState.DGRTemplate = False

                'YFC Remark Sementara
                'editor.ForceRechooseParameters()
                refreshSearchControl() 'Add YFC Untuk Refresh Field Definition

                Me.SyncDocumentToWellObject()       '//setelah lewat sini, parameter jadi 0


                ''//ARS-20120210
                'If Me.CurrentWellDefinition IsNot Nothing Then
                '    Me.wellSelectionChanged()
                'End If

                Me.RefreshDocumentsContainer()


                '//disini sdh ada parameter di doc pane (new well report)
                '//tapi di editor parameter 0
                RaiseEvent CurrentEditorChanged(Me, EventArgs.Empty)
                If My.Settings.AutomaticLivePreview Then
                    Me.QueueChangeLivePreview(editor, True)
                End If

            Else
                Dim templateDocumentState As TemplateFileState = New TemplateFileState
                templateDocumentState.MainDocumentState = New DocumentState(ucBaseEditor.DocumentType.Template, selection.WellDefinition, False)
                editor = New TextUtility.ucBaseEditor(templateDocumentState, selection.WellDefinition) ' New ucBaseEditor() ' Me.GetCurrentEditor() 'New ucBaseEditor() ' Me.GetCurrentEditor()

                'Add YFC 20121108
                'editor.FileManager.DocumentDirty = True
                editor.NewFile()
                editor.OpenFileStream(selection.TemplateFilename)
                editor.PublishTest(Me.Repository)
            End If


            ''Dim wellDefinition = selection.WellDefinition

            'selection.WellDefinition.HoleIdMulti = New ObservableCollection(Of String)
            'selection.WellDefinition.WellNameMulti = New ObservableCollection(Of String)
            'For intI As Integer = 0 To selection.WellDefinitionMulti.Count - 1
            '    selection.WellDefinition.HoleIdMulti.Add(selection.WellDefinitionMulti(intI).HoleId)
            '    selection.WellDefinition.WellNameMulti.Add(IIf(selection.WellDefinitionMulti(intI).WellType.ToUpper.Trim = "MAIN", selection.WellDefinitionMulti(intI).WellName, selection.WellDefinitionMulti(intI).WellType))
            'Next

            'Me.LoadNewTemplateTest(ucBaseEditor.DocumentType.Template, wellDefinition)

            'Dim templateDocumentState As TemplateFileState = New TemplateFileState
            'templateDocumentState.MainDocumentState = New DocumentState(ucBaseEditor.DocumentType.Template, selection.WellDefinition, False)
            'Dim editor As ucBaseEditor = New TextUtility.ucBaseEditor(templateDocumentState, selection.WellDefinition) ' New ucBaseEditor() ' Me.GetCurrentEditor() 'New ucBaseEditor() ' Me.GetCurrentEditor()

            ''Add YFC 20121108
            ''editor.FileManager.DocumentDirty = True
            'editor.NewFile()
            'editor.OpenFileStream(selection.TemplateFilename)
            'editor.PublishTest(Me.Repository)

            

            

            ''Add YFC 20130524
            'If editor.TemplateState.SavedInVersion <> System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString Then
            '    If MsgBox("You are attempting to load a template created by different version of R-WEB Reporting." & vbCrLf & "Please contact R-WEB support if you can not preview or publish the report. " & vbCrLf & "Report Version is " & editor.TemplateState.SavedInVersion & ".", MsgBoxStyle.OkCancel, "Confirmation") = vbCancel Then
            '        Dim dc As DocumentContent = documentsHost.SelectedItem
            '        dc.Close()
            '        Exit Sub
            '    End If
            'End If

            'Me.SetCurrentMeasurementType(wellDefinition.WellUomType)
            'editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template
            'editor.TemplateState.MainDocumentState.DGRTemplate = isDgr

            'If isDgr Then
            '    editor.DefaultDGRParameter = selection.DgrParameter

            '    'YFC 20130104
            '    editor.DefaultDGRHide = selection.DgrHide

            'End If

            'editor.ForceRechooseParameters()
            'Me.SyncDocumentToWellObject()       '//setelah lewat sini, parameter jadi 0


            ''//ARS-20120210
            'If Me.CurrentWellDefinition IsNot Nothing Then
            '    Me.wellSelectionChanged()
            'End If

            'Me.RefreshDocumentsContainer()


            ''//disini sdh ada parameter di doc pane (new well report)
            ''//tapi di editor parameter 0
            'RaiseEvent CurrentEditorChanged(Me, EventArgs.Empty)
            'If My.Settings.AutomaticLivePreview Then
            '    Me.QueueChangeLivePreview(editor, True)
            'End If

        Catch ex As Exception
            MessageLogger(ex, documentsHost)
        End Try
    End Sub

    Private Function SelectTemplateAndWellTest() As TemplateAndWellSelection

        Dim folder = Me.GetMasterTemplateFolderLocation(False)

        ''Add YFC 20150204 -- Add Group Template
        'Dim GroupTemplateList As New ObservableCollection(Of GroupTemplate)
        'GroupTemplateList = Me.GetFolder(folder)

        'Add YFC 20150204 -- Add Group Template
        'Me.Repository.CurrentWell = Me.CurrentWellDefinition
        Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, False, Me.CurrentWellDefinition)
        'Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, GroupTemplateList, isDgr, Me.CurrentWellDefinition)


        If My.Settings.GeominType = "Report" Then
            Dim view = New SelectTemplateAndWellDialogView(model)
            view.Owner = Me


            If Not view.ShowDialog() Then
                Return Nothing
            End If

            view.Close()
            view = Nothing
        End If
        
        Return New TemplateAndWellSelection(model)
    End Function

    'Private Sub LoadNewTemplateTest(ByVal docType As ucBaseEditor.DocumentType, ByVal well As WellDefinition)
    '    Try
    '        'Create a windowsFormsHost to contain the winForms userControl which provides a wrapper for the TextControl
    '        Dim host As New WindowsFormsHost


    '        'create the document state
    '        Dim templateDocumentState As TemplateFileState = New TemplateFileState
    '        templateDocumentState.MainDocumentState = New DocumentState(docType, well, False)
    '        host.Child = New TextUtility.ucBaseEditor(templateDocumentState, well)

    '        Dim dc As New DocumentContent
    '        AddHandler dc.Closing, AddressOf contentClosing
    '        dc.Title = DirectCast(host.Child, ucBaseEditor).DocumentShortTitle
    '        dc.Content = host
    '        Me.documentsHost.Items.Add(dc)
    '        Me.documentsHost.SelectedItem = dc


    '        'Set the type of document loaded
    '        Dim editor As ucBaseEditor = GetCurrentEditor()
    '        If Not editor Is Nothing Then
    '            editor.NewFile()
    '        End If
    '    Catch ex As Exception
    '        'Logger.Log(ex)

    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try
    'End Sub

    'Public Sub OpenFileStreamTest(ByVal selectedFile As String)
    '    Try
    '        FileManager.DocumentFileName = selectedFile

    '        FileManager.FileStreamOpen()

    '        'set the well

    '        If Not String.IsNullOrEmpty(FileManager.DocumentWellID) Then
    '            DocumentWellDefinition = MainWindow.CurrentWellDefinition
    '        ElseIf FileManager.DocumentFileName.EndsWith(".rwx") Then
    '            Me.TemplateState.MainDocumentState.DocType = DocumentType.MasterTemplate
    '        End If

    '        If Me.TemplateState IsNot Nothing AndAlso
    '            Me.DocumentWellDefinition IsNot Nothing AndAlso
    '            Me.TemplateState.MainDocumentState.DocType <> DocumentType.Document Then



    '            Me.CreateDataBindings()
    '        End If
    '    Catch ex As Exception
    '        'Logger.Log(ex)

    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try
    'End Sub

    'Private Function SelectTemplateAndWellTest() As TemplateAndWellSelection
    '    Dim folder = Me.GetMasterTemplateFolderLocation(False)
    '    Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, isDgr, Me.CurrentWellDefinition)

    '    Dim view = New SelectTemplateAndWellDialogView(model)
    '    view.Owner = Me


    '    If Not view.ShowDialog() Then
    '        Return Nothing
    '    End If

    '    Return New TemplateAndWellSelection(model)
    'End Function


    Private Sub NewMasterTemplate(ByVal isDgr As Boolean)
        Dim selection = Me.SelectWell(isDgr)
        If selection Is Nothing Then
            Exit Sub
        End If

        selection.WellDefn.HoleIdMulti = New ObservableCollection(Of String)
        selection.WellDefn.WellNameMulti = New ObservableCollection(Of String)
        'selection.WellDefn.FirstParameterMultiWell = True
        Dim idGuid As String = String.Empty
        For intI As Integer = 0 To selection.WellDefnMulti.Count - 1
            If idGuid <> selection.WellDefnMulti(intI).HoleId Then
                idGuid = selection.WellDefnMulti(intI).HoleId
                selection.WellDefn.HoleIdMulti.Add(selection.WellDefnMulti(intI).HoleId)
                selection.WellDefn.WellNameMulti.Add(IIf(selection.WellDefnMulti(intI).WellType.ToUpper.Trim = "MAIN", selection.WellDefnMulti(intI).WellName, selection.WellDefnMulti(intI).WellType))
            End If
            
        Next

        Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

        Me.LoadNewTemplate(ucBaseEditor.DocumentType.MasterTemplate, selection.WellDefn, isDgr)


        Dim editor = Me.GetCurrentEditor()
        Try
            If isDgr Then
                editor.DefaultDGRParameter = selection.DgrParameter
            End If

            Me.SetCurrentMeasurementType(selection.WellDefn.WellUomType)

            'editor.UpdateDataParametersForCurrentWell()
            'Me.SyncDocumentToWellObject(editor)
            Me.SyncDocumentToWellObject()

            Me.RefreshDocumentsContainer()
            RaiseEvent CurrentEditorChanged(Me, EventArgs.Empty)
        Catch ex As Exception
            'Logger.Log(ex)
            'MsgBox(String.Format("An error occurred while creating the master template:{0}{1}", vbCrLf, ex.Message))

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow  'Add YFC Akhir Mouse Wait
        End Try
    End Sub

    Private Sub OpenTemplate(ByVal isDgr As Boolean)
        Try

            Dim openFileDialog = New OpenFileDialog()
            openFileDialog.InitialDirectory = If(isDgr, My.Settings.DailyTemplatesFolderLocation, My.Settings.TemplatesFolderLocation)
            openFileDialog.CheckPathExists = True
            openFileDialog.DefaultExt = "rwx"
            openFileDialog.FileName = ""
            openFileDialog.Filter = "Reports (*.rwx)|*.rwx"

            If openFileDialog.ShowDialog <> System.Windows.Forms.DialogResult.OK Then
                Exit Sub
            End If

            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

            Dim template = openFileDialog.FileName

            Me.LoadNewTemplate(ucBaseEditor.DocumentType.Template, Nothing, isDgr)

            Dim editor = Me.GetCurrentEditor()


            'Dim tgl As String = editor.DefaultDGRParameter.ParameterDescription
            'Me.Repository. editor.DefaultDGRParameter.ParameterDescription
            editor.OpenTemplate(template, Me.Repository)



            '//ARS-20120210
            If Me.CurrentWellDefinition Is Nothing OrElse Me.CurrentWellDefinition.WellId <> editor.TemplateState.MainDocumentState.WellId Then
                Me.CurrentWellDefinition = Repository.GetWellDefinition(editor.TemplateState.MainDocumentState.WellId, editor.TemplateState.MainDocumentState.HoleID)
                'YFC 20120814
                If Not editor.TemplateState.MainDocumentState.DGRDate Is Nothing Then
                    Me.CurrentWellDefinition.DGRDate = editor.TemplateState.MainDocumentState.DGRDate
                End If

                'YFC 20130107
                If Not editor.TemplateState.MainDocumentState.DGRDateKey Is Nothing Then
                    Me.CurrentWellDefinition.DGRDateKey = editor.TemplateState.MainDocumentState.DGRDateKey
                End If

                ''YFC 20130522
                'If Not editor.TemplateState.MainDocumentState.ReportVersion Is Nothing Then
                '    Me.CurrentWellDefinition.ReportVersion = editor.TemplateState.MainDocumentState.ReportVersion
                'End If

                'YFC 20130522
                If Not editor.TemplateState.MainDocumentState.QueryLessonLearned Is Nothing Then
                    Me.CurrentWellDefinition.QueryLessonLearned = editor.TemplateState.MainDocumentState.QueryLessonLearned
                End If

            End If

            'source.SelectWell.SelectWell.SelectedWell.WellDefinition.DGRDate = source.SelectWell.SelectDgrDate.SelectedDgrParameter.ParameterDescription

            initialiseCurrentWell()
            '//end of ARS-20120210

            Me.SetCurrentMeasurementType(editor.TemplateState.MainDocumentState.UomType)


            Me.SyncDocumentToWellObject()   '//ARS-20120210
            'Me.SyncDocumentToWellObject(editor)   '//ARS-20120210
            'editor.UpdateDataParametersForCurrentWell()

            ' ''''''' Remark Sementara
            If Me.CurrentWellDefinition IsNot Nothing Then
                Me.wellSelectionChanged()
            End If

            Me.RefreshDocumentsContainer()

            Me.ApplicationSettings.SetUserFileList(template)

            If My.Settings.AutomaticLivePreview Then
                Me.QueueChangeLivePreview(editor, True)
            End If

        Catch ex As UserCancelledException
            If documentsHost.SelectedItem IsNot Nothing Then
                documentsHost.RemoveContent(documentsHost.SelectedIndex)
            End If

        Catch ex As Exception
            MessageLogger(ex, documentsHost)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If documentsHost.SelectedItem IsNot Nothing Then
            '    documentsHost.RemoveContent(documentsHost.SelectedIndex)
            'End If
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If

            'Logger.Log(ex)
            'MsgBox(String.Format("Could not open template: {0}", ex.Message))
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait
        End Try
    End Sub

    Private Sub OpenMasterTemplate(ByVal isDgr As Boolean)
        Try
            Dim selection = Me.SelectTemplate(isDgr)
            If selection Is Nothing Then
                Exit Sub
            End If

            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

            Me.LoadNewTemplate(ucBaseEditor.DocumentType.MasterTemplate, Me.CurrentWellDefinition, isDgr)

            Dim editor = Me.GetCurrentEditor()

            'If isDgr Then
            '    If Not Me.CurrentWellDefinition.DGRDate Is Nothing Then
            '        Me.CurrentWellDefinition.DGRDate = Nothing
            '        editor.TemplateState.MainDocumentState.DGRDate = Nothing
            '    End If

            'End If

            
            Try
                editor.OpenMasterTemplate(selection, Me.Repository)

                'Dim fileInfo As FileInfoViewModel = CType(selection.SelectTemplate.TemplateList.FileCollection1.CurrentItem, FileInfoViewModel)
                'source.SelectWell.SelectWell.SelectedWell.WellDefinition.CategoryTemplate = fileInfo.Type


                Me.SetCurrentMeasurementType(editor.TemplateState.MainDocumentState.UomType)

                Me.SyncDocumentToWellObject()
                'Me.SyncDocumentToWellObject(editor)
                'editor.UpdateDataParametersForCurrentWell()


                ' ''''' Remark sementara
                If Me.CurrentWellDefinition IsNot Nothing Then
                    Me.wellSelectionChanged()
                End If


                Me.RefreshDocumentsContainer()

            Catch ex As UserCancelledException
                If documentsHost.SelectedItem IsNot Nothing Then
                    documentsHost.RemoveContent(documentsHost.SelectedIndex)
                End If

            Catch ex As Exception
                If documentsHost.SelectedItem IsNot Nothing Then
                    documentsHost.RemoveContent(documentsHost.SelectedIndex)
                End If

                Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
                'Logger.Log(ex)
#If DEBUG Then
                MsgBox(String.Format("Could not open template: {0}.{1}{2}", ex.Message, vbCrLf, ex.InnerException.Message))
#Else
            MsgBox(String.Format("Could not open template: {0}", ex.Message))
#End If

            End Try
        Catch ex As Exception
            'Logger.Log(ex)
            'MsgBox(String.Format("Could not open template: {0}", ex.Message))

            MessageLogger(ex, documentsHost)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If documentsHost.SelectedItem IsNot Nothing Then
            '    documentsHost.RemoveContent(documentsHost.SelectedIndex)
            'End If
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow  'Add YFC Akhir Mouse Wait
        End Try


    End Sub

    Private Sub saveAsTemplate(ByVal isDgr As Boolean)
        Try
            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

            Dim editor = Me.GetCurrentEditor()
            Debug.Assert(editor IsNot Nothing)

            Me.QueueChangeLivePreview(editor, False)

            Dim wellSelection = Me.SelectWell(isDgr)
            If wellSelection Is Nothing Then
                Exit Sub
            End If

            Dim well = wellSelection.WellDefn

            'well.ReportVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString 'YFC 20130522

            Me.WorkingDGRDateParameter = wellSelection.DgrParameter

            Dim folderLocation = If(isDgr, My.Settings.DailyTemplatesFolderLocation, My.Settings.TemplatesFolderLocation)

            Dim fw = New MasterTemplateFileWindow(folderLocation, isDgr, True) 'YFC 20140211
            fw.Owner = Me
            fw.Title = If(isDgr, "New Daily Report", "New Well Report")
            fw.txtFileName.Text = "(new report)"

            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait

            If Not fw.ShowDialog() Then
                Exit Sub
            End If

            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait


            Dim newFile = Path.Combine(folderLocation, fw.FileName)
            Dim purgeFile = Not editor.IsReportTemplate

            If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.Template, well, newFile, isDgr, fw.TypeTemplate) Then
                Exit Sub
            End If

            Me.LoadNewTemplate(ucBaseEditor.DocumentType.Template, well, isDgr)

            Dim newEditor As ucBaseEditor = Me.GetCurrentEditor()
            newEditor.OpenFileStream(newFile)
            Me.SetCurrentMeasurementType(well.WellUomType)

            newEditor.FileManager.DocumentFileName = newFile
            newEditor.FileManager.DocumentDirty = False

            Me.SyncDocumentToWellObject()
            'Me.SyncDocumentToWellObject(editor)
            'editor.UpdateDataParametersForCurrentWell()
            If purgeFile Then
                newEditor.PurgeFile()
            End If

            Me.RefreshDocumentsContainer()

            Me.ApplicationSettings.SetUserFileList(newFile)
        Catch ex As Exception
            'Logger.Log(ex)
            'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait

        End Try
        
    End Sub

    Private Sub saveAsMasterTemplate(ByVal isDgr As Boolean)
        Try
            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

            Dim editor = Me.GetCurrentEditor()
            Debug.Assert(editor IsNot Nothing)

            Me.QueueChangeLivePreview(editor, False)

            Dim well = Me.CurrentWellDefinition

            'well.ReportVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString 'YFC 20130522

            Dim folderLocation = If(isDgr, My.Settings.MasterDGRTemplateFolderLocation, My.Settings.MasterTemplateFolderLocation)

            Dim fw = New MasterTemplateFileWindow(folderLocation, isDgr) 'YFC 20140211
            fw.Owner = Application.Current.MainWindow
            fw.Title = If(isDgr, "New Daily Template", "New Well Template")
            fw.txtFileName.Text = "(new template)"
            'fw.Height = 175

            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait


            If Not fw.ShowDialog() Then
                Exit Sub
            End If

            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait


            Dim newFile = Path.Combine(folderLocation, fw.FileName)
            Dim purgeFile = Not editor.IsReportTemplate

            If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.MasterTemplate, Nothing, newFile, isDgr, fw.TypeTemplate) Then
                Exit Sub
            End If

            'create new container
            Me.LoadNewTemplate(ucBaseEditor.DocumentType.MasterTemplate, well, isDgr)

            Dim newEditor = Me.GetCurrentEditor()
            newEditor.OpenFileStream(newFile)
            Me.SetCurrentMeasurementType(well.WellUomType)
            newEditor.FileManager.DocumentFileName = newFile
            newEditor.FileManager.DocumentDirty = False
            'Me.SyncDocumentToWellObject(editor)
            Me.SyncDocumentToWellObject()
            'editor.UpdateDataParametersForCurrentWell()
            If purgeFile Then
                newEditor.PurgeFile()
            End If
            Me.RefreshDocumentsContainer()

            ApplicationSettings.SetUserFileList(newFile)

        Catch ex As Exception
            'Logger.Log(ex)
            'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow  'Add YFC Akhir Mouse Wait

        End Try
        
    End Sub

    Private Function SelectAllReportList() As ListCollectionView
        Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait
        Dim folder = Me.GetMasterTemplateFolderLocation(False)

        ''Add YFC 20150204 -- Add Group Template
        'Dim GroupTemplateList As New ObservableCollection(Of GroupTemplate)
        'GroupTemplateList = Me.GetFolder(folder)

        'Add YFC 20150204 -- Add Group Template
        Dim wellName As String = String.Empty
        If Me.FirstCurrentWellDefinition IsNot Nothing Then
            wellName = Me.CurrentWellDefinition.WellName
            Me.CurrentWellDefinition = Me.FirstCurrentWellDefinition
            txtCurrentWell.Text = String.Format("Well: {0}", wellName)
            'Me.CurrentWellDefinition.WellName = wellName
            'initialiseCurrentWell()
        End If

        Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, False, Me.CurrentWellDefinition, Me.Repository.dbConnectionString, Me.Repository.CurrentUser.UserId)
        'Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, GroupTemplateList, isDgr, Me.CurrentWellDefinition)

        Return model.SelectTemplate.TemplateList.FileCollection1
    End Function

    Private Function getKalimat(ByVal sourceKalimat As String) As String
        Dim _resultKalimat As String = ""
        For intI As Integer = 0 To Len(sourceKalimat) - 1
            If Not IsNumeric(sourceKalimat(intI)) Then
                _resultKalimat = _resultKalimat + sourceKalimat(intI)
            Else
                Exit For
            End If
        Next
        Return _resultKalimat
    End Function

    Private Sub saveAsAllReportTemplate()
        Dim resultKalimat As String = ""
        Dim selection = Me.SelectAllReportList()
        If selection Is Nothing Then
            Exit Sub
        End If


        Me.LoadNewTemplate(ucBaseEditor.DocumentType.MasterTemplate, Me.Repository.CurrentWell.WellDefn, False)

        Dim editor = Me.GetCurrentEditor()

        For i As Integer = 0 To selection.Count - 1
            Dim file As FileInfoViewModel = selection(i)
            Dim fileCopy As New FileInfoViewModel(file.FileInfo)
            fileCopy.ReportVersion = editor.ProductVersion
            Dim fileName As String = Mid(fileCopy.Name, 1, Len(fileCopy.Name) - 4)

            fileCopy.Name = fileName + " " + Right(editor.ProductVersion, 2).ToString() + ".rwx"

            Dim folderLocation = My.Settings.MasterTemplateFolderLocation

            editor.FileManager.DocumentDirty = True
            editor.OpenFileStream(Path.Combine(folderLocation, file.Name))
            editor.TemplateState.SavedInVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString

            If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.MasterTemplate, Nothing, Path.Combine(folderLocation, fileCopy.Name), False, fileCopy.Type) Then
                Exit Sub
            End If

            resultKalimat = getKalimat(file.Name)
        Next

        Me.documentsHost.Close()
    End Sub

    'Private Sub saveAsAllReportTemplate()
    '    Dim resultKalimat As String = ""
    '    Dim selection = Me.SelectAllReportList()
    '    If selection Is Nothing Then
    '        Exit Sub
    '    End If


    '    Me.LoadNewTemplate(ucBaseEditor.DocumentType.MasterTemplate, Me.Repository.CurrentWell.WellDefn, False)

    '    Dim editor = Me.GetCurrentEditor()

    '    For i As Integer = 0 To selection.Count - 1
    '        Dim file As FileInfoViewModel = selection(i)
    '        Dim fileCopy As New FileInfoViewModel(file.FileInfo)
    '        fileCopy.ReportVersion = editor.ProductVersion
    '        'Dim fileName As String = Mid(file.Name, 1, Len(file.Name) - 4)
    '        Dim fileName As String = Mid(fileCopy.Name, 1, Len(fileCopy.Name) - 4)

    '        fileCopy.Name = fileName + " " + Right(editor.ProductVersion, 2).ToString() + ".rwx"

    '        Dim folderLocation = My.Settings.MasterTemplateFolderLocation

    '        editor.FileManager.DocumentDirty = True
    '        editor.OpenFileStream(Path.Combine(folderLocation, file.Name))
    '        editor.TemplateState.SavedInVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString

    '        If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.MasterTemplate, Nothing, Path.Combine(folderLocation, fileCopy.Name), False, fileCopy.Type) Then
    '            Exit Sub
    '        End If

    '        resultKalimat = getKalimat(file.Name)

    '        'If resultKalimat = "" Then
    '        '    fileCopy.Name = fileName + " " + Right(editor.ProductVersion, 2).ToString() + ".rwx"

    '        '    Dim folderLocation = My.Settings.MasterTemplateFolderLocation

    '        '    editor.FileManager.DocumentDirty = True
    '        '    editor.OpenFileStream(Path.Combine(folderLocation, file.Name))
    '        '    editor.TemplateState.SavedInVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString

    '        '    If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.MasterTemplate, Nothing, Path.Combine(folderLocation, fileCopy.Name), False, fileCopy.Type) Then
    '        '        Exit Sub
    '        '    End If

    '        '    resultKalimat = getKalimat(file.Name)

    '        'ElseIf Not file.Name.Contains(resultKalimat) Then
    '        '    fileCopy.Name = fileName + " " + Right(editor.ProductVersion, 2).ToString() + ".rwx"

    '        '    Dim folderLocation = My.Settings.MasterTemplateFolderLocation

    '        '    editor.FileManager.DocumentDirty = True
    '        '    editor.OpenFileStream(Path.Combine(folderLocation, file.Name))
    '        '    editor.TemplateState.SavedInVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString

    '        '    If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.MasterTemplate, Nothing, Path.Combine(folderLocation, fileCopy.Name), False, fileCopy.Type) Then
    '        '        Exit Sub
    '        '    End If

    '        '    'fileCopy.Name = fileName + " " + Right(editor.ProductVersion, 2).ToString() + ".rwx"
    '        '    ''fileCopy.ReportVersion = editor.ProductVersion

    '        '    'Dim folderLocation = My.Settings.MasterTemplateFolderLocation

    '        '    ''Dim newFile = Path.Combine(folderLocation, fileCopy.Name)
    '        '    'file.ReportVersion = editor.ProductVersion
    '        '    'System.IO.File.Copy(Path.Combine(folderLocation, file.Name), Path.Combine(folderLocation, fileCopy.Name))
    '        '    'file.ReportVersion = fileVersionBefore

    '        '    ''System.IO.File.Create(newFile)

    '        '    ''Dim purgeFile = Not editor.IsReportTemplate

    '        '    ''If Not editor.SaveAsTemplate(ucBaseEditor.DocumentType.MasterTemplate, Nothing, newFile, False, fileCopy.Type) Then
    '        '    ''    Exit Sub
    '        '    ''End If

    '        '    resultKalimat = getKalimat(file.Name)
    '        'End If

    '    Next

    '    Me.documentsHost.Close()
    '    'Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait
    'End Sub

#Region "File Specific Commands"

#Region "New"
    'Add YFC 20120903
    Private Sub NewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub OpenCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub NewWellReportCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub
    Private Sub NewWellReportCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)

        'My.Settings.CategoryTemplate = String.Empty 'YFC 20150311

        Me.NewReport(False)

    End Sub

    Private Sub NewDailyReportCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub
    Private Sub NewDailyReportCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.NewReport(True)
    End Sub

    Private Sub NewMasterTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator
    End Sub
    Private Sub NewMasterTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.NewMasterTemplate(False)
    End Sub

    Private Sub NewMasterDailyTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.UserIsAdministrator
    End Sub
    Private Sub NewMasterDailyTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.NewMasterTemplate(True)
    End Sub
#End Region

#Region "Open"
    Private Sub OpenTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub
    Private Sub OpenTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.OpenTemplate(False)
    End Sub

    Private Sub OpenDailyTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub
    Private Sub OpenDailyTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.OpenTemplate(True)
    End Sub

    Private Sub OpenMasterTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator
    End Sub
    Private Sub OpenMasterTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.OpenMasterTemplate(False)
    End Sub

    Private Sub OpenMasterDailyTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator
    End Sub
    Private Sub OpenMasterDailyTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        'ViewLoadParameterLastDGR = True
        Me.OpenMasterTemplate(True)
    End Sub

    Private Sub OpenFileCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub
    Private Sub OpenFileCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Try
            Dim selectedFile As String = String.Empty
            If getFile("", My.Computer.FileSystem.SpecialDirectories.MyDocuments, selectedFile) = True Then
                Try
                    loadNewDocument(ucBaseEditor.DocumentType.Document)

                    Dim editor As ucBaseEditor = GetCurrentEditor()

                    editor.OpenFile(selectedFile)

                    If My.Settings.AllowDocumentEditing Then
                        editor.txControl.EditMode = TXTextControl.EditMode.Edit
                    Else
                        editor.txControl.EditMode = TXTextControl.EditMode.ReadAndSelect
                    End If

                    RefreshDocumentsContainer()

                    ApplicationSettings.SetUserFileList(selectedFile)

                Catch ex As Exception
                    'open file failed close the document
                    If TypeOf documentsHost.SelectedItem Is DocumentContent Then
                        Dim dc As DocumentContent = documentsHost.SelectedItem
                        dc.Close()
                    End If
                    'Logger.Log(ex)
                    'MsgBox(String.Format("Could not open file: {0}", ex.Message))

                    MessageLogger(ex)

                    'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
                    'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
                    '    Logger.OpenLocationLogger()
                    'End If
                End Try
            End If
        Catch ex As Exception
            'Logger.Log(ex)
            'MsgBox(String.Format("Could not open file: {0}", ex.Message))

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        End Try
        

    End Sub
#End Region

#Region "Save"
    'Add YFC 20100905
    Private Sub HSaveCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub HSaveAsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub HPrintCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub HTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator

    End Sub

    Private Sub SaveAsTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SaveAsTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.saveAsTemplate(False)
    End Sub

    Private Sub SaveAsDailyTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub SaveAsDailyTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.saveAsTemplate(True)
    End Sub

    Private Sub SaveAsMasterTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator AndAlso Me.GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub SaveAsMasterTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.saveAsMasterTemplate(False)
    End Sub

    Private Sub SaveAsMasterDailyTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator AndAlso Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SaveAsMasterDailyTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Me.saveAsMasterTemplate(True)
    End Sub

    Private Sub SaveAsAllReportTemplateCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Not Me.UserIsAdministrator AndAlso Me.GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub SaveAsAllReportTemplateCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Try
            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait
            Me.saveAsAllReportTemplate()
        Catch ex As Exception
            MessageLogger(ex)
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait
            MessageBox.Show("Save All Report")
        End Try
    End Sub

    Private Sub SaveCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SaveCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        ' documentsHost.Visibility = Windows.Visibility.Hidden
        Try
            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

            Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
            If Not editor Is Nothing Then
                Dim dc As DocumentContent = documentsHost.SelectedItem
                If Not String.IsNullOrEmpty(editor.FileManager.DocumentFileName) Then
                    editor.Save()

                    dc.Title = editor.DocumentShortTitle
                ElseIf editor.IsReportTemplate Then
                    'all templates are saved to known locations
                    saveReportTemplate(editor, True)
                Else
                    editor.Save()
                    RefreshDocumentsContainer()
                End If

            End If
            'documentsHost.Visibility = Windows.Visibility.Visible
        Catch ex As Exception
            'Logger.Log(ex)
            'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        Finally
            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait

        End Try
        

    End Sub

    Private Sub saveReportTemplate(ByVal editor As ucBaseEditor, ByVal doRefresh As Boolean)
        Dim folderLocation As String = String.Empty
        Dim fileNamePrompt As Boolean = True
        If editor.IsMasterReportTemplate Then
            If Not ApplicationSettings.ValidMasterTemplateFolderLocation Then
                MessageBox.Show("Unable to set master template folder location")
                Return
            End If
            If editor.TemplateState.MainDocumentState.DGRTemplate Then
                folderLocation = My.Settings.MasterDGRTemplateFolderLocation
            Else
                folderLocation = My.Settings.MasterTemplateFolderLocation
            End If

        Else
            'report templates can be saved anywhere but default to the template folder location
            fileNamePrompt = False
            If Not ApplicationSettings.ValidTemplateFolderLocation Then
                MessageBox.Show("Unable to set template folder location")
                Return
            End If
            If editor.TemplateState.MainDocumentState.DGRTemplate Then
                folderLocation = My.Settings.DailyTemplatesFolderLocation
            Else
                folderLocation = My.Settings.TemplatesFolderLocation

            End If

        End If



        If fileNamePrompt Then
            Dim fw As New MasterTemplateFileWindow(folderLocation, editor.TemplateState.MainDocumentState.DGRTemplate) 'YFC 20140211
            fw.Owner = Application.Current.MainWindow
            If editor.IsMasterReportTemplate Then
                fw.Title = "New Well Template"
            Else
                fw.Title = "New Report Template"
            End If

            If Not editor Is Nothing Then
                If Not editor.DocumentWellDefinition Is Nothing Then
                    fw.txtFileName.Text = editor.DocumentWellDefinition.WellName
                End If
            End If

            'fw.Height = 175
            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait

            If fw.ShowDialog = True Then
                Dim templateName As String = fw.FileName

                editor.Save(Path.Combine(folderLocation, templateName))
                If doRefresh Then
                    RefreshDocumentsContainer()
                End If
            End If

            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

        Else

            'Display fileBrowser
            Dim saveFileDlg As New SaveFileDialog()
            saveFileDlg.InitialDirectory = folderLocation
            saveFileDlg.CheckPathExists = True
            saveFileDlg.DefaultExt = "rwx"
            saveFileDlg.FileName = ""
            saveFileDlg.Filter = "Reports(*.rwx)|*.rwx"

            Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait
            If saveFileDlg.ShowDialog() = System.Windows.Forms.DialogResult.OK And saveFileDlg.FileName.Length >= 1 Then
                Dim dirName As String = My.Computer.FileSystem.GetFileInfo(saveFileDlg.FileName).DirectoryName
                If dirName = My.Settings.MasterTemplateFolderLocation OrElse dirName = My.Settings.MasterDGRTemplateFolderLocation Then
                    MessageBox.Show("Cannot save a report to the Master Templates directory.  Select a different directory when saving", "R-Web Reporting")
                    Return
                End If

                If Not editor Is Nothing Then
                    editor.Save(saveFileDlg.FileName)
                    If doRefresh Then
                        RefreshDocumentsContainer()
                    End If
                End If
            End If
            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait


        End If

    End Sub


    Private Sub PublishCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing AndAlso e.Parameter = "docx" ' Temporary restriction on publish type for WE 1833: .DOC fails
    End Sub
    Private Sub PublishCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Try
            Dim editor = Me.GetCurrentEditor()
            If editor IsNot Nothing Then
                Dim saveAsDocType As String = If(e.Parameter, String.Empty)
                '---------------------------------------------
                'YFC 20130107
                '---------------------------------------------
                If cmdLivePreview.IsChecked Then
                    Me.cmdLivePreview.IsChecked = False
                    Me.cmdQuickLivePreview.IsChecked = False
                End If
                '---------------------------------------------
                editor.Publish(saveAsDocType, Me.Repository)
            End If
        Catch ex As Exception
            'Logger.Log(ex)
            'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        End Try
        
    End Sub
#End Region

    Private Function getFile(ByVal filter As String, ByVal defaultDirectory As String, ByRef selectedFile As String) As Boolean
        Dim dlg As New Microsoft.Win32.OpenFileDialog
        dlg.Reset()
        dlg.InitialDirectory = defaultDirectory

        dlg.Filter = filter
        If dlg.ShowDialog = True Then
            selectedFile = dlg.FileName
            Return True
        End If
        Return False
    End Function

    Private Sub LoadNewTemplate(ByVal docType As ucBaseEditor.DocumentType, ByVal well As WellDefinition, ByVal isDGRTemplate As Boolean)
        Try
            'Create a windowsFormsHost to contain the winForms userControl which provides a wrapper for the TextControl
            Dim host As New WindowsFormsHost


            'create the document state
            Dim templateDocumentState As TemplateFileState = New TemplateFileState
            templateDocumentState.MainDocumentState = New DocumentState(docType, well, isDGRTemplate)
            host.Child = New TextUtility.ucBaseEditor(templateDocumentState, well)

            Dim dc As New DocumentContent
            AddHandler dc.Closing, AddressOf contentClosing
            dc.Title = DirectCast(host.Child, ucBaseEditor).DocumentShortTitle
            dc.Content = host
            Me.documentsHost.Items.Add(dc)
            Me.documentsHost.SelectedItem = dc


            'Set the type of document loaded
            Dim editor As ucBaseEditor = GetCurrentEditor()
            If Not editor Is Nothing Then
                editor.NewFile()
            End If

        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub


    Private Sub contentClosing(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)
        Dim editor As TextUtility.ucBaseEditor = Nothing
        If sender IsNot Nothing AndAlso TypeOf sender Is DocumentContent Then
            Dim dc As DocumentContent = sender
            Dim host As WindowsFormsHost = dc.Content
            editor = host.Child


        End If


        If Not editor Is Nothing Then

            If editor.FileManager.DocumentDirty Then

                Select Case System.Windows.MessageBox.Show("Save changes?", "", MessageBoxButton.YesNoCancel, MessageBoxImage.Question)

                    Case MessageBoxResult.Cancel
                        e.Cancel = True

                    Case MessageBoxResult.Yes
                        If Not String.IsNullOrEmpty(editor.FileManager.DocumentFileName) Then
                            editor.Save()
                        Else
                            'all templates are saved to known locations
                            If editor.IsReportTemplate Then
                                saveReportTemplate(editor, False)
                            Else
                                editor.Save()

                            End If
                        End If

                End Select

            End If

        End If
    End Sub

    Public Sub OpenDocument(ByVal fileName As String)
        If My.Settings.LaunchDocumentViewerOnSave Then

            Process.Start(fileName)

        Else

            Me.loadNewDocument(ucBaseEditor.DocumentType.Document)

            Dim newEditor = Me.GetCurrentEditor()
            Try
                newEditor.OpenFileStream(fileName)
                newEditor.FileManager.DocumentFileName = fileName
                newEditor.FileManager.DocumentDirty = False

                RefreshDocumentsContainer()
                ApplicationSettings.SetUserFileList(fileName)
            Catch ex As Exception
                MsgBox(String.Format("Could not open document: {0}", ex.Message))
            End Try
        End If
    End Sub

    Private Sub loadNewDocument(ByVal docType As ucBaseEditor.DocumentType)
        'Create a windowsFormsHost to contain the winForms userControl which provides a wrapper for the TextControl
        Dim host As New WindowsFormsHost

        host.Child = New TextUtility.ucBaseEditor(docType)

        Dim dc As New DocumentContent
        AddHandler dc.Closing, AddressOf contentClosing

        'AddHandler dc.Unloaded, AddressOf contentUnloaded
        dc.Title = DirectCast(host.Child, ucBaseEditor).DocumentShortTitle
        dc.Content = host
        Me.documentsHost.Items.Add(dc)
        Me.documentsHost.SelectedItem = dc

        'Set the type of document loaded
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.NewFile()
        End If

    End Sub



#End Region

    Private Sub UpRecentFileList(ByVal fileName As String)
        If My.Settings.recentFileList Is Nothing Then
            My.Settings.recentFileList = New Specialized.StringCollection
        End If
        MostRecentFiles.AddFile(fileName)
    End Sub



    Private Sub PrintCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.print()
        End If

    End Sub

    Private Sub PrintCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub PrintPreviewCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.PrintPreview()
        End If

    End Sub

    Private Sub PrintPreviewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SendCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        'Me.BaseEditor.ExportToPDF()
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.ExportToPDF()
        End If


    End Sub

    Private Sub SendCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub CloseCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        If Not documentsHost.SelectedItem Is Nothing Then

            If TypeOf documentsHost.SelectedItem Is DocumentContent Then
                Dim dc As DocumentContent = documentsHost.SelectedItem
                dc.Close()
            End If
            'documentsHost.RemoveContent(documentsHost.SelectedIndex)
        End If

    End Sub

    Private Sub CloseCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    'Merge Cells
    'Add YFC 20120910
    Private Sub MergeCellsCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        editor = Me.GetCurrentEditor()
        'YFC Remark
        'Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Merge_Cells()
        End If
    End Sub

    Private Sub MergeCellsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim mergeAllowed As Boolean = False
        editor = Me.GetCurrentEditor()
        'YFC Remark
        'Dim editor As ucBaseEditor = GetCurrentEditor()
        'If Not editor Is Nothing Then
        '    Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
        '    If Not TableAtInputPosition Is Nothing Then
        '        If Not editor.IsTemplateTable(TableAtInputPosition) Then
        '            mergeAllowed = TableAtInputPosition.CanMergeCells
        '        End If

        '    End If
        'End If
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                mergeAllowed = True
            Else
                mergeAllowed = False
            End If
        End If
        e.CanExecute = mergeAllowed
    End Sub

    'Split Cells
    'Add YFC 20120910
    Private Sub SplitCellsCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        editor = Me.GetCurrentEditor()
        'YFC Remark
        'Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Split_Cells()
        End If
    End Sub

    Private Sub SplitCellsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim mergeAllowed As Boolean = False
        editor = Me.GetCurrentEditor()
        'YFC Remark
        'Dim editor As ucBaseEditor = GetCurrentEditor()
        'If Not editor Is Nothing Then
        '    Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
        '    If Not TableAtInputPosition Is Nothing Then
        '        If Not editor.IsTemplateTable(TableAtInputPosition) Then
        '            mergeAllowed = TableAtInputPosition.CanSplitCells
        '        End If

        '    End If
        'End If
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                mergeAllowed = True
            Else
                mergeAllowed = False
            End If
        End If
        e.CanExecute = mergeAllowed
    End Sub


#Region "Home Commands"


    Private Sub PasteCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.Paste()
        End If
    End Sub
    Private Sub PasteCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub CopyCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Copy()
        End If
    End Sub
    Private Sub CopyCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub CutCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Cut()
        End If

    End Sub

    Private Sub CutCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub FindCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Find()
        End If

    End Sub

    Private Sub FindCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SelectAllCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.SelectAll()
        End If

    End Sub

    Private Sub SelectAllCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub ReplaceCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Replace()
        End If

    End Sub

    Private Sub ReplaceCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub UndoCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Undo()
        End If

    End Sub

    Private Sub UndoCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub RedoCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Redo()

        End If

    End Sub

    Private Sub RedoCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

#End Region

#Region "Zoom"
    Private Sub ZoomInCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ZoomFactor = editor.txControl.ZoomFactor + 25

        End If

    End Sub

    Private Sub ZoomInCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub ZoomOutCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()

            If editor.txControl.ZoomFactor > 25 Then
                editor.txControl.ZoomFactor = editor.txControl.ZoomFactor - 25
            End If


        End If

    End Sub

    Private Sub ZoomOutCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub Zoom100CmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ZoomFactor = 100

        End If

    End Sub

    Private Sub Zoom100CmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub ZoomCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ZoomFactor = e.Parameter
        End If

    End Sub

    Private Sub ZoomCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

#End Region




#Region "Insert Commands"
    Private Sub PageBreakCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.InsertSectionBreak(ucBaseEditor.SectionBreakType.PageBreak)
        End If

    End Sub

    Private Sub PageBreakCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SectionBreakCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.InsertSectionBreak(ucBaseEditor.SectionBreakType.SectionBreakAtNewPage)
        End If

    End Sub

    Private Sub SectionBreakCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub SectionBreakNewLineCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.InsertSectionBreak(ucBaseEditor.SectionBreakType.SectionBreakAtNewLine)
        End If

    End Sub

    Private Sub SectionBreakNewLineCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub TextWrappingBreakCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.InsertSectionBreak(ucBaseEditor.SectionBreakType.TextWrappingBreak)
        End If

    End Sub

    Private Sub TextWrappingBreakCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub InsertFileCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.Append(AppendSettings.StartWithNewSection)
        End If

    End Sub

    Private Sub InsertFileCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub InsertImageCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)

        'Add YFC 20140625
        'Add Validasi tidak bisa insert image jika aplikasi dalam preview on
        If Me.cmdLivePreview.IsChecked Then
            MessageBox.Show("Please turn off Live Preview to Insert Image", "Information", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()

            'Dim NewImage As TXTextControl.Image = New TXTextControl.Image

            Dim ofd As OpenFileDialog = New OpenFileDialog
            Dim strFilter As String = String.Empty

            strFilter = "Windows Bitmap(.BMP)|*.bmp|"
            strFilter += "Tagged Image Format(.TIF)|*.TIF|"
            strFilter += "Windows Metafile(.WMF)|*.WMF|"
            strFilter += "Portable Network Graphics(.PNG)|*.PNG|"
            strFilter += "JPEG File Interchange Format(.JPG, .JPEG)|*.JPG;*.JPEG|"
            strFilter += "Graphics Interchange Format(.GIF)|*.GIF"

            ofd.Filter = strFilter
            ofd.FilterIndex = 5

            ofd.ShowDialog()

            If (String.IsNullOrEmpty(ofd.FileName)) Then
                Exit Sub
            End If

            Dim NewImage As TXTextControl.Image = New TXTextControl.Image(ofd.FileName, 0)
            editor.txControl.Images.Add(NewImage, -1)
            'editor.txControl.Images.Add(NewImage, TXTextControl.HorizontalAlignment.Left, -1, TXTextControl.ImageInsertionMode.DisplaceText)


        End If

    End Sub

    Private Sub InsertTextFrameCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub InsertTextFrameCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()

        'Add YFC 20140625


        If Not editor Is Nothing Then
            editor.txControl.Focus()

            Dim TextFrameSize As System.Drawing.Size = New System.Drawing.Size(2000, 1000)
            Dim NewTextFrame As TXTextControl.TextFrame = New TXTextControl.TextFrame(TextFrameSize)
            editor.txControl.TextFrames.Add(NewTextFrame, TXTextControl.HorizontalAlignment.Left, -1, TXTextControl.TextFrameInsertionMode.DisplaceText)

        End If

    End Sub

    Private Sub InsertImageCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

#Region "TOC TOF TOA"
    '//ARS-20111111-b
    Private Sub InsertTableOfContentsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub InsertTableOfContentsCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim wordInstalled As Boolean = False
        Try
            Dim obj As Object = CreateObject("Word.Application")
            If obj IsNot Nothing Then
                wordInstalled = True
            End If
        Catch ex As Exception

        End Try

        If Not wordInstalled Then
            MessageBox.Show("Microsoft word is not installed")
            Return
        End If

        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()

        End If
    End Sub

    Private Sub InsertTableOfFiguresCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub InsertTableOfFiguresCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()

            'Dim NewImage As TXTextControl.Image = New TXTextControl.Image

            'editor.txControl.Images.Add(NewImage, TXTextControl.HorizontalAlignment.Left, -1, TXTextControl.ImageInsertionMode.DisplaceText)

        End If
    End Sub

    Private Sub InsertTableOfAuthoritiesCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub InsertTableOfAuthoritiesCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()



        End If
    End Sub
#End Region

#End Region

#Region "Table Commands"
    Public Shared InsertTableCommand As New RoutedCommand()

    Private Sub InsertTableCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim tw As New InsertTableWindow
        tw.Owner = Application.Current.MainWindow
        If tw.ShowDialog = True Then
            Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()

            Dim defaultRows As Integer = 1
            Dim defaultcolumns As Integer = 1


            Integer.TryParse(tw.txtRows.Text, defaultRows)
            If defaultRows < 1 Then defaultRows = 1

            Integer.TryParse(tw.txtColumns.Text, defaultcolumns)
            If defaultcolumns < 1 Then defaultcolumns = 1



            If Not editor Is Nothing Then
                editor.txControl.Focus()
                editor.InsertUserTable(defaultRows, defaultcolumns)

            End If



        End If




    End Sub

    Private Sub InsertTableCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim tableInsertionAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            If editor.txControl.Tables.CanAdd Then
                tableInsertionAllowed = True
            End If
        End If


        e.CanExecute = tableInsertionAllowed
    End Sub

    Private Sub GroupTableCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.GroupTable()

        End If
    End Sub

    Private Sub GroupTableCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim groupTableAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            ' If editor.txControl.Tables.CanAdd Then
            groupTableAllowed = True
            'End If
        End If


        e.CanExecute = groupTableAllowed
    End Sub




    Private Sub InsertTableColumnCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            Select Case e.Parameter
                Case "LEFT"
                    editor.mnuTable_Insert_ColumnToTheLeft()
                Case "RIGHT"
                    editor.mnuTable_Insert_ColumnToTheRight()
            End Select

        End If
    End Sub

    Private Sub InsertTableColumnCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim colInsertionAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                If Not editor.IsTemplateTable(TableAtInputPosition) Then
                    colInsertionAllowed = TableAtInputPosition.Columns.CanAdd
                End If

            End If
        End If
        e.CanExecute = colInsertionAllowed
    End Sub

    ''Testing ---------------------------------------------------------------------------------------------
    'Private Sub InsertTableRowTestCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
    '    Dim editor As ucBaseEditor = GetCurrentEditor()
    '    If Not editor Is Nothing Then
    '        editor.txControl.Focus()
    '        editor.txControl.Tables.Add(10, 3, 100)

    '        Dim targetTable As TXTextControl.Table = editor.txControl.Tables.GetItem(100)
    '        For intI As Integer = 1 To 10
    '            editor.txControl.Selection.Start = targetTable.Cells.GetItem(intI, 1).Start - 1
    '            targetTable.Cells.GetItem(intI, 1).Text = "Imunisasi" & intI.ToString()
    '            'editor.txControl.Tables.GetItem.Rows.Add(TXTextControl.TableAddPosition.Before, 1)
    '        Next
    '    End If
    'End Sub

    'Private Sub InsertTableRowTestCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
    '    Dim tableInsertionAllowed As Boolean = False
    '    Dim editor As ucBaseEditor = GetCurrentEditor()
    '    If Not editor Is Nothing Then
    '        If editor.txControl.Tables.CanAdd Then
    '            tableInsertionAllowed = True
    '        End If
    '    End If


    '    e.CanExecute = tableInsertionAllowed
    'End Sub
    ''Testing ---------------------------------------------------------------------------------------------

    Private Sub InsertTableRowCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            Select Case e.Parameter
                Case "ABOVE"
                    editor.mnuTable_Insert_RowAbove()
                Case "BELOW"
                    editor.mnuTable_Insert_RowBelow()
            End Select

        End If
    End Sub

    Private Sub InsertTableRowCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim insertionAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                If Not editor.IsTemplateTable(TableAtInputPosition) Then
                    insertionAllowed = TableAtInputPosition.Rows.CanAdd
                End If

            End If
        End If
        e.CanExecute = insertionAllowed
    End Sub

    Private Sub DeleteTableRowCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Delete_Rows()
        End If
    End Sub

    Private Sub DeleteTableRowCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim deletionAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                If Not editor.IsTemplateTable(TableAtInputPosition) Then
                    deletionAllowed = TableAtInputPosition.Rows.CanRemove
                End If
            End If
        End If
        e.CanExecute = deletionAllowed
    End Sub

    Private Sub DeleteTableColumnCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Delete_Column()
        End If
    End Sub

    Private Sub DeleteTableColumnCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim deletionAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                If Not editor.IsTemplateTable(TableAtInputPosition) Then
                    deletionAllowed = TableAtInputPosition.Columns.CanRemove
                End If
            End If
        End If
        e.CanExecute = deletionAllowed
    End Sub


    Private Sub DeleteTableCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Delete_Table()
        End If
    End Sub

    Private Sub DeleteTableCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim deletionAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                If Not editor.IsTemplateTable(TableAtInputPosition) Then
                    deletionAllowed = TableAtInputPosition.Columns.CanRemove
                End If
            End If
        End If
        e.CanExecute = deletionAllowed
    End Sub

    'split
    Private Sub SplitTableCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            Select Case e.Parameter
                Case "ABOVE"
                    editor.mnuTable_Split_Above()
                Case "BELOW"
                    editor.mnuTable_Split_Below()
            End Select

        End If
    End Sub

    Private Sub SplitTableCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim splitAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                If Not editor.IsTemplateTable(TableAtInputPosition) Then
                    splitAllowed = TableAtInputPosition.CanSplit
                End If

            End If
        End If
        e.CanExecute = splitAllowed
    End Sub


    'Select
    Private Sub SelectTableCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Select_Table()
        End If
    End Sub

    Private Sub SelectTableCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim selectAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                selectAllowed = True
            End If
        End If
        e.CanExecute = selectAllowed
    End Sub

    Private Sub SelectRowCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Select_Row()
        End If
    End Sub

    Private Sub SelectRowCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim selectAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                Dim RowAtInputPosition As TXTextControl.TableRow = TableAtInputPosition.Rows.GetItem
                If Not RowAtInputPosition Is Nothing Then
                    selectAllowed = True
                End If
            End If
        End If
        e.CanExecute = selectAllowed
    End Sub

    'Add YFC 20120829
    Private Sub SelectColumnCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Select_Column()
        End If
    End Sub

    'Add YFC 20120829
    Private Sub SelectColumnCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim selectAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                Dim ColumnAtInputPosition As TXTextControl.TableColumn = TableAtInputPosition.Columns.GetItem
                If Not ColumnAtInputPosition Is Nothing Then
                    selectAllowed = True
                End If
            End If
        End If
        e.CanExecute = selectAllowed
    End Sub

    Private Sub SelectCellCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Select_Cell()
        End If
    End Sub

    Private Sub SelectCellCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim selectAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                Dim CellAtInputPosition As TXTextControl.TableCell = TableAtInputPosition.Cells.GetItem
                If Not CellAtInputPosition Is Nothing Then
                    selectAllowed = True
                End If
            End If
        End If
        e.CanExecute = selectAllowed
    End Sub

    Private Sub TableFormatCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_Properties()
        End If
    End Sub

    Private Sub TableFormatCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim selectAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                selectAllowed = True
            End If
        End If
        e.CanExecute = selectAllowed
    End Sub

    Private Sub TableGridCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuTable_GridLines()
        End If
    End Sub

    Private Sub TableGridCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim selectAllowed As Boolean = False
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim TableAtInputPosition As TXTextControl.Table = editor.txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                selectAllowed = True
            End If
        End If
        e.CanExecute = selectAllowed
    End Sub

    'Bullets
    Private Sub BulletListCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            Select Case e.Parameter
                Case "Attributes"
                    editor.mnuFormat_BulletsAndNumbering_Attributes()
                Case "Bullets"
                    editor.mnuFormat_BulletsAndNumbering_Bullets()
                Case "CapitalLetters"
                    editor.mnuFormat_BulletsAndNumbering_CapitalLetters()
                Case "Letters"
                    editor.mnuFormat_BulletsAndNumbering_Letters()
                Case "RomanNumbers"
                    editor.mnuFormat_BulletsAndNumbering_RomanNumbers()
                Case "SmallRomanNumbers"
                    editor.mnuFormat_BulletsAndNumbering_SmallRomanNumbers()
                Case "ArabicNumbers"
                    editor.mnuFormat_BulletsAndNumbering_ArabicNumbers()


            End Select
        End If
    End Sub

    Private Sub BulletListCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub BulletIncreaseIndentCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuFormat_BulletsAndNumbering_IncreaseLevel()
        End If
    End Sub

    Private Sub BulletIncreaseIndentCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim indentAllowed As Boolean = False

        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            indentAllowed = (Not (editor.txControl.Selection.ListFormat.Type = TXTextControl.ListType.None)) AndAlso (editor.txControl.Selection.ListFormat.Level < TXTextControl.ListFormat.MaxLevel)
        End If
        e.CanExecute = indentAllowed
    End Sub

    Private Sub BulletDecreaseIndentCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.mnuFormat_BulletsAndNumbering_DecreaseLevel()
        End If
    End Sub

    Private Sub BulletDecreaseIndentCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim indentAllowed As Boolean = False

        Dim editor As ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            indentAllowed = (Not (editor.txControl.Selection.ListFormat.Type = TXTextControl.ListType.None) AndAlso (editor.txControl.Selection.ListFormat.Level > 1))
        End If
        e.CanExecute = indentAllowed
    End Sub




#End Region
#Region "View Commands"

    Private Sub PageViewCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ViewMode = TXTextControl.ViewMode.PageView

        End If

    End Sub

    Private Sub PageViewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub DraftViewCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ViewMode = TXTextControl.ViewMode.Normal
        End If

    End Sub

    Private Sub DraftViewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub ToolViewCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Select Case e.Parameter
                Case "ButtonBar"
                    If Me.chkButtonbar.IsChecked Then
                        editor.txControl.ButtonBar.Visible = True
                    Else
                        editor.txControl.ButtonBar.Visible = False
                    End If
                Case "Statusbar"
                    If Me.chkStatusbar.IsChecked Then
                        editor.txControl.StatusBar.Visible = True
                    Else
                        editor.txControl.StatusBar.Visible = False
                    End If
                Case "HRuler"
                    If Me.chkHruler.IsChecked Then
                        editor.txControl.RulerBar.Visible = True
                    Else
                        editor.txControl.RulerBar.Visible = False
                    End If

                Case "VRuler"
                    If Me.chkVruler.IsChecked Then
                        editor.txControl.VerticalRulerBar.Visible = True
                    Else
                        editor.txControl.VerticalRulerBar.Visible = False
                    End If

            End Select

        End If

    End Sub

    Private Sub ToolViewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub LoadWellExplorerCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        dockManager.Show(dcWellExplorer)
    End Sub
    Private Sub LoadWellExplorerCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub MetricUnitCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub MetricUnitCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        cmdMetric.IsChecked = True
        cmdImperial.IsChecked = Not cmdMetric.IsChecked
        cmdAPI.IsChecked = Not cmdMetric.IsChecked
        cmdCustom.IsChecked = Not cmdMetric.IsChecked
        recordUOM()
        Me.DataExplorer.SetUpColumnHeaderWithUnit()
    End Sub
    Private Sub ImperialUnitCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub ImperialUnitCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        cmdImperial.IsChecked = True
        cmdMetric.IsChecked = Not cmdImperial.IsChecked
        cmdAPI.IsChecked = Not cmdImperial.IsChecked
        cmdCustom.IsChecked = Not cmdImperial.IsChecked
        recordUOM()
        Me.DataExplorer.SetUpColumnHeaderWithUnit()
    End Sub

    Private Sub CustomUnitCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub CustomUnitCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        cmdCustom.IsChecked = True
        cmdMetric.IsChecked = Not cmdCustom.IsChecked
        cmdAPI.IsChecked = Not cmdCustom.IsChecked
        cmdImperial.IsChecked = Not cmdCustom.IsChecked
        recordUOM()
        Me.DataExplorer.SetUpColumnHeaderWithUnit()
    End Sub

    Private Sub APIUnitCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = GetCurrentEditor() IsNot Nothing
    End Sub
    Private Sub APIUnitCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        cmdAPI.IsChecked = True
        cmdMetric.IsChecked = Not cmdAPI.IsChecked
        cmdImperial.IsChecked = Not cmdAPI.IsChecked
        cmdCustom.IsChecked = Not cmdAPI.IsChecked
        recordUOM()
        Me.DataExplorer.SetUpColumnHeaderWithUnit()
    End Sub

    Private Function ConvertUom(ByVal typeUOM As String) As String
        Dim strUnit As String = String.Empty
        Select Case typeUOM
            Case 0
                strUnit = "ImperialUnits_Id"
            Case 1
                strUnit = "MetricUnits_Id"
            Case 2
                strUnit = "ImperialUnits_Id"
            Case 3
                strUnit = "API_Units_Id"
            Case 4
                strUnit = "CustomUnits_Id"
        End Select
        Return strUnit
    End Function


    Private Sub recordUOM()
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing AndAlso Not editor.TemplateState Is Nothing Then
            If editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate OrElse editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template Then
                editor.TemplateState.MainDocumentState.UomType = CurrentUOMType
                editor.MainWindow.CurrentWellDefinition.WellUom = ConvertUom(CurrentUOMType)

                'TextUtility.ucBaseEditor.MainWindow.CurrentWellDefinition.WellUom = CurrentUOMType

                'Remark for add Get Unit (not used)
                '\\YFC 20120402 
                'UnitId = GetUnitId(CurrentUOMType)
                'AutoRefresh()
            End If
        End If
    End Sub

    'Remarks for add Get Unit (not used)
    '\\YFC 20120402
    'Private Function GetUnitId(ByVal pCurrentUOMType As UnitConvertor.UnitMeasurmentType) As String
    '    Dim strUnitId As String = String.Empty
    '    Select Case pCurrentUOMType
    '        Case UnitConvertor.UnitMeasurmentType.API
    '            strUnitId = "API_Units_Id"
    '        Case UnitConvertor.UnitMeasurmentType.Custom
    '            strUnitId = "CustomUnits_Id"
    '        Case UnitConvertor.UnitMeasurmentType.Imperial
    '            strUnitId = "ImperialUnits_Id"
    '        Case UnitConvertor.UnitMeasurmentType.Metric
    '            strUnitId = "MetricUnits_Id"
    '    End Select
    '    Return strUnitId
    'End Function

    'Private Sub AutoRefresh()
    '    If livePreviewState Then
    '        livePreviewState = False
    '        RefreshEditor()
    '    End If
    '    livePreviewState = True
    '    Me.cmdLivePreview.IsChecked = livePreviewState
    '    RefreshEditor()
    'End Sub
#End Region


#Region "Data Commands"

    Private Sub LivePreviewCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor = Me.GetCurrentEditor()
        If editor IsNot Nothing Then
            'If editor.TemplateState.MainDocumentState.WellId IsNot Nothing Then ' editor.ForPublishWellId IsNot Nothing Or editor.TemplateState.MainDocumentState.WellId IsNot Nothing Then
            '//ARS-20120210
            Dim src As RibbonToggleButton = e.OriginalSource
            If src.Name = cmdQuickLivePreview.Name Then
                Me.cmdLivePreview.IsChecked = Me.cmdQuickLivePreview.IsChecked
            Else
                Me.cmdQuickLivePreview.IsChecked = Me.cmdLivePreview.IsChecked
            End If
            '//end of ARS-20120210


            Me.QueueChangeLivePreview(editor, Me.cmdLivePreview.IsChecked)
            'Else
            '    Me.cmdLivePreview.IsChecked = False
            'End If

        End If
    End Sub

    'Public Sub RefreshEditor()
    '    Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
    '    If Not editor Is Nothing Then
    '        If editor.TemplateState IsNot Nothing Then
    '            editor.txControl.Focus()
    '            editor.DoMerge()
    '            editor.txControl.Focus()
    '        End If
    '    End If
    'End Sub
    Private Sub LivePreviewCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
        'If Me.CurrentWellDefinition Is Nothing Then
        '    e.CanExecute = False
        'Else
        '    e.CanExecute = True
        'End If

    End Sub
#End Region

#Region "Format Commands"
    Private Sub FormatCharCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.FontDialog()

        End If

    End Sub

    Private Sub FormatCharCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub FormatParaCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ParagraphFormatDialog()

        End If

    End Sub

    Private Sub FormatParaCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub FormatPainterCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.FormattPainter()

        End If

    End Sub

    Private Sub FormatPainterCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub StylesCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.FormattingStylesDialog()

        End If

    End Sub

    Private Sub StylesCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub FormatTabsCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.TabDialog()
        End If
    End Sub

    Private Sub FormatTabsCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub FormatPageCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.SectionFormatDialog(0)
        End If
    End Sub

    Private Sub FormatPageCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub FormatSectionCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.SectionFormatDialog(2)
        End If
    End Sub


    Private Sub FormatSectionCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub FormatHeaderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.SectionFormatDialog(1)
        End If
    End Sub

    Private Sub FormatHeaderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub FormatPageNumberCommandCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Private Sub FormatPageNumberCommandExecuted(ByVal sender As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor = Me.GetCurrentEditor()
        If editor IsNot Nothing Then
            editor.CullSectionState()
            Dim currentSection = editor.txControl.Sections.GetItem()

            Dim model = New ViewModels.FormatPageNumber.FormatPageNumberDialogViewModel(editor.TemplateState.MainDocumentState, currentSection.Number)
            Dim dialog = New FormatPageNumberDialog(model) With {.Owner = Application.Current.MainWindow}

            If dialog.ShowDialog() Then
                For Each section In model.Sections.Sections
                    editor.UpdateSectionPageNumber(section.Number, section.StartPageNumber, section.NumberFormat)
                Next
            End If
        End If
    End Sub

    Private Sub FormatImageCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()
            editor.txControl.ImageAttributesDialog()

        End If
    End Sub

    Private Sub FormatImageCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            e.CanExecute = Not editor.txControl.Images.GetItem Is Nothing
        Else
            e.CanExecute = False
        End If

    End Sub

    Private Sub FormatTextColorCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.txControl.Focus()

            Select Case e.Parameter
                Case "TEXT"
                    editor.Format_TextColor()
                Case "TEXTBACKGROUND"
                    editor.Format_TextbackgroundColor()
                Case "DOCUMENTBACKGROUND"
                    editor.Format_DocumentBackgroundColor()

            End Select


        End If
    End Sub

    Private Sub FormatTextColorCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


#End Region

#Region "Database Commands"
    Private Sub ChangeDatabaseCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        'check for any documents change not allowed if documents have been loaded
        If documentsHost.Items.Count > 0 Then
            MsgBox("Please close all documents prior to setting a new database.", MsgBoxStyle.Exclamation)
            Exit Sub
        End If

        Me.CurrentWellDefinition = Nothing
        txtCurrentWell.Text = "well not set"


        Dim loginWindow As New RWebLoginWindow

        If loginWindow.ShowDialog = True Then

            Dim userloginWindow As New LoginWindow

            If userloginWindow.ShowDialog = True Then
                My.Settings.LastWellID = String.Empty
                My.Settings.LastHoleID = String.Empty
                'add YFC 20120721
                My.Settings.LastDGRDate = String.Empty
                My.Settings.LastDGRDateKey = String.Empty 'YFC 20130107

                'My.Settings.LastReportVersion = String.Empty 'YFC 20130522
                My.Settings.LastQueryLessonLearned = String.Empty 'YFC 20130522


                My.Settings.Save()
                setUpDataRepository()
                Repository.InitialiseRepository(currentRWebUser)
                updateStatusBar()
                setUpDataExplorer()
                setUpFieldExplorer()

            End If

        End If

    End Sub

    Private Sub ChangeDatabaseCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = documentsHost.Items.Count = 0
    End Sub


    Public Event RefreshDataCombo()
    Protected Overridable Sub OnRefreshDataCombo()
        RaiseEvent RefreshDataCombo()
    End Sub


    Private Sub RefreshDatabaseCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        '//ARS-Task-999c

        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()

        If editor IsNot Nothing Then    '//ARS-20111201
            If editor.LivePreview Then
                'Update YFC 20121226
                '--------------------------------------------------
                Me.cmdLivePreview.IsChecked = False
                Me.cmdQuickLivePreview.IsChecked = False
                Me.QueueChangeLivePreview(editor, False)
                '--------------------------------------------------

                'MessageBox.Show("Please turn off Live Preview to Refresh Data", "Information", MessageBoxButtons.OK, MessageBoxIcon.Information)
                'Return
            End If
        End If

        Me.Repository.LoadProjects() 'YFC 20211029
        'Dim model = ViewModels.ProjectSelection.ProjectSelectionDialogViewModel.CreateWellSelection(Me.Repository.ProjectList, True, Me.CurrentWellDefinition, Me.Repository.dbConnectionString, Me.Repository.CurrentUser.UserId)
        'model.SelectDgrDate.DgrParameterList = Aggregate dp In CurrentWellDefinition.DGRParameterList
        '                                    Select New DatasetParameterViewModel(dp)
        '                                    Into ToList()



        'Dim model = ViewModels.ProjectSelection.ProjectSelectionDialogViewModel.CreateWellSelection(Me.Repository.ProjectList, True, Me.CurrentWellDefinition, Me.Repository.dbConnectionString, Me.Repository.CurrentUser.UserId)
        'Dim wellDefinition = model.SelectWell.SelectedWell.WellDefinition
        'If wellDefinition IsNot Nothing Then
        '    wellDefinition.LoadDailyGeologicalReportParameters(CType(Application.Current.MainWindow, RWebReportingWindow).Repository)

        '    model.SelectDgrDate.DgrParameterList = Aggregate dp In wellDefinition.DGRParameterList
        '                                        Select New DatasetParameterViewModel(dp)
        '                                        Into ToList()

        '    model.SelectDgrDate.SelectedIndex = model.SelectDgrDate.DgrParameterList.Count() - 1


        'End If

        'Me.SelectWell(False) 'YFC 20211029

        'just clear out any cached datastores
        Repository.RefreshDataStores()
        'Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        Dim dgrDP As DatasetParameter = Me.DataExplorer.SelectedParameter

        If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing AndAlso editor.TemplateState.MainDocumentState.DocType <> ucBaseEditor.DocumentType.Document AndAlso editor.DocumentWellDefinition IsNot Nothing Then
            Me.CurrentWellDefinition = editor.DocumentWellDefinition

            If Not LoadingDatabase Then
                Repository.PopulateCategories(CurrentWellDefinition)
                refreshSearchControl()

                Me.GetCurrentEditor().RefreshEditor()
            End If
        End If

        OnRefreshDataCombo()
        Me.cmdRefreshDatabase.IsChecked = False
    End Sub

    Private Sub RefreshDatabaseCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub SelectProjectCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        e.CanExecute = editor Is Nothing OrElse (editor.TemplateState IsNot Nothing AndAlso editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate)
    End Sub
    Private Sub SelectProjectCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim selection = Me.SelectWell(False)
        If selection Is Nothing Then
            Exit Sub
        End If

        Me.CurrentWellDefinition = selection.WellDefn
        ' ''''' Remark sementara
        Me.wellSelectionChanged()
    End Sub

    Private Function SelectWell(ByVal isDgrTemplate As Boolean) As SelectionState
        Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait  'YFC Awal Cursor Wait

        Dim model = ViewModels.ProjectSelection.ProjectSelectionDialogViewModel.CreateWellSelection(Me.Repository.ProjectList, isDgrTemplate, Me.CurrentWellDefinition, Me.Repository.dbConnectionString, Me.Repository.CurrentUser.UserId)

        Dim view = New ProjectSelectionWindow(model)
        view.Owner = Me

        Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait

        If view.ShowDialog() Then

            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

            Dim selection = New SelectionState()

            Dim selectedWell = model.SelectWell.SelectedWell
            Dim selectedWellMulti = model.SelectWell.SelectedWellMulti
            If selectedWell IsNot Nothing Then
                selection.WellDefn = selectedWell.WellDefinition

                For intI As Integer = 0 To selectedWellMulti.Count - 1
                    selection.WellDefnMulti.Add(selectedWellMulti(intI).WellDefinition)
                Next

                ' ''YFC 20120523
                ''Repository.CurrentWell.WellDefn = selectedWell.WellDefinition
            End If



            Dim selectedDgrDate = model.SelectDgrDate.SelectedDgrParameter
            If selectedDgrDate IsNot Nothing Then
                selection.DgrParameter = selectedDgrDate

                ''YFC 20130613 Add DGR Date To Current Well Definition ------
                'selection.WellDefn.DGRDate = selection.DgrParameter.ParameterDescription
                'selection.WellDefn.DGRDateKey = selection.DgrParameter.ParameterKey
                ''YFC 20130613
            End If

            Mouse.OverrideCursor = Input.Cursors.Arrow  'Add YFC Akhir Mouse Wait

            Return selection
        Else
            Return Nothing
        End If
    End Function

    

    

    Private Function SelectTemplate(ByVal isDgrTemplate As Boolean) As String
        'Dim folder = Me.GetMasterTemplateFolderLocation(isDgrTemplate)

        Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait

        If Me.Repository.CurrentWell Is Nothing Then
            Dim selection = Me.SelectWell(isDgrTemplate)
            If selection Is Nothing Then
                Return Nothing
            End If

            selection.WellDefn.HoleIdMulti = New ObservableCollection(Of String)
            selection.WellDefn.WellNameMulti = New ObservableCollection(Of String)
            Dim idGuid As String = String.Empty
            For intI As Integer = 0 To selection.WellDefnMulti.Count - 1
                If idGuid <> selection.WellDefnMulti(intI).HoleId Then
                    idGuid = selection.WellDefnMulti(intI).HoleId
                    selection.WellDefn.HoleIdMulti.Add(selection.WellDefnMulti(intI).HoleId)
                    selection.WellDefn.WellNameMulti.Add(IIf(selection.WellDefnMulti(intI).WellType.ToUpper.Trim = "MAIN", selection.WellDefnMulti(intI).WellName, selection.WellDefnMulti(intI).WellType))
                End If

            Next

            'Me.CurrentWellDefinition = Repository.GetWellDefinition(editor.TemplateState.MainDocumentState.WellId, editor.TemplateState.MainDocumentState.HoleID)

            Me.Repository.PopulateCategories(selection.WellDefn)
        End If
        

        Dim model = New ViewModels.TemplateSelection.SelectTemplateDialogViewModel(isDgrTemplate)

        Dim wellWindow = New SelectTemplateDialogView(model) With {.Owner = Application.Current.MainWindow}

        Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait

        If Not wellWindow.ShowDialog() Then
            Return Nothing
        End If


        Dim fileInfo As FileInfoViewModel = CType(model.TemplateList.FileCollection1.CurrentItem, FileInfoViewModel)
        Me.Repository.CurrentWell.WellDefn.CategoryTemplate = fileInfo.Type
        
        Dim selectedFile = model.TemplateList.SelectedFileInfo

        If selectedFile IsNot Nothing Then
            Return selectedFile.FullName
        Else
            Return Nothing
        End If
    End Function

    'Private Function SelectAllReportTemplate() As String
    '    Dim selection = Me.SelectWell()

    'End Function

    Private Function GetFolder(ByVal path As String) As ObservableCollection(Of GroupTemplate)
        Dim currGroup As GroupTemplate
        Dim currGroupList As New ObservableCollection(Of GroupTemplate)
        Dim di As DirectoryInfo = New DirectoryInfo(path) '"C:\Program Files (x86)\RWEB5\Reports\")
        Dim dirInfos As DirectoryInfo() = di.GetDirectories("*.*")

        For i As Integer = 0 To dirInfos.Count - 1
            currGroup = New GroupTemplate(path & "\" & dirInfos(i).Name, dirInfos(i).Name)
            currGroupList.Add(currGroup)
        Next

        Return currGroupList
    End Function


    Private Function SelectTemplateAndWell(ByVal isDgr As Boolean) As TemplateAndWellSelection

        Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait
        Dim folder = Me.GetMasterTemplateFolderLocation(isDgr)

        TemplateManager.GetTemplates(folder)
        ''Add YFC 20150204 -- Add Group Template
        'Dim GroupTemplateList As New ObservableCollection(Of GroupTemplate)
        'GroupTemplateList = Me.GetFolder(folder)

        'Add YFC 20150204 -- Add Group Template
        Dim wellName As String = String.Empty
        If Me.FirstCurrentWellDefinition IsNot Nothing Then
            wellName = Me.CurrentWellDefinition.WellName
            Me.CurrentWellDefinition = Me.FirstCurrentWellDefinition
            txtCurrentWell.Text = String.Format("Well: {0}", wellName)
            'Me.CurrentWellDefinition.WellName = wellName
            'initialiseCurrentWell()
        End If

        Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, isDgr, Me.CurrentWellDefinition, Me.Repository.dbConnectionString, Me.Repository.CurrentUser.UserId)
        'Dim model = New ViewModels.TemplateSelection.SelectTemplateAndWellDialogViewModel(Me.Repository.ProjectList, GroupTemplateList, isDgr, Me.CurrentWellDefinition)


        Dim view = New SelectTemplateAndWellDialogView(model)
        view.Owner = Me

        Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait
        If Not view.ShowDialog() Then
            Return Nothing
        End If

        Return New TemplateAndWellSelection(model)
    End Function

    Private Function GetMasterTemplateFolderLocation(ByVal isDgr As Boolean) As String
        If isDgr Then
            Return My.Settings.MasterDGRTemplateFolderLocation
        Else
            Return My.Settings.MasterTemplateFolderLocation
        End If
    End Function

    Private Sub OpenMasterTemplateFolderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        If Not String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) Then
            If My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation) Then
                Process.Start(My.Settings.MasterTemplateFolderLocation)
                'Shell(String.Format("explorer.exe {0}", My.Settings.MasterTemplateFolderLocation), AppWinStyle.MaximizedFocus)
            Else
                MessageBox.Show("Master template folder has not been set")
            End If
        Else
            MessageBox.Show("Master template folder has not been set")
        End If



    End Sub

    Private Sub OpenMasterTemplateFolderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        If currentRWebUser IsNot Nothing AndAlso currentRWebUser.UserSecurityLevel.Level = 1 Then
            'If Not currentRWebUser Is Nothing AndAlso currentRWebUser.UsrSecurityType = RWebUser.SecurityType.Ops Then
            e.CanExecute = True
        Else
            e.CanExecute = True
        End If

    End Sub



    Private Sub ChangeTemplateFolderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        showOptionsWindow()
    End Sub

    Private Sub ChangeTemplateFolderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Private Sub showOptionsWindow()
        Dim w As New AppSettingsWindow
        w.Owner = Application.Current.MainWindow
        If Not currentRWebUser Is Nothing AndAlso currentRWebUser.UserSecurityLevel.Level = 1 Then
            'If Not currentRWebUser Is Nothing AndAlso currentRWebUser.UsrSecurityType = RWebUser.SecurityType.Ops Then
            w.btnSetMasterTemplateFolder.IsEnabled = True
            w.btnSetMasterDailyTemplateFolder.IsEnabled = True
        Else
            w.btnSetMasterTemplateFolder.IsEnabled = False
            w.btnSetMasterDailyTemplateFolder.IsEnabled = False
        End If
        w.ShowDialog()
    End Sub


    'YFC 20120920
    Private Sub showOptionsWindow1()
        Dim w As New AppSettingsWindows2
        w.Owner = Application.Current.MainWindow
        w.WindowStartupLocation = System.Windows.WindowStartupLocation.CenterScreen
        w.ShowDialog()
    End Sub
#End Region

#Region "Headers"
    Private Sub AddNewHeaderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim selectedHF As HeaderFooter = Nothing

            Select Case e.Parameter
                Case "HEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Add(HeaderFooterType.Header)
                    selectedHF = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header)

                Case "FIRSTPAGEHEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Add(HeaderFooterType.FirstPageHeader)
                    selectedHF = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader)

                Case "FOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Add(HeaderFooterType.Footer)
                    selectedHF = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer)

                Case "FIRSTPAGEFOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Add(HeaderFooterType.FirstPageFooter)
                    selectedHF = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter)
            End Select

            If Not selectedHF Is Nothing Then
                selectedHF.Activate()
                selectedHF.ApplicationFields.Clear(False)
            End If

        End If
    End Sub

    Private Sub AddNewHeaderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Try
                Dim hfHeaderFooter As HeaderFooter = Nothing
                Select Case e.Parameter
                    Case "HEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header)
                    Case "FIRSTPAGEHEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader)
                    Case "FOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer)
                    Case "FIRSTPAGEFOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter)
                End Select
                e.CanExecute = hfHeaderFooter Is Nothing

            Catch ex As Exception
                e.CanExecute = False
            End Try

        Else
            e.CanExecute = False
        End If
    End Sub


    Private Sub DeleteHeaderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then

            Select Case e.Parameter
                Case "HEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Remove(HeaderFooterType.Header)
                Case "FIRSTPAGEHEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Remove(HeaderFooterType.FirstPageHeader)
                Case "FOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Remove(HeaderFooterType.Footer)
                Case "FIRSTPAGEFOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.Remove(HeaderFooterType.FirstPageFooter)
            End Select
        End If
    End Sub

    Private Sub DeleteHeaderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Try
                Dim hfHeaderFooter As HeaderFooter = Nothing
                Select Case e.Parameter
                    Case "HEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header)
                    Case "FIRSTPAGEHEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader)
                    Case "FOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer)
                    Case "FIRSTPAGEFOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter)
                End Select
                e.CanExecute = hfHeaderFooter IsNot Nothing
            Catch ex As Exception
                e.CanExecute = False
            End Try

        Else
            e.CanExecute = False
        End If
    End Sub


    Private Sub ActivateHeaderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Select Case e.Parameter
                Case "HEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header).Activate()
                Case "FIRSTPAGEHEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader).Activate()
                Case "FOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer).Activate()
                Case "FIRSTPAGEFOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter).Activate()
            End Select
        End If
    End Sub

    Private Sub ActivateHeaderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Try
                Dim hfHeaderFooter As HeaderFooter = Nothing
                Select Case e.Parameter
                    Case "HEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header)
                    Case "FIRSTPAGEHEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader)
                    Case "FOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer)
                    Case "FIRSTPAGEFOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter)
                End Select

                e.CanExecute = hfHeaderFooter IsNot Nothing
            Catch ex As Exception
                e.CanExecute = False
            End Try

        Else
            e.CanExecute = False
        End If
    End Sub

    Private Sub DeActivateHeaderCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Select Case e.Parameter
                Case "HEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header).Deactivate()
                Case "FIRSTPAGEHEADER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader).Deactivate()
                Case "FOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer).Deactivate()
                Case "FIRSTPAGEFOOTER"
                    editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter).Deactivate()
            End Select

        End If
    End Sub

    Private Sub DeActivateHeaderCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Try
                Dim hfHeaderFooter As HeaderFooter = Nothing
                Select Case e.Parameter
                    Case "HEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Header)
                    Case "FIRSTPAGEHEADER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageHeader)
                    Case "FOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.Footer)
                    Case "FIRSTPAGEFOOTER"
                        hfHeaderFooter = editor.txControl.Sections.GetItem.HeadersAndFooters.GetItem(HeaderFooterType.FirstPageFooter)
                End Select

                e.CanExecute = hfHeaderFooter IsNot Nothing
            Catch ex As Exception
                e.CanExecute = False
            End Try

        Else
            e.CanExecute = False
        End If
    End Sub


    Private Sub InsertPageNumberCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If editor IsNot Nothing Then
            Dim model = New ViewModels.FormatPageNumber.InsertPageNumberDialogViewModel(Nothing, NumberFormat.ArabicNumbers)
            Dim dialog As New InsertPageNumberDialog(model) With {.Owner = Me}
            If dialog.ShowDialog = True Then
                editor.InsertPageNumberField()
                editor.UpdateSectionPageNumber(editor.txControl.Sections.GetItem().Number, model.PageNumberType.StartNumber, model.NumberFormat.SelectedNumberFormat)
            End If
        End If
    End Sub

    Private Sub InsertPageNumberCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        e.CanExecute = editor IsNot Nothing AndAlso editor.RecentHeaderFooter() IsNot Nothing




    End Sub

#End Region


    Private Shared Function GetEditorFromDocumentContent(ByVal documentContent As DocumentContent) As ucBaseEditor
        If documentContent Is Nothing Then Throw New ArgumentNullException("documentContent")
        Dim host = TryCast(documentContent.Content, WindowsFormsHost)
        If host Is Nothing Then
            Return Nothing
        Else
            Return TryCast(host.Child, ucBaseEditor)
        End If
    End Function

    Public Function GetCurrentEditor() As TextUtility.ucBaseEditor Implements IRWebReportingWindow.GetCurrentEditor
        If Me.documentsHost Is Nothing Then Return Nothing

        'For intI As Integer = 0 To Me.documentsHost.Items.Count - 1

        'Next

        Dim dc = TryCast(Me.documentsHost.SelectedItem, DocumentContent)
        If dc Is Nothing Then Return Nothing

        Return RWebReportingWindow.GetEditorFromDocumentContent(dc)
    End Function

    Private Sub RefreshDocumentsContainer()
        Try
            Dim editor As TextUtility.ucBaseEditor
            Dim newFileName As String = String.Empty
            If Not documentsHost.SelectedItem Is Nothing Then
                If TypeOf documentsHost.SelectedItem Is DocumentContent Then
                    Dim dc As DocumentContent = documentsHost.SelectedItem
                    Dim host As WindowsFormsHost = dc.Content
                    editor = host.Child
                    dc.Title = editor.DocumentShortTitle
                    newFileName = editor.DocumentLongTitle
                End If
            End If

            Dim i As Integer = 0
            Dim found As Boolean = False
            For Each dc As DocumentContent In documentsHost.Items

                If CType(documentsHost.SelectedItem, DocumentContent).Equals(dc) Then
                    'ignore
                Else
                    Dim host As WindowsFormsHost = dc.Content
                    editor = host.Child
                    If editor.DocumentLongTitle = newFileName AndAlso newFileName <> "[untitled.rwx]" Then
                        found = True
                        Exit For
                    End If
                End If

                i += 1
            Next
            If found Then
                documentsHost.RemoveContent(i)
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub





#Region "Template Field Routines"

    Public Shared InsertFieldItemCommand As New RoutedCommand()
    Private Sub InsertFieldItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Try
            Dim insertItemMessage = TryCast(e.Parameter, InsertItemMessage)
            If insertItemMessage IsNot Nothing Then
                Dim editor As TextUtility.ucBaseEditor = Me.GetCurrentEditor()
                'YFC 20120806
                Dim msg = TryCast(e.Parameter, InsertItemMessage)
                If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing Then
                    If editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Document Then
                        MessageBox.Show("Cannot insert data items into a document")
                    Else
                        editor.txControl.Focus()
                        'editor.SuspendUndoBuffer(True)

                        'YFC 20120806
                        msg.SelectedCategory = Repository.CurrentWell.GetCategory(msg.FieldDefCol(0).TableName)

                        editor.InsertMergeField(insertItemMessage)


                        If editor.LivePreview Then
                            editor.DoMerge()
                        End If
                        'editor.SuspendUndoBuffer(False)
                    End If
                End If
            End If
        Catch ex As Exception
            'Logger.Log(ex)
            'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        End Try

    End Sub
    Private Sub InsertFieldItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    '------------------------------------------------------------------------------------------------------------------------------------
    'Add YFC 20130701
    '------------------------------------------------------------------------------------------------------------------------------------
    Public Shared InsertCustomFieldItemCommand As New RoutedCommand()
    Private Sub InsertCustomFieldItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim insertItemMessage = TryCast(e.Parameter, InsertItemMessage)
        If insertItemMessage IsNot Nothing Then
            editor = Me.GetCurrentEditor()
            'YFC Remark
            'Dim editor As TextUtility.ucBaseEditor = Me.GetCurrentEditor()

            Dim msg = TryCast(e.Parameter, InsertItemMessage)
            If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing Then
                If editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Document Then
                    MessageBox.Show("Cannot insert data items into a document")
                Else
                    editor.txControl.Focus()

                    msg.SelectedCategory = Repository.CurrentWell.GetCategory(msg.FieldDefCol(0).TableName)

                    editor.InsertMergeCustomField(insertItemMessage)


                    If editor.LivePreview Then
                        editor.DoMerge()
                    End If

                End If
            End If
        End If
    End Sub
    Private Sub InsertCustomFieldItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub
    '------------------------------------------------------------------------------------------------------------------------------------

    Public Shared InsertTableItemCommand As New RoutedCommand()
    Private Sub InsertTableItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Try
            Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()

            If editor IsNot Nothing AndAlso editor.TemplateState IsNot Nothing Then
                If editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Document Then
                    MessageBox.Show("Cannot insert data items into a document")
                Else
                    Dim msg = TryCast(e.Parameter, InsertItemMessage)
                    If msg IsNot Nothing Then
                        If editor.txControl.Tables.CanAdd Then
                            Select Case msg.MessageType
                                Case InsertItemMessage.ItemType.Table
                                    Dim tableAdded As Boolean

                                    'YFC 20120806
                                    msg.SelectedCategory = Repository.CurrentWell.GetCategory(msg.FieldDefCol(0).TableName)

                                    tableAdded = editor.insertTable(e.Parameter)

                                    If tableAdded AndAlso editor.LivePreview Then
                                        editor.DoMerge()
                                    End If
                            End Select
                        Else
                            Windows.MessageBox.Show("Table cannot be inserted at this position")

                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            'Logger.Log(ex)
            'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

            MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        End Try

    End Sub


    Public Shared UpdateDocumentParametersCommand As New RoutedCommand()
    Private Sub UpdateDocumentParametersCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            editor.UpdateAllParameters(e.Parameter)

            RaiseEvent CurrentEditorChanged(Me, EventArgs.Empty)
        End If
    End Sub
    Private Sub UpdateDocumentParametersCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


    Private Sub InsertTableItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub


    Public Shared DeleteFieldItemCommand As New RoutedCommand()
    Private Sub DeleteFieldItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If editor IsNot Nothing Then
            Dim field As MergeFieldItem = e.Parameter
            editor.DeleteMergeField(field)
        End If
    End Sub
    Private Sub DeleteFieldItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Public Shared DeleteTableItemCommand As New RoutedCommand()
    Private Sub DeleteTableItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim mTable As MergeTable = e.Parameter
            editor.DeleteTable(mTable)
        End If
    End Sub
    Private Sub DeleteTableItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Public Shared LocateFieldItemCommand As New RoutedCommand()
    Private Sub LocateFieldItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim field As MergeFieldItem = e.Parameter
            editor.Locate(field.FieldId)

        End If
    End Sub
    Private Sub LocateFieldItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Public Shared LocateTableItemCommand As New RoutedCommand()
    Private Sub LocateTableItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Dim mTable As MergeTable = e.Parameter
            editor.LocateTable(mTable)
        End If
    End Sub
    Private Sub LocateTableItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = Me.GetCurrentEditor() IsNot Nothing
    End Sub

    Public Shared SelectFieldItemCommand As New RoutedCommand()
    Private Sub SelectFieldItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        If TypeOf e.Parameter Is MergeField Then
            Dim selectedID As Integer = DirectCast(e.Parameter, MergeField).ApplicationField.ID
            For Each mf In Me.FieldExplorer.FieldList.Fields
                If mf.FieldId.Equals(selectedID) Then
                    Dim match As Boolean = True
                    Me.FieldExplorer.FieldList.SelectedField = mf
                    Exit For
                End If

            Next

            For Each mc In Me.FieldExplorer.CustomFieldList.CustomFields
                If mc.FieldId.Equals(selectedID) Then
                    Dim match As Boolean = True
                    Me.FieldExplorer.CustomFieldList.CustomSelectedField = mc
                    Exit For
                End If

            Next


        End If
    End Sub
    Private Sub SelectFieldItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub

    Public Shared SelectTableItemCommand As New RoutedCommand()
    Private Sub SelectTableItemCmdExecuted(ByVal target As Object, ByVal e As ExecutedRoutedEventArgs)
        If e.Parameter > 0 Then
            Dim selectedID As Integer = e.Parameter
            For Each mt In Me.FieldExplorer.TableList.Tables
                If mt.DataTableID.Equals(selectedID) Then
                    Dim match As Boolean = True
                    Me.FieldExplorer.TableList.SelectedTable = mt
                    Exit For
                End If

            Next


        End If
    End Sub
    Private Sub SelectTableItemCmdCanExecute(ByVal sender As Object, ByVal e As CanExecuteRoutedEventArgs)
        e.CanExecute = True
    End Sub


#End Region



    Private Sub chkButtonbar_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()
        If Not editor Is Nothing Then
            Select Case sender.name.ToString

                Case "chkButtonbar"
                    If Me.chkButtonbar.IsChecked Then
                        editor.txControl.ButtonBar.Visible = True
                    Else
                        editor.txControl.ButtonBar.Visible = False
                    End If
                Case "chkStatusbar"
                    If Me.chkStatusbar.IsChecked Then
                        editor.txControl.StatusBar.Visible = True
                    Else
                        editor.txControl.StatusBar.Visible = False
                    End If
                Case "chkHruler"
                    If Me.chkHruler.IsChecked Then
                        editor.txControl.RulerBar.Visible = True
                    Else
                        editor.txControl.RulerBar.Visible = False
                    End If

                Case "chkVruler"
                    If Me.chkVruler.IsChecked Then
                        editor.txControl.VerticalRulerBar.Visible = True
                    Else
                        editor.txControl.VerticalRulerBar.Visible = False
                    End If

            End Select
        End If
    End Sub

    Private Sub documentsHost_SelectionChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.SelectionChangedEventArgs)
        Me.sbiDGRDate.Visibility = Windows.Visibility.Collapsed

        For Each removedDc In e.RemovedItems.OfType(Of DocumentContent)()
            Dim oldEditor = RWebReportingWindow.GetEditorFromDocumentContent(removedDc)
            RemoveHandler oldEditor.PropertyChanged, AddressOf editor_PropertyChanged
            oldEditor.RefreshParameter()    '//ARS-Task-999b
        Next

        Dim editor = GetCurrentEditor()

        If editor IsNot Nothing Then
            Me.txtDocumentType.Text = editor.GetDocumentType

            'If Not editor.DocumentWellDefinition Is Nothing Then
            'If Not editor.DocumentWellDefinition.ReportVersion Is Nothing Then
            '    CurrentWellDefinition.ReportVersion = editor.DocumentWellDefinition.ReportVersion
            'End If

            'If Not editor.DocumentWellDefinition.QueryLessonLearned Is Nothing Then
            '    CurrentWellDefinition.QueryLessonLearned = editor.DocumentWellDefinition.QueryLessonLearned
            'End If
            'End If

            If editor.DefaultDGRParameter IsNot Nothing AndAlso
                editor.TemplateState IsNot Nothing AndAlso
                editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Template Then

                Me.DataExplorer.IsDgrEnabled = False
                Me.txtDGRDate.Text = "DGR: " & editor.DefaultDGRParameter.ParameterDescription
                Me.sbiDGRDate.Visibility = Windows.Visibility.Visible
            Else
                Me.DataExplorer.IsDgrEnabled = True
            End If

            If Not editor.TemplateState Is Nothing AndAlso
                editor.TemplateState.MainDocumentState.DocType <> ucBaseEditor.DocumentType.Document AndAlso
                Not editor.DocumentWellDefinition Is Nothing Then
                Dim blnCurrentWellIsNull As Boolean = False

                '\\YFC 20120430 add filter well type 
                If CurrentWellDefinition Is Nothing OrElse CurrentWellDefinition.WellId <> editor.DocumentWellDefinition.WellId OrElse CurrentWellDefinition.WellType <> editor.DocumentWellDefinition.WellType Then 'OrElse CurrentWellDefinition.QueryLessonLearned <> editor.DocumentWellDefinition.QueryLessonLearned Then
                    CurrentWellDefinition = editor.DocumentWellDefinition


                    'For intI As Integer = 0 To editor.DocumentWellDefinitionMulti.Count - 1
                    '    CurrentWellDefinition.HoleIdMulti = editor.DocumentWellDefinitionMulti(intI).HoleIdMulti
                    '    CurrentWellDefinition.HoleIdMulti = editor.DocumentWellDefinitionMulti(intI).HoleIdMulti
                    'Next

                    If Not LoadingDatabase Then
                        Repository.PopulateCategories(CurrentWellDefinition)
                        refreshSearchControl()
                    End If
                    blnCurrentWellIsNull = True
                Else
                    blnCurrentWellIsNull = False
                End If

                'YFC 20120806

                If editor.TemplateState.MainDocumentState.DGRTemplate AndAlso editor.DefaultDGRParameter IsNot Nothing AndAlso blnCurrentWellIsNull = False Then
                    Me.DataExplorer.SelectedParameter = editor.DefaultDGRParameter

                    ''YFC 20120806
                    CurrentWellDefinition = editor.DocumentWellDefinition
                    'YFC 20120825
                    If editor.TemplateState.MainDocumentState.DocType <> ucBaseEditor.DocumentType.MasterTemplate And editor.TemplateState.MainDocumentState.DGRTemplate Then
                        CurrentWellDefinition.DGRDate = editor.DefaultDGRParameter.ParameterDescription
                        CurrentWellDefinition.DGRDateKey = editor.DefaultDGRParameter.ParameterKey 'YFC 20130107
                    Else
                        CurrentWellDefinition.DGRDate = Nothing
                        CurrentWellDefinition.DGRDateKey = Nothing 'YFC 20130107
                    End If

                    If Not LoadingDatabase Then
                        Repository.PopulateCategories(CurrentWellDefinition, True)
                        refreshSearchControl()

                    End If



                ElseIf editor.TemplateState.MainDocumentState.DGRTemplate AndAlso blnCurrentWellIsNull = False Then
                    'YFC 20120806
                    CurrentWellDefinition = editor.DocumentWellDefinition

                    If Not LoadingDatabase Then
                        Repository.PopulateCategories(CurrentWellDefinition, True)
                        refreshSearchControl()
                    End If

                ElseIf Not editor.TemplateState.MainDocumentState.DGRTemplate AndAlso blnCurrentWellIsNull = False Then
                    CurrentWellDefinition = editor.DocumentWellDefinition
                    CurrentWellDefinition.DGRDate = Nothing
                    CurrentWellDefinition.DGRDateKey = Nothing
                    CurrentWellDefinition.QueryLessonLearned = editor.TemplateState.MainDocumentState.QueryLessonLearned 'YFC 20130524


                    If Not LoadingDatabase Then
                        Repository.PopulateCategories(CurrentWellDefinition, True)
                        refreshSearchControl()
                    End If

                End If


            End If

            Me.cmdLivePreview.IsChecked = editor.LivePreview
            Me.cmdQuickLivePreview.IsChecked = editor.LivePreview 'YFC 20130107

            AddHandler editor.PropertyChanged, AddressOf editor_PropertyChanged
            RaiseEvent CurrentEditorChanged(Me, EventArgs.Empty)
        Else
            Me.cmdLivePreview.IsChecked = False
        End If
    End Sub

    Private Sub editor_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
        Dim editor = TryCast(sender, ucBaseEditor)
        If editor IsNot Nothing AndAlso e.PropertyName = "LivePreview" Then
            Me.cmdLivePreview.IsChecked = editor.LivePreview
            Me.cmdQuickLivePreview.IsChecked = editor.LivePreview
        End If

    End Sub

    Private Sub QueueChangeLivePreview(ByVal editor As ucBaseEditor, ByVal value As Boolean)
        Try
            Debug.Assert(editor IsNot Nothing)

            If Me.worker.IsBusy Then
                Dim x As RunWorkerCompletedEventHandler = Sub(sender, eventArgs)
                                                              editor.LivePreview = value
                                                              RemoveHandler Me.worker.RunWorkerCompleted, x
                                                          End Sub
                AddHandler Me.worker.RunWorkerCompleted, x
            Else
                editor.LivePreview = value
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub dockManager_DocumentClosing(ByVal sender As System.Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles dockManager.DocumentClosing
        Dim editor = GetCurrentEditor()
        If editor IsNot Nothing Then
            editor.Close()  '//ARS-Task-999b
        End If
    End Sub

    Private Sub RibbonButton1_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles RibbonButton1.Click

    End Sub

    Private Sub Repository_ClassError(ByRef sender As Object, ByRef ex As Exception)
        If Not ex.Message.Contains("Window must be shown before extending glass") Then
            If (ex.InnerException IsNot Nothing) Then
                MsgBox(ex.Message & vbNewLine & ex.InnerException.Message, MsgBoxStyle.Exclamation, "Application Error")  'ARS-20121008
                Resume Next
            Else
                MsgBox(ex.Message, MsgBoxStyle.Exclamation, "Application Error")
                Resume Next
            End If
        End If
        
    End Sub

    Public Shared Sub MessageLogger(ByVal ex As Exception, Optional ByVal objDocumentHost As Object = Nothing)
        Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))

        If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            Logger.OpenLocationLogger()
        End If

        If objDocumentHost IsNot Nothing Then
            If objDocumentHost.SelectedItem IsNot Nothing Then
                objDocumentHost.RemoveContent(objDocumentHost.SelectedIndex)
            End If
        End If
    End Sub

    'Public Class DatasetParameterViewModel
    '    Public Property Description As String
    '    Public Property DatasetParameter As DatasetParameter

    '    Public Sub New(ByVal datasetParameter As DatasetParameter)
    '        Me.DatasetParameter = datasetParameter
    '        Me.Description = datasetParameter.ParameterDescription
    '    End Sub
    'End Class

    Private Sub cmdQuickLivePreview_Checked(ByVal sender As System.Object)

    End Sub
End Class
