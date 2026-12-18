Option Strict Off
Imports RWeb.Infrastructure.Configuration

Public Class AppSettingsWindow

    Private appSettings As New UserSettingManager()
    Private Const pathReport As String = "\Reports"


    Private Sub Window_Loaded(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles MyBase.Loaded
        Me.txtMasterTemplateFolder.Text = My.Settings.MasterTemplateFolderLocation
        Me.txtTemplateFolder.Text = My.Settings.TemplatesFolderLocation
        Me.txtMasterDailyTemplateFolder.Text = My.Settings.MasterDGRTemplateFolderLocation
        Me.txtDailyReportFolder.Text = My.Settings.DailyTemplatesFolderLocation

        'YFC 20220908 Add For Default Template Source From RWEB Application 
        Me.txtDefaultTemplateFolder.Text = My.Settings.DefaultTemplatesFolderLocation

        'YFC 20130213
        Me.chkWellReportFolder.IsChecked = False
        Me.chkDailyReportFolder.IsChecked = False
        Me.chkWellTemplateFolder.IsChecked = False
        Me.chkDailyTemplateFolder.IsChecked = False

        'YFC 20220908 Add For Default Template Source From RWEB Application 
        Me.chkDefaultTemplateFolder.IsChecked = False
        '---------------------------------------------

        'Me.chkLaunchOnSave.IsChecked = My.Settings.LaunchDocumentViewerOnSave
        'Me.chkDocEdit.IsChecked = My.Settings.AllowDocumentEditing
        'Me.chkAutomaticLivePreview.IsChecked = My.Settings.AutomaticLivePreview
    End Sub


    Private Sub btnSetMasterDailyTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnSetMasterTemplateFolder.Click
        'YFC 20130213
        Dim dirName As String = String.Empty
        Dim strAppFolder As String = appSettings.SetMasterTemplateFolderLocation(dirName)
        If Not (strAppFolder = String.Empty) Then
            Me.txtMasterTemplateFolder.Text = strAppFolder + pathReport + dirName
        End If

        Me.chkWellTemplateFolder.IsChecked = True
        '-----------------------------------------------------------------------

        'If appSettings.SetMasterTemplateFolderLocation() Then
        '    Me.txtMasterTemplateFolder.Text = My.Settings.MasterTemplateFolderLocation
        'End If
    End Sub

    Private Sub btnSetMasterTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnSetMasterDailyTemplateFolder.Click
        'YFC 20130213
        Dim dirName As String = String.Empty
        Dim strAppFolder As String = appSettings.SetMasterDailyTemplateFolderLocation(dirName)
        If Not (strAppFolder = String.Empty) Then
            Me.txtMasterDailyTemplateFolder.Text = strAppFolder + pathReport + dirName
        End If

        Me.chkDailyTemplateFolder.IsChecked = True
        '---------------------------------------------------------------------------

        'If appSettings.SetMasterDailyTemplateFolderLocation() Then
        '    Me.txtMasterDailyTemplateFolder.Text = My.Settings.MasterDGRTemplateFolderLocation
        'End If
    End Sub

    Private Sub btnSetTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnSetTemplateFolder.Click
        'YFC 20130213
        Dim dirName As String = String.Empty
        Dim strAppFolder As String = appSettings.SetTemplateFolderLocation(dirName)
        If Not (strAppFolder = String.Empty) Then
            Me.txtTemplateFolder.Text = strAppFolder + pathReport + dirName
        End If

        Me.chkWellReportFolder.IsChecked = True
        '------------------------------------------------------------------------------------

        'If appSettings.SetTemplateFolderLocation() Then
        '    Me.txtTemplateFolder.Text = My.Settings.TemplatesFolderLocation
        'End If
    End Sub

    Private Sub btnSetDailyFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnSetDailyTemplateFolder.Click
        'YFC 20130213
        Dim dirName As String = String.Empty
        Dim strAppFolder As String = appSettings.SetDailyReportFolderLocation(dirName)
        If Not (strAppFolder = String.Empty) Then
            Me.txtDailyReportFolder.Text = strAppFolder + pathReport + dirName
        End If

        Me.chkDailyReportFolder.IsChecked = True
        '------------------------------------------------------------------------------------

        'If appSettings.SetDailyReportFolderLocation() Then
        '    Me.txtDailyReportFolder.Text = My.Settings.DailyTemplatesFolderLocation
        'End If
    End Sub

    Private Sub btnSetDefaultTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnSetDefaultTemplateFolder.Click
        'YFC 20130213
        Dim dirName As String = String.Empty
        Dim strAppFolder As String = appSettings.SetDefaultTemplateFolderLocation(dirName)
        If Not (strAppFolder = String.Empty) Then
            Me.txtDefaultTemplateFolder.Text = strAppFolder + pathReport + dirName
        End If

        Me.chkDefaultTemplateFolder.IsChecked = True
        '-----------------------------------------------------------------------

        'If appSettings.SetMasterTemplateFolderLocation() Then
        '    Me.txtMasterTemplateFolder.Text = My.Settings.MasterTemplateFolderLocation
        'End If
    End Sub

    'Private Sub btnClose_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnClose.Click
    '    Me.Close()
    'End Sub

    'Private Sub btnClear_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnClear.Click
    '    appSettings.ClearRecentItemsList()
    '    MessageBox.Show("Recent items list cleared")
    '    ' CType(Application.Current.MainWindow, RWebReportingWindow).LoadMostRecentFiles()
    'End Sub

    Private Sub btnOpenTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOpenTemplateFolder.Click
        'YFC 20130213
        If Not String.IsNullOrEmpty(txtTemplateFolder.Text) Then
            If Not My.Computer.FileSystem.DirectoryExists(txtTemplateFolder.Text) Then
                My.Computer.FileSystem.CreateDirectory(txtTemplateFolder.Text)
            End If

            Process.Start(txtTemplateFolder.Text)
        End If
        '--------------------------------------------------------------------------------------

        'If Not String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) Then
        '    Process.Start(My.Settings.TemplatesFolderLocation)
        'End If
    End Sub

    Private Sub btnDailyTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOpenDailyTemplateFolder.Click
        'YFC 20130213
        If Not String.IsNullOrEmpty(txtDailyReportFolder.Text) Then
            If Not My.Computer.FileSystem.DirectoryExists(txtDailyReportFolder.Text) Then
                My.Computer.FileSystem.CreateDirectory(txtDailyReportFolder.Text)
            End If

            Process.Start(txtDailyReportFolder.Text)
        End If
        '----------------------------------------------------------------------------------------

        'If Not String.IsNullOrEmpty(My.Settings.DailyTemplatesFolderLocation) Then
        '    Process.Start(My.Settings.DailyTemplatesFolderLocation)
        'End If
    End Sub

    Private Sub btnOpenMasterTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOpenMasterTemplateFolder.Click
        'YFC 20130213
        If Not String.IsNullOrEmpty(txtMasterTemplateFolder.Text) Then
            If Not My.Computer.FileSystem.DirectoryExists(txtMasterTemplateFolder.Text) Then
                My.Computer.FileSystem.CreateDirectory(txtMasterTemplateFolder.Text)
            End If

            Process.Start(txtMasterTemplateFolder.Text)
        End If
        '----------------------------------------------------------------------------------------

        'If Not String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) Then
        '    Process.Start(My.Settings.MasterTemplateFolderLocation)
        'End If
    End Sub

    Private Sub btnOpenMasterDailyTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOpenMasterDailyTemplateFolder.Click
        'YFC 20130213
        If Not String.IsNullOrEmpty(txtMasterDailyTemplateFolder.Text) Then
            If Not My.Computer.FileSystem.DirectoryExists(txtMasterDailyTemplateFolder.Text) Then
                My.Computer.FileSystem.CreateDirectory(txtMasterDailyTemplateFolder.Text)
            End If

            Process.Start(txtMasterDailyTemplateFolder.Text)
        End If
        '----------------------------------------------------------------------------------------

        'If Not String.IsNullOrEmpty(My.Settings.MasterDGRTemplateFolderLocation) Then
        '    Process.Start(My.Settings.MasterDGRTemplateFolderLocation)
        'End If
    End Sub

    Private Sub btnOpenDefaultTemplateFolder_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOpenDefaultTemplateFolder.Click
        'YFC 20130213
        If Not String.IsNullOrEmpty(txtDefaultTemplateFolder.Text) Then
            If Not My.Computer.FileSystem.DirectoryExists(txtDefaultTemplateFolder.Text) Then
                My.Computer.FileSystem.CreateDirectory(txtDefaultTemplateFolder.Text)
            End If

            Process.Start(txtDefaultTemplateFolder.Text)
        End If
        '----------------------------------------------------------------------------------------

        'If Not String.IsNullOrEmpty(My.Settings.MasterDGRTemplateFolderLocation) Then
        '    Process.Start(My.Settings.MasterDGRTemplateFolderLocation)
        'End If
    End Sub

    'Private Sub chkLaunchOnSave_Checked(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles chkLaunchOnSave.Checked, chkLaunchOnSave.Unchecked
    '    My.Settings.LaunchDocumentViewerOnSave = Me.chkLaunchOnSave.IsChecked
    '    My.Settings.Save()
    'End Sub

    'Private Sub chkDocEdit_Checked(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles chkDocEdit.Checked, chkDocEdit.Unchecked
    '    My.Settings.AllowDocumentEditing = Me.chkDocEdit.IsChecked
    '    My.Settings.Save()
    'End Sub

    'Private Sub chkAutomaticLivePreview_Checked(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles chkAutomaticLivePreview.Checked, chkAutomaticLivePreview.Unchecked
    '    My.Settings.AutomaticLivePreview = Me.chkAutomaticLivePreview.IsChecked
    '    My.Settings.Save()
    'End Sub

    Private Sub btnOk_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOk.Click
        'YFC 20130213
        If chkWellTemplateFolder.IsChecked Then appSettings.SetSaveMasterTemplateFolderLocation(Me.txtMasterTemplateFolder.Text)
        If chkDailyTemplateFolder.IsChecked Then appSettings.SetSaveMasterDailyTemplateFolderLocation(Me.txtMasterDailyTemplateFolder.Text)
        If chkWellReportFolder.IsChecked Then appSettings.SetSaveTemplateFolderLocation(Me.txtTemplateFolder.Text)
        If chkDailyReportFolder.IsChecked Then appSettings.SetSaveDailyReportFolderLocation(Me.txtDailyReportFolder.Text)
        If chkDefaultTemplateFolder.IsChecked Then appSettings.SetSaveDefaultTemplateFolderLocation(Me.txtDefaultTemplateFolder.Text)

        '-----------------------------------------------------------------------------------------------------------------------

        ''YFC 20250103 Update Adtg Path Reporting dengan Folder Path di Reporting Config
        'Dim splitFolder() As String = Me.txtTemplateFolder.Text.Split("\")
        'Dim resultFolder As String = String.Empty
        'For intI As Integer = 0 To splitFolder.Count - 3
        '    If intI = 0 Then
        '        resultFolder = splitFolder(intI).ToString
        '    Else
        '        resultFolder = resultFolder + "\" + splitFolder(intI).ToString
        '    End If
        'Next
        'resultFolder = resultFolder + "\"

        'Dim configFilePath As String = String.Empty
        'configFilePath = System.IO.Path.Combine(
        '            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        '            RWeb.Infrastructure.Constants.Settings.RWeb5SettingFolderName, RWeb.Infrastructure.Constants.Settings.RWeb5SettingFileName)
        'RWeb5Configuration.Instance.Load(configFilePath)

        'Dim getData As String = RWeb5Configuration.Instance.GetValue("Crystal Reports")
        'RWeb5Configuration.Instance.SetValue("Crystal Reports", resultFolder)
        'RWeb5Configuration.Instance.Save()

        Me.Close()
    End Sub

    Private Sub btnCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnCancel.Click
        Me.Close()
    End Sub

    Private Sub chkDefaultTemplateFolder_Click(sender As Object, e As System.Windows.RoutedEventArgs) Handles chkDefaultTemplateFolder.Click
        'YFC 20130213
        Dim dirName As String = String.Empty
        Dim strAppFolder As String = appSettings.SetDefaultTemplateFolderLocation(dirName)
        If Not (strAppFolder = String.Empty) Then
            Me.txtMasterTemplateFolder.Text = strAppFolder + pathReport + dirName
        End If

        Me.chkWellTemplateFolder.IsChecked = True
        '-----------------------------------------------------------------------

        'If appSettings.SetMasterTemplateFolderLocation() Then
        '    Me.txtMasterTemplateFolder.Text = My.Settings.MasterTemplateFolderLocation
        'End If
    End Sub
End Class
