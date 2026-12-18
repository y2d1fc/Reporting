Option Strict Off

Public Class AppSettingsWindows2
    Private appSettings As New UserSettingManager()

    Private Sub Window_Loaded(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles MyBase.Loaded
        Me.chkLaunchOnSave.IsChecked = My.Settings.LaunchDocumentViewerOnSave
        Me.chkDocEdit.IsChecked = My.Settings.AllowDocumentEditing
        Me.chkAutomaticLivePreview.IsChecked = My.Settings.AutomaticLivePreview
    End Sub

    'Private Sub btnClose_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnClose.Click
    '    Me.Close()
    'End Sub

    Private Sub btnClear_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnClear.Click
        appSettings.ClearRecentItemsList()
        MessageBox.Show("Recent items list cleared")
    End Sub

    Private Sub chkLaunchOnSave_Checked(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles chkLaunchOnSave.Checked, chkLaunchOnSave.Unchecked
        'My.Settings.LaunchDocumentViewerOnSave = Me.chkLaunchOnSave.IsChecked
        'My.Settings.Save()
    End Sub

    Private Sub chkDocEdit_Checked(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles chkDocEdit.Checked, chkDocEdit.Unchecked
        'My.Settings.AllowDocumentEditing = Me.chkDocEdit.IsChecked
        'My.Settings.Save()
    End Sub

    Private Sub chkAutomaticLivePreview_Checked(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles chkAutomaticLivePreview.Checked, chkAutomaticLivePreview.Unchecked
        'My.Settings.AutomaticLivePreview = Me.chkAutomaticLivePreview.IsChecked
        'My.Settings.Save()
    End Sub

    Private Sub btnOk_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnOk.Click
        My.Settings.LaunchDocumentViewerOnSave = Me.chkLaunchOnSave.IsChecked
        My.Settings.Save()

        My.Settings.AllowDocumentEditing = Me.chkDocEdit.IsChecked
        My.Settings.Save()

        My.Settings.AutomaticLivePreview = Me.chkAutomaticLivePreview.IsChecked
        My.Settings.Save()

        Me.Close()
    End Sub

    Private Sub btnCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs) Handles btnCancel.Click
        'Me.btnCancel.IsCancel = True
        Me.Close()


    End Sub
End Class
