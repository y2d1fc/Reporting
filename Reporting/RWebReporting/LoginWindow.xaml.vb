
Imports System.Data

Partial Public Class LoginWindow

    Private Sub cmdLogin_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Dim usr As RWebObjects.RWebUser = GetCurrentUser(Me.txtUserName.Text)
        Dim mainWindow As RWebReportingWindow = DirectCast(Application.Current.MainWindow, RWebReportingWindow)

        If Not usr Is Nothing Then
            If usr.UserPassword = Me.pwPassword.Password Then
                mainWindow.currentRWebUser = usr
                mainWindow.txtCurrentUser.Text = mainWindow.currentRWebUser.UserName

                My.Settings.LastUserName = Me.txtUserName.Text
                My.Settings.Save()

                Me.DialogResult = True
                Me.Close()
            Else
                Me.pwPassword.Clear()
                MessageBox.Show("Incorrect password", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
            End If


        Else
            MessageBox.Show("Invalid username", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        End If
    End Sub

    Private Function GetCurrentUser(ByVal username As String) As RWebObjects.RWebUser
        Dim mainWindow As RWebReportingWindow = DirectCast(Application.Current.MainWindow, RWebReportingWindow)
        Dim userlist As DataTable = mainWindow.Repository.ValidateUser(username, Me.pwPassword.Password)
        If Not userlist Is Nothing AndAlso userlist.Rows.Count > 0 Then
            Return New RWebObjects.RWebUser(userlist.Rows(0))
        Else
            Return Nothing
        End If
    End Function

    Public Function SetCurrentUser() As Boolean
        Dim usr As RWebObjects.RWebUser = GetCurrentUser(My.Settings.LastUserName)
        Dim mainWindow As RWebReportingWindow = DirectCast(Application.Current.MainWindow, RWebReportingWindow)

        If Not usr Is Nothing Then
            mainWindow.currentRWebUser = usr
            mainWindow.txtCurrentUser.Text = mainWindow.currentRWebUser.UserName
            Return True
        End If
        Return False
    End Function

    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.DialogResult = False
        Me.Close()
    End Sub

    Private Sub LoginWindow_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles Me.Loaded
        If Not String.IsNullOrEmpty(My.Settings.LastUserName) Then
            Me.txtUserName.Text = My.Settings.LastUserName
            Me.pwPassword.Focus()
        Else
            Me.txtUserName.Focus()
        End If

    End Sub
End Class
