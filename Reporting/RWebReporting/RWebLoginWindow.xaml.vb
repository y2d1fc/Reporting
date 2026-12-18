Option Strict Off

Imports System.Data
Imports System.Data.Sql
Imports System.ComponentModel
Imports System.Data.SqlClient
Imports Microsoft.SqlServer.Management.Smo
Imports RWebObjects

Partial Public Class RWebLoginWindow

    Private worker As BackgroundWorker
    Private serverList As New List(Of String)()

    Public Sub New()

        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

    End Sub

    Private Sub cmdOk_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        If ValidDatabaseConnection() Then
            '==================================================================
            'Connection String di Encript YFC
            '==================================================================
            Dim cripto As New TextUtility.Cryptograph
            Dim ConnectionEncrypt As String = cripto.Encrypt(ConnectionString)
            My.Settings.LastConnectionStringUsed = ConnectionEncrypt
            '==================================================================

            'My.Settings.LastConnectionStringUsed = ConnectionString
            
            My.Settings.Save()

            Me.DialogResult = True
            Me.Close()
        Else
            MessageBox.Show("Unable to connect to database.", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        End If
    End Sub

    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.DialogResult = False
        Me.Close()
    End Sub

    Public ReadOnly Property ConnectionString() As String
        Get
            Return String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", cboServers.Text, cboDatabases.Text, txtUserName.Text, txtpassword.Password)
        End Get
    End Property

    Private Sub RWebLoginWindow_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles Me.Loaded
        worker = New BackgroundWorker()
        AddHandler worker.DoWork, AddressOf workerDoWork
        AddHandler worker.ProgressChanged, AddressOf progressChanged
        AddHandler worker.RunWorkerCompleted, AddressOf WorkerCompleted
        worker.WorkerSupportsCancellation = True
        worker.WorkerReportsProgress = True
        worker.RunWorkerAsync()

    End Sub

    Private Sub workerDoWork(ByVal sender As Object, ByVal e As ComponentModel.DoWorkEventArgs)

        Try
            Dim listOfServers As New List(Of String)

            Dim sqlServersTable As DataTable = SmoApplication.EnumAvailableSqlServers(False)

            For Each rowOfData As DataRow In sqlServersTable.Rows
                If worker.CancellationPending Then Return

                Dim serverName As String = rowOfData("Name").ToString()

                listOfServers.Add(serverName)

            Next

            listOfServers.Sort()
            worker.ReportProgress(25, listOfServers)

        Catch ex As Exception

            'MessageBox.Show("Unable to populate available database server, " + vbNewLine + "please fill connection information manually", "Information", MessageBoxButton.OK, MessageBoxImage.Information)
            Dim strErr As String = ex.Message

        End Try
    End Sub

    Private Sub progressChanged(ByVal sender As Object, ByVal e As ProgressChangedEventArgs)
        serverList = e.UserState
        Me.cboServers.ItemsSource = e.UserState

    End Sub

    Private Sub WorkerCompleted(ByVal sender As Object, ByVal e As RunWorkerCompletedEventArgs)
        Me.progressGrid.Visibility = Windows.Visibility.Collapsed
        Me.cmdCancelServerLoad.Visibility = Windows.Visibility.Collapsed
    End Sub

    Private Sub cmdCancelServerLoad_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        worker.CancelAsync()
        Me.progressGrid.Visibility = Windows.Visibility.Collapsed
        Me.cmdCancelServerLoad.Visibility = Windows.Visibility.Collapsed
    End Sub

    Private Sub cmdTestConnection_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        If ValidDatabaseConnection() Then
            MessageBox.Show("Connected successfully.")
        Else
            MessageBox.Show("Unable to connect to database.", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        End If

    End Sub

    Private Function ValidDatabaseConnection() As Boolean
        Dim conn As New SqlConnection
        conn.ConnectionString = ConnectionString
        Try
            conn.Open()

            Dim sql As String
            sql = "select DBVer_Major,DBVer_Minor,DBVer_Build from  dbo.tblAdmin"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(sql, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            DirectCast(Application.Current, RWebReporting.Application).DataBaseVersion = String.Format("{0}.{1}.{2}", dt.Rows(0).Item("DBVer_Major"), dt.Rows(0).Item("DBVer_Minor"), dt.Rows(0).Item("DBVer_Build"))

            reader.Close()
            cmd.Dispose()

            conn.Close()


        Catch ex As Exception

            Return False
        End Try

        Return True
    End Function

    Private Sub cboDatabases_DropDownOpened(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cboDatabases.DropDownOpened
        If cboDatabases.ItemsSource Is Nothing Then
            If Not cboServers.SelectedItem Is Nothing AndAlso Not String.IsNullOrEmpty(cboServers.SelectedItem) Then
                Dim dbs As List(Of String) = loadDatabases(cboServers.SelectedItem.ToString)
                If Not dbs Is Nothing Then
                    cboDatabases.ItemsSource = dbs
                End If
            End If
        End If
    End Sub

    Private Function loadDatabases(ByVal serverName As String) As List(Of String)
        Dim dbs As New List(Of String)
        Try
            Dim svr As Server = New Server(serverName)
            For Each db As Microsoft.SqlServer.Management.Smo.Database In svr.Databases
                dbs.Add(db.Name)
            Next
        Catch smoex As Exception
            MessageBox.Show(String.Format("Unable to connect to server {0}: {1}", serverName, smoex.Message), My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        End Try
        dbs.Sort()
        Return dbs
    End Function

    Private Sub cboServers_SelectionChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.SelectionChangedEventArgs) Handles cboServers.SelectionChanged
        cboDatabases.ItemsSource = Nothing
    End Sub
End Class
