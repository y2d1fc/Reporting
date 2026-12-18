Partial Public Class MasterTemplateFileWindow

    Private _fileName As String
    Private _folderLocation As String
    Private _typeTemplate As String
    Private _isDgr As Boolean
    Private _isSaveTemplate As Boolean

    Public Sub New()

        ' This call is required by the designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

    End Sub

    Public Sub New(ByVal folderLocation As String, ByVal isDgr As Boolean, Optional ByVal isSaveTemplate As Boolean = False)

        ' This call is required by the designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.
        _folderLocation = folderLocation
        _isDgr = isDgr
        _isSaveTemplate = isSaveTemplate

    End Sub

    Public Property FileName() As String
        Get
            Return _fileName
        End Get
        Set(ByVal value As String)
            _fileName = value
        End Set
    End Property

    Public Property TypeTemplate As String
        Get
            Return _typeTemplate
        End Get
        Set(ByVal value As String)
            _typeTemplate = value
        End Set
    End Property


    Private Sub cmdOk_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)

        If String.IsNullOrEmpty(Me.txtFileName.Text) Then
            Me.txtFileName.Focus()
            MessageBox.Show("Please enter a template name.", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        Else
            Dim fileOkay As Boolean = False
            FileName = Trim(txtFileName.Text)

            If Not FileName.Contains(".rwx") Or Not FileName.Contains(".RWX") Then
                FileName += ".rwx"
            End If

            TypeTemplate = cbTypeTemplate.SelectedValue.ToString().Trim()

            Dim fileStr = String.Format("{0}\{1}", _folderLocation, FileName)
            If My.Computer.FileSystem.FileExists(fileStr) Then
                If MessageBox.Show("A file by that name already exists. Do you wish to overwrite it?", "", MessageBoxButton.YesNo, MessageBoxImage.Question) = MessageBoxResult.Yes Then
                    fileOkay = True
                End If
            Else
                fileOkay = True
            End If

            If fileOkay Then
                Me.DialogResult = True
                Me.Close()
            End If

        End If




    End Sub

    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.DialogResult = False
        Close()
    End Sub

    Private Sub MasterTemplateFileWindow_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles Me.Loaded
        Me.txtFileName.Focus()
    End Sub

   
    Private Sub cbTypeTemplate_Loaded(ByVal sender As Object, ByVal e As System.Windows.RoutedEventArgs) Handles cbTypeTemplate.Loaded
        'add fill Combobox
        Dim data As List(Of String) = New List(Of String)

        If Not _isDgr Then
            data.Add("Stratigraphy")
            data.Add("Cuttings")
            data.Add("Coring")
            data.Add("Wireline Logging")
            data.Add("LWD")
            'data.Add("Lessons Learned")
            data.Add("Well Events")
            data.Add("Document")
            data.Add("Survey")
            data.Add("Hydrocarbons")
            data.Add("Summary Report")
            data.Add("Operations Report")
            data.Add("FWR")
            data.Add("Miscellaneous")
            data.Add("Geomin")
            data.Add("Multiwells")
            data.Add("DateAndCost")
        Else
            data.Add("Daily Reports")
            data.Add("Miscellaneous")
        End If


        data.Sort()

        cbTypeTemplate.ItemsSource = data
        cbTypeTemplate.SelectedIndex = 0

        If Not _isSaveTemplate Then
            Me.MaxHeight = 175
            spCategory.Visibility = Windows.Visibility.Visible

            'If Not _isDgr Then
            '    Me.MaxHeight = 155
            '    spCategory.Visibility = Windows.Visibility.Visible
            'Else
            '    Me.row2.MaxHeight = 0
            '    Me.MaxHeight = 105
            '    spCategory.Visibility = Windows.Visibility.Hidden
            'End If
        Else
            Me.row2.MaxHeight = 0
            Me.MaxHeight = 105
            spCategory.Visibility = Windows.Visibility.Hidden
        End If
    End Sub
End Class
