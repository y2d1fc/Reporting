Imports System.IO
Imports RWebReporting.ViewModels.TemplateSelection
Imports RWebReporting.TextUtility
Imports RWebReporting.State
Imports System.Threading
Imports RWebObjects

Public Class TemplateManager

    ''' <summary>
    ''' Singleton instance.
    ''' </summary>
    ''' <remarks></remarks>
    Private Shared objInstance As TemplateManager

    ''' <summary>
    ''' Watcher for master templates.
    ''' </summary>
    ''' <remarks></remarks>
    Private Watcher As FileSystemWatcher

    ''' <summary>
    ''' Watcher for master DGR templates.
    ''' </summary>
    ''' <remarks></remarks>
    Private WatcherDrg As FileSystemWatcher

    Private WatcherReport As FileSystemWatcher

    Private WatcherReportDgr As FileSystemWatcher

    Private WatcherDefault As FileSystemWatcher 'Add YFC 20220815 For RWEB5

    Private strTemplateDirectory As String

    Private strDefaultTemplateDirectory As String 'Add YFC 20220915 For RWEB5

    Private strTemplateDgrDirectory As String

    Private strReportDirectory As String

    Private strReportDgrDirectory As String

    Private colMasterTemplates As IEnumerable(Of FileInfoViewModel)

    Private colDefaultTemplates As IEnumerable(Of FileInfoViewModel) 'Add YFC 20220815 For RWEB5

    Private colMasterDgrTemplates As IEnumerable(Of FileInfoViewModel)

    Private colReportTemplates As IEnumerable(Of FileInfoViewModel)

    Private colReportDgrTemplates As IEnumerable(Of FileInfoViewModel)

    'Private Shared FileManager As FileHandler

    Public Shared ReadOnly Property Instance As TemplateManager
        Get
            If objInstance Is Nothing Then
                objInstance = New TemplateManager(My.Settings.MasterTemplateFolderLocation, My.Settings.MasterDGRTemplateFolderLocation, My.Settings.TemplatesFolderLocation, My.Settings.DailyTemplatesFolderLocation, My.Settings.DefaultTemplatesFolderLocation)
            End If

            Return objInstance
        End Get
    End Property


    Private Sub New(ByVal TemplateDirectory As String, ByVal TemplateDgrDirectory As String, ByVal ReportDirectory As String, ByVal ReportDgrDirectory As String, ByVal DefaultTemplateDirectory As String)

        Me.strTemplateDirectory = TemplateDirectory
        Me.strTemplateDgrDirectory = TemplateDgrDirectory
        Me.strReportDirectory = ReportDirectory
        Me.strReportDgrDirectory = ReportDgrDirectory
        Me.strDefaultTemplateDirectory = DefaultTemplateDirectory 'Add YFC 20220815 For RWEB5


        'Populate master
        'Me.colMasterTemplates = TemplateManager.GetTemplates(TemplateDirectory)
        'Me.colMasterDgrTemplates = TemplateManager.GetTemplates(TemplateDgrDirectory)
        'Me.colReportTemplates = TemplateManager.GetTemplates(ReportDirectory)
        'Me.colReportDgrTemplates = TemplateManager.GetTemplates(ReportDgrDirectory)
        Me.RefreshTemplates()

        'Watch master template folder
        Me.Watcher = CreateFileSystemWatcher(TemplateDirectory)
        Me.WatcherDrg = CreateFileSystemWatcher(TemplateDgrDirectory)
        Me.WatcherReport = CreateFileSystemWatcher(ReportDirectory)
        Me.WatcherReportDgr = CreateFileSystemWatcher(ReportDgrDirectory)
        Me.WatcherDefault = CreateFileSystemWatcher(DefaultTemplateDirectory) 'Add YFC 20220815 For RWEB5


    End Sub

    Public Shared Function GetTemplates(ByVal TemplateDirectory As String) As IEnumerable(Of FileInfoViewModel)
        Return Aggregate fileName In Directory.GetFiles(TemplateDirectory)
                                Where Path.GetExtension(fileName) = ".rwx" Or Path.GetExtension(fileName) = ".RWX"
                                Select New FileInfoViewModel(New FileInfo(fileName))
                                Into ToList()
    End Function

    'Public Shared Function GetDirectoryTemplates(ByVal TemplateDirectory As String) As IEnumerable(Of FileInfoViewModel)
    '    Return Aggregate fileName In Directory.GetFiles(TemplateDirectory)
    '                            Where Path.GetExtension(fileName) = ".rwx"
    '                            Select New FileInfoViewModel(New FileInfo(fileName))
    '                            Into ToList()
    'End Function

    Private Function KalimatReverse(ByVal fileName As String) As String
        Dim KalimatBalik As String = StrReverse(fileName.ToString())
        Dim Kal As String() = KalimatBalik.Split(New [Char]() {"\"c})
        Dim LengthKal As Integer = Len(Kal(0).ToString()) + 2
        KalimatBalik = Mid(KalimatBalik, LengthKal, Len(KalimatBalik))
        Dim Kalimat As String = StrReverse(KalimatBalik)
        Return Kalimat
    End Function

    Private Sub OnChanged(ByVal sender As Object, ByVal e As FileSystemEventArgs)
        Try
            If System.Windows.Threading.Dispatcher.CurrentDispatcher.Thread Is System.Threading.Thread.CurrentThread Then
                'MessageBox.Show("File Changed: " & e.FullPath & " " & e.ChangeType)
                Dim strFilePath = e.FullPath
                Dim blnDgr As Boolean
                '            Dim blnDgr As Boolean = strFilePath.ToLower().StartsWith(Me.strTemplateDgrDirectory.ToLower())

                Dim strType As String = String.Empty
                If KalimatReverse(strFilePath.ToLower.Trim) = Me.strTemplateDgrDirectory.ToLower.Trim Then
                    strType = "DGRMaster"
                    blnDgr = True
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strReportDgrDirectory.ToLower.Trim Then
                    strType = "DGRReport"
                    blnDgr = True
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strTemplateDirectory.ToLower.Trim Then
                    strType = "Master"
                    blnDgr = False
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strReportDirectory.ToLower.Trim Then
                    strType = "Report"
                    blnDgr = False

                    'Add YFC 20220815 For RWEB5
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strDefaultTemplateDirectory.ToLower.Trim Then
                    strType = "DefaultReport"
                    blnDgr = False
                End If


                If e.ChangeType = WatcherChangeTypes.Created Then 'Tambah
                    If blnDgr And strType = "DGRMaster" Then
                        AddFiles(Me.colMasterDgrTemplates, strFilePath)
                    ElseIf blnDgr And strType = "DGRReport" Then
                        AddFiles(Me.colReportDgrTemplates, strFilePath)
                    ElseIf Not blnDgr And strType = "Master" Then
                        AddFiles(Me.colMasterTemplates, strFilePath)
                    ElseIf Not blnDgr And strType = "Report" Then
                        AddFiles(Me.colReportTemplates, strFilePath)

                        'Add YFC 20220815 For RWEB5
                    ElseIf Not blnDgr And strType = "DefaultReport" Then
                        AddFiles(Me.colDefaultTemplates, strFilePath)
                    End If
                    'If blnDgr Then 'Add DGR
                    '    AddFiles(Me.colMasterDgrTemplates, strFilePath)
                    'Else
                    '    AddFiles(Me.colMasterTemplates, strFilePath)
                    'End If

                ElseIf e.ChangeType = WatcherChangeTypes.Deleted Then 'Dihapus
                    If blnDgr And strType = "DGRMaster" Then
                        DeleteFiles(Me.colMasterDgrTemplates, strFilePath)
                    ElseIf blnDgr And strType = "DGRReport" Then
                        DeleteFiles(Me.colReportDgrTemplates, strFilePath)
                    ElseIf Not blnDgr And strType = "Master" Then
                        DeleteFiles(Me.colMasterTemplates, strFilePath)
                    ElseIf Not blnDgr And strType = "Report" Then
                        DeleteFiles(Me.colReportTemplates, strFilePath)

                        'Add YFC 20220815 For RWEB5
                    ElseIf Not blnDgr And strType = "DefaultReport" Then
                        DeleteFiles(Me.colDefaultTemplates, strFilePath)
                    End If
                    'If blnDgr Then 'Add DGR
                    '    DeleteFiles(Me.colMasterDgrTemplates, strFilePath)
                    'Else 'Add Master
                    '    DeleteFiles(Me.colMasterTemplates, strFilePath)
                    'End If

                ElseIf e.ChangeType = WatcherChangeTypes.Changed Then 'Diupdate
                    'System.Threading.Thread.Sleep(500)
                    'If blnDgr Then 'Add DGR

                    '    ChangedFiles(Me.colMasterDgrTemplates, strFilePath)
                    'Else
                    '    ChangedFiles(Me.colMasterTemplates, strFilePath)
                    'End If
                End If
            Else
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(New FileSystemEventHandler(AddressOf Me.OnChanged), sender, e)
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            RWebReportingWindow.MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))

            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        End Try
        

    End Sub

    Private Sub OnRenamed(ByVal sender As Object, ByVal e As RenamedEventArgs)
        Try
            If System.Windows.Threading.Dispatcher.CurrentDispatcher.Thread Is System.Threading.Thread.CurrentThread Then
                Dim strFileOldPath = e.OldFullPath
                Dim strFilePath = e.FullPath

                Dim blnDgr As Boolean
                '            Dim blnDgr As Boolean = strFilePath.ToLower().StartsWith(Me.strTemplateDgrDirectory.ToLower())

                Dim strType As String = String.Empty
                If KalimatReverse(strFilePath.ToLower.Trim) = Me.strTemplateDgrDirectory.ToLower.Trim Then
                    strType = "DGRMaster"
                    blnDgr = True
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strReportDgrDirectory.ToLower.Trim Then
                    strType = "DGRReport"
                    blnDgr = True
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strTemplateDirectory.ToLower.Trim Then
                    strType = "Master"
                    blnDgr = False
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strReportDirectory.ToLower.Trim Then
                    strType = "Report"
                    blnDgr = False

                    'Add YFC 20220815 For RWEB5
                ElseIf KalimatReverse(strFilePath.ToLower.Trim) = Me.strDefaultTemplateDirectory.ToLower.Trim Then
                    strType = "DefaultReport"
                    blnDgr = False
                End If

                If e.ChangeType = WatcherChangeTypes.Renamed Then
                    If blnDgr And strType = "DGRMaster" Then
                        ChangedFiles(Me.colMasterDgrTemplates, strFileOldPath, strFilePath)
                    ElseIf blnDgr And strType = "DGRReport" Then
                        ChangedFiles(Me.colReportDgrTemplates, strFileOldPath, strFilePath)
                    ElseIf Not blnDgr And strType = "Master" Then
                        ChangedFiles(Me.colMasterTemplates, strFileOldPath, strFilePath)
                    ElseIf Not blnDgr And strType = "Report" Then
                        ChangedFiles(Me.colReportTemplates, strFileOldPath, strFilePath)

                        'Add YFC 20220815 For RWEB5
                    ElseIf Not blnDgr And strType = "DefaultReport" Then
                        ChangedFiles(Me.colDefaultTemplates, strFileOldPath, strFilePath)
                    End If

                    'If blnDgr Then
                    '    ChangedFiles(Me.colMasterDgrTemplates, strFileOldPath, strFilePath)

                    'Else
                    '    ChangedFiles(Me.colMasterDgrTemplates, strFileOldPath, strFilePath)
                    'End If

                End If
            Else
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(New RenamedEventHandler(AddressOf Me.OnRenamed), sender, e)
            End If
        Catch ex As Exception
            'Logger.Log(ex)

            RWebReportingWindow.MessageLogger(ex)

            'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))

            'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
            '    Logger.OpenLocationLogger()
            'End If
        End Try
        
    End Sub

    Private Function TryCreateFileViewInfo(ByVal strFilePath As String, ByRef FileInfo As FileInfoViewModel) As Boolean
        Try
            FileInfo = New FileInfoViewModel(New FileInfo(strFilePath))
            Return True
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
            'Return False
        End Try
    End Function


    Private Sub AddFiles(ByVal colTemplates As IEnumerable(Of FileInfoViewModel), ByVal strFilePath As String)
        Try
            Dim objFileViewInfo As FileInfoViewModel = Nothing
            Dim intLoop = 0

            While intLoop <= 4
                Thread.Sleep(250)
                If TryCreateFileViewInfo(strFilePath, objFileViewInfo) Then
                    Exit While
                End If
                intLoop = intLoop + 1
            End While

            If objFileViewInfo IsNot Nothing Then
                'Tambahkan objFileViewInfo ke collection yg ada di TemplateManager
                DirectCast(colTemplates, List(Of FileInfoViewModel)).Add(objFileViewInfo)
            Else
                'Refresh TemplateManager secara manual 
                Logger.Log("Template list couldn't be updated.", System.Diagnostics.TraceEventType.Information)
            End If
        Catch ex As Exception
            'Logger.Log(ex)
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub DeleteFiles(ByVal colTemplates As IEnumerable(Of FileInfoViewModel), ByVal strFilePath As String)
        Try
            Dim objFileInfo As FileInfoViewModel = Nothing
            For intI As Integer = 0 To colTemplates.Count - 1
                If colTemplates(intI).FileInfo.FullName = strFilePath Then
                    objFileInfo = colTemplates(intI)
                    Exit For
                End If
            Next

            DirectCast(colTemplates, List(Of FileInfoViewModel)).Remove(objFileInfo)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
        
    End Sub

    Private Sub ChangedFiles(ByVal colTemplates As IEnumerable(Of FileInfoViewModel), ByVal strFilePath As String)
        Try
            DeleteFiles(colTemplates, strFilePath)
            AddFiles(colTemplates, strFilePath)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
        
    End Sub

    Private Sub ChangedFiles(ByVal colTemplates As IEnumerable(Of FileInfoViewModel), ByVal strFilePathOld As String, ByVal strFilePathNew As String)
        Try
            DeleteFiles(colTemplates, strFilePathOld)
            AddFiles(colTemplates, strFilePathNew)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
        
    End Sub

    Private Function CreateFileSystemWatcher(ByVal Directory As String) As FileSystemWatcher

        Dim objWatcher As FileSystemWatcher = New FileSystemWatcher()



        AddHandler objWatcher.Changed, AddressOf OnChanged
        AddHandler objWatcher.Deleted, AddressOf OnChanged
        AddHandler objWatcher.Created, AddressOf OnChanged
        AddHandler objWatcher.Renamed, AddressOf OnRenamed

        objWatcher.Path = Directory
        objWatcher.NotifyFilter = (NotifyFilters.LastAccess Or NotifyFilters.LastWrite Or NotifyFilters.FileName Or NotifyFilters.DirectoryName Or NotifyFilters.CreationTime Or NotifyFilters.Size)
        objWatcher.Filter = "*.rwx"

        objWatcher.EnableRaisingEvents = True

        Return objWatcher

    End Function

    Public Function GetMasterTemplates() As IEnumerable(Of FileInfoViewModel)
        Me.colMasterTemplates = TemplateManager.GetTemplates(My.Settings.MasterTemplateFolderLocation)
        Return Me.colMasterTemplates
    End Function

    Public Function GetDefaultTemplates() As IEnumerable(Of FileInfoViewModel)
        Return Me.colDefaultTemplates
    End Function

    Public Function GetMasterDgrTemplates() As IEnumerable(Of FileInfoViewModel)
        Me.colMasterDgrTemplates = TemplateManager.GetTemplates(My.Settings.MasterDGRTemplateFolderLocation)
        Return Me.colMasterDgrTemplates
    End Function

    Public Function GetReportTemplates() As IEnumerable(Of FileInfoViewModel)
        Return Me.colReportTemplates
    End Function

    Public Function GetReportDgrTemplates() As IEnumerable(Of FileInfoViewModel)
        Return Me.colReportDgrTemplates
    End Function


    Public Function GetMasterTemplates(ByVal FilePath As String) As FileInfoViewModel
        Dim objFileInfo As FileInfoViewModel = Nothing
        For intI As Integer = 0 To Me.colMasterTemplates.Count - 1
            If Me.colMasterTemplates(intI).FileInfo.FullName = FilePath Then
                objFileInfo = Me.colMasterTemplates(intI)
                Exit For
            End If
        Next

        Return objFileInfo
    End Function

    Public Function GetDefaultTemplates(ByVal FilePath As String) As FileInfoViewModel
        Dim objFileInfo As FileInfoViewModel = Nothing
        For intI As Integer = 0 To Me.colDefaultTemplates.Count - 1
            If Me.colDefaultTemplates(intI).FileInfo.FullName = FilePath Then
                objFileInfo = Me.colDefaultTemplates(intI)
                Exit For
            End If
        Next

        Return objFileInfo
    End Function

    Public Function GetMasterDgrTemplates(ByVal FilePath As String) As FileInfoViewModel
        Dim objFileInfo As FileInfoViewModel = Nothing
        For intI As Integer = 0 To Me.colMasterDgrTemplates.Count - 1
            If Me.colMasterDgrTemplates(intI).FileInfo.FullName = FilePath Then
                objFileInfo = Me.colMasterDgrTemplates(intI)
                Exit For
            End If
        Next

        Return objFileInfo

        'Dim objTemplate As FileInfoViewModel = TemplateManager.Instance.GetMasterTemplate("")
        'objTemplate.ReportVersion = "<yang baru>"

    End Function

    Public Function GetReportTemplates(ByVal FilePath As String) As FileInfoViewModel
        Dim objFileInfo As FileInfoViewModel = Nothing
        For intI As Integer = 0 To Me.colReportTemplates.Count - 1
            If Me.colReportTemplates(intI).FileInfo.FullName = FilePath Then
                objFileInfo = Me.colReportTemplates(intI)
                Exit For
            End If
        Next

        Return objFileInfo
    End Function

    

    Public Function GetReportDgrTemplates(ByVal FilePath As String) As FileInfoViewModel
        Dim objFileInfo As FileInfoViewModel = Nothing
        For intI As Integer = 0 To Me.colReportDgrTemplates.Count - 1
            If Me.colReportDgrTemplates(intI).FileInfo.FullName = FilePath Then
                objFileInfo = Me.colReportDgrTemplates(intI)
                Exit For
            End If
        Next

        Return objFileInfo
    End Function


    'Public Shared Function OpenFileForVersion(ByVal selectedFile As String) As String
    '    'FileManager 
    '    'FileManager.DocumentFileName = selectedFile
    '    Return FileManager.FileStreamOpenForReportVersion()
    'End Function

    Public Sub RefreshTemplates()
        Me.colMasterTemplates = TemplateManager.GetTemplates(strTemplateDirectory)
        Me.colDefaultTemplates = TemplateManager.GetTemplates(strDefaultTemplateDirectory)
        Me.colMasterDgrTemplates = TemplateManager.GetTemplates(strTemplateDgrDirectory)
        Me.colReportTemplates = TemplateManager.GetTemplates(strReportDirectory)
        Me.colReportDgrTemplates = TemplateManager.GetTemplates(strReportDgrDirectory)
    End Sub

    Public Function LoadTemplatesToGrid(ByRef model As SelectTemplateAndWellDialogViewModel, ByVal blnDgr As Boolean) As SelectTemplateAndWellDialogViewModel


        'If blnDgr Then
        '    model.SelectTemplate.TemplateList.FileCollection = colMasterDgrTemplates
        'Else
        '    model.SelectTemplate.TemplateList.FileCollection = colMasterTemplates
        'End If

        Dim collection As ListCollectionView
        If blnDgr Then
            collection = New ListCollectionView(colMasterDgrTemplates.ToList())
            model.SelectTemplate.TemplateList.FileCollection1 = collection
        Else
            collection = New ListCollectionView(colMasterTemplates.ToList())
            model.SelectTemplate.TemplateList.FileCollection1 = collection
        End If

        Return model
    End Function
End Class
