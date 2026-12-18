Option Strict Off

Imports System.IO
Imports RWebReporting.State
Imports System.Collections.ObjectModel




Namespace ViewModels.TemplateSelection
    Public Class TemplateListViewModel
        Inherits ViewModelBase


        

        'Public Sub New(ByVal isDGR As Boolean)
        '    'Me.FileCollection = Aggregate fileName In Directory.GetFiles(templateDirectory)
        '    '                    Where Path.GetExtension(fileName) = ".rwx"
        '    '                    Select New FileInfoViewModel(New FileInfo(fileName))
        '    '                    Into ToList()
        '    'Me.FileCollection = TemplateManager.GetTemplates(templateDirectory)


        '    'Dim TemplateManagerCollection = New TemplateManager(templateDirectory)

        '    Me.FileCollection = Nothing
        '    If Not isDGR Then
        '        Me.FileCollection = TemplateManager.Instance.GetMasterTemplates()
        '    Else
        '        Me.FileCollection = TemplateManager.Instance.GetMasterDgrTemplates()
        '    End If

        '    'Add YFC 20140902
        '    'Reset
        '    For i As Integer = 0 To Me.FileCollection.Count - 1
        '        Me.FileCollection(i).IsSelected = False
        '    Next

        '    'Me.SelectedData = Nothing
        '    'Me.SelectedData = Me.FileCollection(0)
        'End Sub


        ''Add YFC 20231005============
        'Public Sub New()
        '    Dim collection As ListCollectionView
        '    collection = New ListCollectionView(TemplateManager.Instance.GetMasterTemplates().ToList())

        '    collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
        '    collection.GroupDescriptions.Add(New PropertyGroupDescription("Type"))

        '    For i As Integer = 0 To collection.Count - 1
        '        If collection(i).Type = My.Settings.CategoryTemplate Then

        '        End If
        '    Next

        '    Me.FileCollection1 = collection
        'End Sub
        ''Add YFC 20231005============

        Public Sub New(ByVal isDGR As Boolean)
            'Me.FileCollection = Aggregate fileName In Directory.GetFiles(templateDirectory)
            '                    Where Path.GetExtension(fileName) = ".rwx"
            '                    Select New FileInfoViewModel(New FileInfo(fileName))
            '                    Into ToList()
            'Me.FileCollection = TemplateManager.GetTemplates(templateDirectory)


            'Dim TemplateManagerCollection = New TemplateManager(templateDirectory)



            Dim collection As ListCollectionView
            Dim result As ListCollectionView
            Dim list As List(Of FileInfoViewModel) = New List(Of FileInfoViewModel)

            Me.FileCollection1 = Nothing
            Me.Expanded = True
            Me.ModeExpand = BindingMode.OneTime
            'Me.Expanded = isExpand



            If Not isDGR Then
                'Jika Source From RWEB 5 maka ambil defaut report di folder default template
                'YFC20220920
                If My.Settings.CategoryTemplate = "RWEB5" Then
                    collection = New ListCollectionView(TemplateManager.Instance.GetDefaultTemplates().ToList())
                Else
                    collection = New ListCollectionView(TemplateManager.Instance.GetMasterTemplates().ToList())
                End If

                For i As Integer = 0 To collection.Count - 1
                    If collection(i).Type = "" Then
                        collection(i).Type = "Miscellaneous"
                    End If
                Next

                ''collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
                'collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Name", System.ComponentModel.ListSortDirection.Ascending))
                'collection.GroupDescriptions.Add(New PropertyGroupDescription("Type"))
                collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
                collection.GroupDescriptions.Add(New PropertyGroupDescription("Type"))

                If My.Settings.CategoryTemplate = String.Empty Then
                    Me.Expanded = False
                    result = collection
                ElseIf My.Settings.CategoryTemplate = "RWEB5" Then
                    DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                    Me.Expanded = False
                    result = collection
                Else
                    If My.Settings.GeominType = "Report" Then
                        Me.Expanded = False
                        result = collection
                    Else
                        For i As Integer = 0 To collection.Count - 1
                            If collection(i).Type = My.Settings.CategoryTemplate Then
                                list.Add(collection(i))
                            End If
                        Next

                        result = New ListCollectionView(list.ToList())
                        ''result.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
                        'result.SortDescriptions.Add(New System.ComponentModel.SortDescription("Name", System.ComponentModel.ListSortDirection.Ascending))
                        'result.GroupDescriptions.Add(New PropertyGroupDescription("Type"))
                        result.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
                        result.GroupDescriptions.Add(New PropertyGroupDescription("Type"))

                    End If
                End If

                'Me.FileCollection = TemplateManager.Instance.GetMasterTemplates()
                'For i As Integer = 0 To collection.Groups.Count - 1
                '    If collection.Groups(i).Name = "Geomin" Then
                '        result = CType(collection.Groups(i), CollectionViewGroup)
                '    End If
                'Next
                'Dim result = From e In collection.Groups.ToList()
                '             Where e
                '             Select e


                Me.FileCollection1 = result 'collection
            Else
                collection = New ListCollectionView(TemplateManager.Instance.GetMasterDgrTemplates().ToList())

                For i As Integer = 0 To collection.Count - 1
                    If collection(i).Type = "" Then
                        collection(i).Type = "Miscellaneous"
                    End If
                Next

                ''collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
                'collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Name", System.ComponentModel.ListSortDirection.Ascending))
                'collection.GroupDescriptions.Add(New PropertyGroupDescription("Type"))
                collection.SortDescriptions.Add(New System.ComponentModel.SortDescription("Type", System.ComponentModel.ListSortDirection.Ascending))
                collection.GroupDescriptions.Add(New PropertyGroupDescription("Type"))



                'Me.FileCollection = TemplateManager.Instance.GetMasterDgrTemplates()
                Me.FileCollection1 = collection 'TemplateManager.Instance.GetMasterDgrTemplates()
            End If

            'Add YFC 20140902
            'Reset
            For i As Integer = 0 To Me.FileCollection1.Count - 1
                If My.Settings.CategoryTemplate = String.Empty Then
                    Me.FileCollection1(i).IsSelected = False
                ElseIf My.Settings.CategoryTemplate = "RWEB5" Then
                    Dim file As FileInfoViewModel = FileCollection1(i)
                    If file.Name.Trim = My.Settings.DefaultReportName.Replace("_", " ").Trim Then
                        Me.FileCollection1(i).IsSelected = True
                        Exit For
                    End If
                Else
                    If My.Settings.GeominType = "Report" Then
                        Me.FileCollection1(i).IsSelected = False
                    Else
                        If i = 0 Then
                            Me.FileCollection1(i).IsSelected = True
                        Else
                            Me.FileCollection1(i).IsSelected = False
                        End If
                    End If
                End If
            Next

            'Me.ModeExpand = BindingMode.OneTime

            'Me.SelectedData = Nothing
            'Me.SelectedData = Me.FileCollection(0)
        End Sub

        ''YFC 20150204 
        'Public Sub New(ByVal isDGR As Boolean, ByVal groupTemplateList As ObservableCollection(Of GroupTemplate))
        '    Me.FileCollection = Nothing

        '    If groupTemplateList.Count > 0 Then
        '        Me.FileCollection = TemplateManager.GetTemplates(groupTemplateList(0).PathTemplate)

        '        For i As Integer = 0 To Me.FileCollection.Count - 1
        '            Me.FileCollection(i).IsSelected = False
        '        Next
        '    End If
        'End Sub


        ''YFC 20150207 -- Update TreeView Saat Load View
        'Public Sub GroupTemplateSelected(ByVal pathTemplate As String)
        '    Dim fCollection As List(Of FileInfoViewModel) = New List(Of FileInfoViewModel)
        '    fCollection = TemplateManager.GetTemplates(pathTemplate).ToList()
        '    For i As Integer = 0 To fCollection.Count - 1
        '        fCollection(i).IsSelected = False
        '    Next

        '    Me.FileCollection = fCollection
        'End Sub


        ''YFC 20150207 -- Update TreeView Saat Load View
        'Private _FileCollection As IEnumerable(Of FileInfoViewModel)
        'Public Property FileCollection As IEnumerable(Of FileInfoViewModel)
        '    Get
        '        Return _FileCollection
        '    End Get
        '    Set(ByVal value As IEnumerable(Of FileInfoViewModel))
        '        _FileCollection = value
        '        NotifyPropertyChanged("FileCollection")
        '    End Set
        'End Property

        'YFC 20150207 -- Update TreeView Saat Load View
        Private _FileCollection1 As ListCollectionView
        Public Property FileCollection1 As ListCollectionView
            Get
                Return _FileCollection1
            End Get
            Set(ByVal value As ListCollectionView)
                _FileCollection1 = value
                NotifyPropertyChanged("FileCollection1")
            End Set
        End Property

        Private _modeExpand As BindingMode
        Public Property ModeExpand As BindingMode
            Get
                Return _modeExpand
            End Get
            Set(value As BindingMode)
                _modeExpand = value
            End Set
        End Property

        Private _Expanded As Boolean
        Public Property Expanded As Boolean
            Get
                Return _Expanded
            End Get
            Set(ByVal value As Boolean)
                _Expanded = value
                NotifyPropertyChanged("Expanded")
            End Set
        End Property




        'Public Property SelectedData As FileInfoViewModel





        'Public ReadOnly Property SelectedFileInfo As FileInfo
        '    Get
        '        If Me.FileCollection IsNot Nothing Then
        '            Return (From f In Me.FileCollection
        '                    Where f.IsSelected
        '                    Select f.FileInfo).SingleOrDefault()
        '        Else
        '            Return Nothing
        '        End If


        '    End Get
        'End Property

        'Public ReadOnly Property SelectedFileInfo As FileInfo
        '    Get
        '        Try
        '            If Me.FileCollection IsNot Nothing Then
        '                Return (From f In Me.FileCollection
        '                                    Where f.IsSelected = True
        '                                    Select f.FileInfo).First()
        '            Else
        '                Return Nothing
        '            End If
        '        Catch ex As Exception
        '            Return Nothing
        '        End Try
        '    End Get
        'End Property

        Public ReadOnly Property SelectedFileInfo As FileInfo
            Get
                Try
                    If Me.FileCollection1 IsNot Nothing Then
                        Return (From f In Me.FileCollection1
                                            Where f.IsSelected = True
                                            Select f.FileInfo).First()
                    Else
                        Return Nothing
                    End If
                Catch ex As Exception
                    Return Nothing
                End Try
            End Get
        End Property

        Public Function Validate() As Boolean
            Return Me.SelectedFileInfo IsNot Nothing
        End Function
    End Class

    Public Class FileInfoViewModel
        Public Sub New(ByVal fileInfo As FileInfo, Optional ByVal SkipVersion As Boolean = False)
            Me.FileInfo = fileInfo
            Me.Name = fileInfo.Name
            Me.LastWriteTime = fileInfo.LastWriteTime
            Me.IsSelected = False
            'YFC 20130612
            'Me.ReportVersion = fileInfo.
            If Not SkipVersion Then
                Me.ReportVersion = GetVersion()
            End If

            'YFC 20150207
            Me.Type = GetTypeTemplate()
        End Sub
        Public Property FileInfo As FileInfo
        Public Property IsSelected As Boolean
        Public Property Name As String
        Public Property LastWriteTime As Date
        'YFC 20130612
        Public Property ReportVersion As String

        'YFC 20150207
        Public Property Type As String




        ''YFC 20150207 -- Add Grouping
        'Public Property GroupTemplate As String

        'TODO: Betulkan
        Private Function GetVersion() As String
            Dim strVersion As String
            Dim editor As TextUtility.ucBaseEditor = New TextUtility.ucBaseEditor(True)
            'Dim reporting As RWebReportingWindow = New RWebReportingWindow
            'editor = reporting.GetCurrentEditor()

            'Dim info As DirectoryInfo = New DirectoryInfo(FileInfo.DirectoryName)
            'Dim security As System.Security.AccessControl.DirectorySecurity = info.GetAccessControl()
            'security.AddAccessRule(New System.Security.AccessControl.FileSystemAccessRule(System.Security.Principal.WindowsIdentity.GetCurrent().Name, System.Security.AccessControl.FileSystemRights.FullControl, System.Security.AccessControl.AccessControlType.Allow))
            'info.SetAccessControl(security)


            editor.OpenFileForVersion(FileInfo.FullName)
            'Dim tempManager As TemplateManager = Nothing
            strVersion = editor.TemplateState.SavedInVersion ' TemplateManager.OpenFileForVersion(fileInfo.FullName)

            Return strVersion
        End Function

        'YFC 20150207
        Private Function GetTypeTemplate() As String
            Dim strTypeTemplate As String
            Dim editor As TextUtility.ucBaseEditor = New TextUtility.ucBaseEditor(True)
            editor.OpenFileForVersion(FileInfo.FullName)
            strTypeTemplate = editor.TemplateState.TypeTemplate

            Return strTypeTemplate
        End Function
    End Class
End Namespace