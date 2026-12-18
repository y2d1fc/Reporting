Imports RWebObjects
Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports System.IO
Imports System.Data

Namespace ViewModels.ProjectSelection
    Public Class SelectWellViewModel
        Inherits ViewModelBase

        Private _selectedDDWellKey As String = String.Empty
        Property DDWellList As IList(Of DropdownWellList) = New List(Of DropdownWellList)

        Private Sub GetCheckWell(well As WellDefinitionViewModel)
            For Each wellSidetrack In well.Sidetracks
                wellSidetrack.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)

                If wellSidetrack.Sidetracks.Count > 0 Then
                    Me.GetCheckWell(wellSidetrack)
                End If

                If wellSidetrack.WellDefinition.HoleId.Trim() = _selectedDDWellKey.ToLower().Trim() Then
                    wellSidetrack.IsCheckWell = True
                    'well.IsCheckEnableWell = False
                Else
                    wellSidetrack.IsCheckWell = False
                    'well.IsCheckEnableWell = True
                End If
            Next
        End Sub


        Public Property DDWellKey As String
            Get
                Return _selectedDDWellKey
            End Get
            Set(ByVal value As String)
                _selectedDDWellKey = value


                For Each well In Me.ProjectList.SelectMany(Function(p) p.Wells)
                    well.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)

                    

                    If well.WellDefinition.HoleId.Trim() = _selectedDDWellKey.ToLower().Trim() Then
                        well.IsCheckWell = True
                        'well.IsCheckEnableWell = False
                    Else
                        well.IsCheckWell = False
                        'well.IsCheckEnableWell = True
                    End If

                    If well.Sidetracks.Count > 0 Then
                        Me.GetCheckWell(well)
                    End If
                Next

                NotifyPropertyChanged("DDWellKey")
            End Set
        End Property



        Public Property WellSelectionRequired As Boolean
        Public Property ProjectList As IEnumerable(Of ProjectViewModel)
        'Public Property GroupTemplateList As IEnumerable(Of GroupTemplateViewModel)
        'Public Property GroupList As IList(Of String)

        'Private Function GetFolder(ByVal path As String) As List(Of String)
        '    Dim _list As New List(Of String)
        '    Dim di As DirectoryInfo = New DirectoryInfo(path) '"C:\Program Files (x86)\RWEB5\Reports\")
        '    Dim dirInfos As DirectoryInfo() = di.GetDirectories("*.*")

        '    For i As Integer = 0 To dirInfos.Count - 1
        '        _list.Add(dirInfos(i).Name)
        '    Next

        '    Return _list
        'End Function

        'Public Sub New()
        '    Me.ProjectList = Enumerable.Empty(Of ProjectViewModel)()
        '    Me.WellSelectionRequired = False
        'End Sub

        'Public Sub New(ByVal dropdownWellList As IList(Of DropdownWellList), Optional ByVal dropdownWellKey As String = Nothing)
        '    DDWellList = dropdownWellList
        '    If dropdownWellKey IsNot Nothing Then
        '        DDWellKey = dropdownWellKey
        '    End If
        'End Sub


        'Private Function fillDWellList(ByVal dbConnection As String, ByVal userId As String) As List(Of DropdownWellList)
        '    Dim pdparameterlist As New List(Of DropdownWellList)
        '    Dim objWellObject As WellObject = New WellObject()

        '    Dim dt As System.Data.DataTable = objWellObject.getProjectForLessonLearnDT(userId, Nothing, dbConnection)

        '    If dt.Rows.Count > 0 Then
        '        For Each row As DataRow In dt.Rows
        '            pdparameterlist.Add(New DropdownWellList(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
        '        Next
        '    End If

        '    Return pdparameterlist
        'End Function

        Private Sub addParameterSideTrack(well As WellDefinitionViewModel, ByRef pdparameterlist As List(Of DropdownWellList), Optional ByRef strSpace As String = "     ")
            For Each sideTrack As WellDefinitionViewModel In well.Sidetracks
                pdparameterlist.Add(New DropdownWellList(sideTrack.WellDefinition.HoleId.ToString(), strSpace & sideTrack.WellDefinition.WellType.ToString()))

                If sideTrack.Sidetracks.Count > 0 Then
                    strSpace = strSpace & "     "
                    addParameterSideTrack(sideTrack, pdparameterlist, strSpace)
                End If
            Next
        End Sub


        Private Function fillDWellList(ByVal projectList As IEnumerable(Of ProjectViewModel)) As List(Of DropdownWellList)
            Dim pdparameterlist As New List(Of DropdownWellList)
            For Each well In projectList.SelectMany(Function(p) p.Wells)
                pdparameterlist.Add(New DropdownWellList(well.WellDefinition.HoleId.ToString, well.WellDefinition.WellName))

                If well.Sidetracks.Count > 0 Then
                    addParameterSideTrack(well, pdparameterlist)
                End If
            Next

            Return pdparameterlist
        End Function



        Public Sub New()
            Me.ProjectList = Enumerable.Empty(Of ProjectViewModel)()
            Me.WellSelectionRequired = False
        End Sub

        Public Sub New(ByVal projectList As ObservableCollection(Of Project), ByVal currentWell As WellDefinition, ByVal dbConnection As String, userId As String)
            Me.ProjectList = projectList.Select(Function(p) New ProjectViewModel(p)).ToList

            DDWellList = fillDWellList(Me.ProjectList)


            If currentWell IsNot Nothing Then
                DDWellKey = currentWell.HoleId.ToLower().Trim()
            Else
                DDWellKey = My.Settings.LastHoleID.ToLower().Trim()
            End If
            
            'Me.GroupList = GetFolder("C:\Program Files\RWEB5\Reports\").ToList()

            'YFC 20130213
            For Each Project In Me.ProjectList
                Project.ProjectPropertyChangedHandler(AddressOf Me.ProjectDefinitionViewModel_PropertyChanged)
            Next
            '---------------------------------------------------------------------------------------------------

            
            'For Each well In Me.ProjectList.SelectMany(Function(p) p.Wells)
            '    well.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)

            '    If well.WellDefinition.HoleId.Trim() = _selectedDDWellKey.ToLower().Trim() Then
            '        well.IsCheckWell = True
            '        'well.IsCheckEnableWell = False
            '    Else
            '        well.IsCheckWell = False
            '        'well.IsCheckEnableWell = True
            '    End If

            '    If well.Sidetracks.Count > 0 Then
            '        Me.GetCheckWell(well)
            '    End If
            'Next

            ''Diremark Untuk Testing YFC
            'For Each well In Me.ProjectList.SelectMany(Function(p) p.Wells)
            '    well.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)

            '    If well.WellDefinition.HoleId.Trim() = My.Settings.LastHoleID.ToLower().Trim() Then
            '        well.IsCheckWell = True
            '    End If

            '    ''YFC 20150212
            '    'If My.Settings.CategoryTemplate <> String.Empty Then
            '    '    If well.WellDefinition.HoleId = My.Settings.LastHoleID Then
            '    '        well.IsCheckWell = True
            '    '    End If
            '    'End If

            'Next

            Me.WellSelectionRequired = True
        End Sub

        Public Sub New(ByVal projectList As ObservableCollection(Of Project), ByVal currentWell As WellDefinition, ByVal selectDgrDate As SelectDgrDateUserControlViewModel, ByVal required As Boolean)
            Me.ProjectList = projectList.Select(Function(p) New ProjectViewModel(p)).ToList

            DDWellList = fillDWellList(Me.ProjectList)


            If currentWell IsNot Nothing Then
                DDWellKey = currentWell.HoleId.ToLower().Trim()
            Else
                DDWellKey = My.Settings.LastHoleID.ToLower().Trim()
            End If

            'YFC 20130213
            For Each Project In Me.ProjectList
                Project.ProjectPropertyChangedHandler(AddressOf Me.ProjectDefinitionViewModel_PropertyChanged)
            Next
            '---------------------------------------------------------------------------------------------------

            For Each well In Me.ProjectList.SelectMany(Function(p) p.Wells)
                well.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)

                If currentWell IsNot Nothing Then
                    If well.Name.ToUpper.Trim = currentWell.WellName.ToUpper.Trim Then
                        well.IsCheckWell = True
                        well.IsExpandedd = True

                        If required = True Then
                            Dim wellDefinition = Me.SelectedWell.WellDefinition
                            If wellDefinition IsNot Nothing Then
                                wellDefinition.LoadDailyGeologicalReportParameters(CType(Application.Current.MainWindow, RWebReportingWindow).Repository)

                                selectDgrDate.DgrParameterList = Aggregate dp In wellDefinition.DGRParameterList
                                                                    Select New DatasetParameterViewModel(dp)
                                                                    Into ToList()

                                selectDgrDate.SelectedIndex = selectDgrDate.DgrParameterList.Count() - 1
                            End If
                        End If
                    End If
                End If
            Next

            Me.WellSelectionRequired = True
        End Sub


        'Private _getTemplate As RWebReporting.ViewModels.TemplateSelection.SelectTemplateDialogViewModel

        ''Add YFC 20150204 -- Add Group Template
        'Public Sub New(ByVal projectList As ObservableCollection(Of Project), ByVal groupTemplateList As ObservableCollection(Of GroupTemplate), ByVal getTemplate As RWebReporting.ViewModels.TemplateSelection.SelectTemplateDialogViewModel)
        '    _getTemplate = getTemplate
        '    Me.ProjectList = projectList.Select(Function(p) New ProjectViewModel(p)).ToList

        '    'YFC 20150207 -- Update TreeView Saat Load View
        '    Me.GroupTemplateList = groupTemplateList.Select(Function(g) New GroupTemplateViewModel(g)).ToList

        '    For Each Project In Me.ProjectList
        '        Project.ProjectPropertyChangedHandler(AddressOf Me.ProjectDefinitionViewModel_PropertyChanged)
        '    Next


        '    'YFC 20150207 -- Update TreeView Saat Load View
        '    For Each GroupTemplate In Me.GroupTemplateList
        '        GroupTemplate.GroupTemplatePropertyChangedHandler(AddressOf Me.GroupTemplateDefinitionViewModel_PropertyChanged)
        '    Next

        '    For Each well In Me.ProjectList.SelectMany(Function(p) p.Wells)
        '        well.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)
        '    Next
        '    Me.WellSelectionRequired = True
        'End Sub

        Private _SelectedWell As WellDefinitionViewModel
        Public Property SelectedWell As WellDefinitionViewModel
            Get
                Return _SelectedWell
            End Get
            Set(ByVal value As WellDefinitionViewModel)
                If value IsNot _SelectedWell Then
                    _SelectedWell = value
                    Me.NotifyPropertyChanged("SelectedWell")
                End If
            End Set
        End Property

        Private _SelectedWellMulti As New ObservableCollection(Of WellDefinitionViewModel)
        Public Property SelectedWellMulti As ObservableCollection(Of WellDefinitionViewModel)
            Get
                Return _SelectedWellMulti
            End Get
            Set(ByVal value As ObservableCollection(Of WellDefinitionViewModel))
                _SelectedWellMulti = value
                Me.NotifyPropertyChanged("SelectedWellMulti")
            End Set
        End Property



        Public Sub SelectWell(ByVal well As WellDefinition)
            Dim model = Aggregate p In Me.ProjectList
                        From w In p.AllWellsAndSidetracks
                        Where w.WellDefinition Is well
                        Select w
                        Into SingleOrDefault()

            Me.SelectedWell = model
        End Sub

        Public Function Validate() As Boolean
            Return Not (Me.WellSelectionRequired AndAlso Me.SelectedWell Is Nothing)
        End Function

        'Private Sub GetFlagWell(well As WellDefinitionViewModel, ByRef flag As Boolean)
        '    For Each _well As WellDefinitionViewModel In Me.SelectedWellMulti
        '        If _well.WellDefinition.HoleId = well.WellDefinition.HoleId Then
        '            flag = True
        '        End If
        '    Next

        '    For Each wellSidetrack In well.Sidetracks
        '        wellSidetrack.AddRecursivePropertyChangedHandler(AddressOf Me.WellDefinitionViewModel_PropertyChanged)

        '        If wellSidetrack.Sidetracks.Count > 0 Then
        '            Me.GetCheckWell(wellSidetrack)
        '        End If

        '        If wellSidetrack.WellDefinition.HoleId.Trim() = _selectedDDWellKey.ToLower().Trim() Then
        '            wellSidetrack.IsCheckWell = True
        '        Else
        '            wellSidetrack.IsCheckWell = False
        '        End If
        '    Next
        'End Sub

        Private Sub WellDefinitionViewModel_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            Dim well = TryCast(sender, WellDefinitionViewModel)
            If well IsNot Nothing Then
                Select Case e.PropertyName
                    Case "IsSelected"
                        If well.IsSelected Then
                            Me.SelectedWell = well
                        End If
                    Case "IsCheckWell"
                        If well.IsCheckWell Then
                            Dim flag As Boolean = False
                            For Each _well As WellDefinitionViewModel In Me.SelectedWellMulti
                                If _well.WellDefinition.HoleId = well.WellDefinition.HoleId Then
                                    flag = True
                                End If
                            Next

                            If Not flag Then
                                Me.SelectedWellMulti.Add(well)
                                Me.SelectedWell = Me.SelectedWellMulti(0)

                            End If

                            'Me.SelectedWellMulti.Add(well)
                            'Me.SelectedWell = Me.SelectedWellMulti(0)
                            'well.IsCheckEnableWell = False
                        Else
                            Me.SelectedWellMulti.Remove(well)
                            If Me.SelectedWellMulti.Count > 0 Then
                                Me.SelectedWell = Me.SelectedWellMulti(0)
                            Else
                                Me.SelectedWell = Nothing
                            End If
                            'well.IsCheckEnableWell = True
                        End If
                        'Case "IsCheckEnableWell"

                End Select
            End If
        End Sub

        'YFC 20130213
        Private Sub ProjectDefinitionViewModel_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            Dim well = TryCast(sender, ProjectViewModel)
            If well IsNot Nothing Then
                Select Case e.PropertyName
                    Case "IsSelected"
                        Me.SelectedWell = Nothing
                End Select
            End If
        End Sub
        '-----------------------------------------------------------------------------------------



        ''YFC 20150207 -- Update TreeView Saat Load View
        'Private Sub GroupTemplateDefinitionViewModel_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
        '    Dim groupTemplate = TryCast(sender, GroupTemplateViewModel)
        '    If groupTemplate IsNot Nothing Then
        '        Select Case e.PropertyName
        '            Case "IsSelected"
        '                If groupTemplate.IsSelected Then
        '                    _getTemplate.GroupTemplateSelected(groupTemplate.PathTemplate.ToString())
        '                End If
        '        End Select
        '    End If
        'End Sub


        Private Sub SelectWellViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "SelectedWell"
                    If Me.SelectedWell IsNot Nothing Then
                        Me.SelectedWell.IsSelected = True
                    End If
            End Select
        End Sub
    End Class
End Namespace