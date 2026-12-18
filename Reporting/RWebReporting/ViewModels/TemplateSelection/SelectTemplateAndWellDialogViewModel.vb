Imports System.Collections.ObjectModel
Imports RWebReporting.ViewModels.ProjectSelection
Imports RWebObjects

Namespace ViewModels.TemplateSelection
    Public Class SelectTemplateAndWellDialogViewModel
        Inherits OkCancelDialogViewModelBase

        Private WithEvents _Parameter As DGRHideProperty


        'Fluorescence Section
        Public Property IsCheckedFS As Boolean
            Get
                Return _Parameter.HideDGR_FS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_FS Then
                    _Parameter.HideDGR_FS = value
                    Me.NotifyPropertyChanged("IsCheckedFS")
                End If
            End Set
        End Property

        'Mudlogging Section
        Public Property IsCheckedMS As Boolean
            Get
                Return _Parameter.HideDGR_MS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_MS Then
                    _Parameter.HideDGR_MS = value
                    Me.NotifyPropertyChanged("IsCheckedMS")
                End If
            End Set
        End Property

        'Sampling Section
        Public Property IsCheckedSS As Boolean
            Get
                Return _Parameter.HideDGR_SS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_SS Then
                    _Parameter.HideDGR_SS = value
                    Me.NotifyPropertyChanged("IsCheckedSS")
                End If
            End Set
        End Property

        'Gas Section
        Public Property IsCheckedGS As Boolean
            Get
                Return _Parameter.HideDGR_GS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_GS Then
                    _Parameter.HideDGR_GS = value
                    Me.NotifyPropertyChanged("IsCheckedGS")
                End If
            End Set
        End Property


        'Lithology Section
        Public Property IsCheckedLS As Boolean
            Get
                Return _Parameter.HideDGR_LS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_LS Then
                    _Parameter.HideDGR_LS = value
                    Me.NotifyPropertyChanged("IsCheckedLS")
                End If
            End Set
        End Property

        'Wireline Section
        Public Property IsCheckedWS As Boolean
            Get
                Return _Parameter.HideDGR_WS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_WS Then
                    _Parameter.HideDGR_WS = value
                    Me.NotifyPropertyChanged("IsCheckedWS")
                End If
            End Set
        End Property

        'Fm Pressure Section
        Public Property IsCheckedFPS As Boolean
            Get
                Return _Parameter.HideDGR_FPS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_FPS Then
                    _Parameter.HideDGR_FPS = value
                    Me.NotifyPropertyChanged("IsCheckedFPS")
                End If
            End Set
        End Property

        'Formation Tops Section
        Public Property IsCheckedFTS As Boolean
            Get
                Return _Parameter.HideDGR_FTS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_FTS Then
                    _Parameter.HideDGR_FTS = value
                    Me.NotifyPropertyChanged("IsCheckedFTS")
                End If
            End Set
        End Property


        'Remarks Section
        Public Property IsCheckedRS As Boolean
            Get
                Return _Parameter.HideDGR_RS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_RS Then
                    _Parameter.HideDGR_RS = value
                    Me.NotifyPropertyChanged("IsCheckedRS")
                End If
            End Set
        End Property

        'MWD Section
        Public Property IsCheckedMWDS As Boolean
            Get
                Return _Parameter.HideDGR_MWDS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_MWDS Then
                    _Parameter.HideDGR_MWDS = value
                    Me.NotifyPropertyChanged("IsCheckedMWDS")
                End If
            End Set
        End Property

        'Calcimetry Section
        Public Property IsCheckedCS As Boolean
            Get
                Return _Parameter.HideDGR_CS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_CS Then
                    _Parameter.HideDGR_CS = value
                    Me.NotifyPropertyChanged("IsCheckedCS")
                End If
            End Set
        End Property

        'Survey
        Public Property IsCheckedS As Boolean
            Get
                Return _Parameter.HideDGR_S
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_S Then
                    _Parameter.HideDGR_S = value
                    Me.NotifyPropertyChanged("IsCheckedS")
                End If
            End Set
        End Property

        'Public Sub New(ByVal templateFolder As String, ByVal projectList As ObservableCollection(Of RWebObjects.Project), ByVal isDgr As Boolean, Optional ByVal currentWell As RWebObjects.WellDefinition = Nothing)

        '    Me.SelectTemplate = New SelectTemplateDialogViewModel(templateFolder)
        '    Me.SelectWell = ProjectSelectionDialogViewModel.CreateWellSelection(projectList, isDgr, currentWell)

        '    _Parameter = New DGRHideProperty()

        '    Me.DgrHideRequired = isDgr

        '    ''YFC 20130104
        '    'Me.SelectHideDGR = New DGRHideProperty(False, False, False, False, False, False, False, False, False, False, False, False)
        '    ''Me.SelectHideDGR = New SelectDGRHideUserControlViewModel(selectDGRHideProperty)

        'End Sub

        'Dim _projectList As ObservableCollection(Of RWebObjects.Project) = New ObservableCollection(Of RWebObjects.Project)
        'Dim _isDGR As Boolean = False
        'Dim _currentWell As RWebObjects.WellDefinition
        'Dim _dbConnection As String
        'Dim _userId As String

        Public Sub New(ByVal projectList As ObservableCollection(Of RWebObjects.Project), ByVal isDgr As Boolean, Optional ByVal currentWell As RWebObjects.WellDefinition = Nothing, Optional dbConnection As String = Nothing, Optional userId As String = Nothing)
            '_projectList = projectList
            '_isDGR = isDgr
            '_currentWell = currentWell
            '_dbConnection = dbConnection
            '_userId = userId

            Me.SelectTemplate = New SelectTemplateDialogViewModel(isDgr)
            Me.SelectWell = ProjectSelectionDialogViewModel.CreateWellSelection(projectList, isDgr, currentWell, dbConnection, userId)
            Me.SelectWell.eventSelectWell(Nothing, Nothing)

            _Parameter = New DGRHideProperty()

            Me.DgrHideRequired = isDgr

            ''YFC 20130104
            'Me.SelectHideDGR = New DGRHideProperty(False, False, False, False, False, False, False, False, False, False, False, False)
            ''Me.SelectHideDGR = New SelectDGRHideUserControlViewModel(selectDGRHideProperty)
        End Sub

        'Public Sub New(ByVal projectList As ObservableCollection(Of RWebObjects.Project), ByVal isDgr As Boolean, ByVal isExpand As Boolean, Optional ByVal currentWell As RWebObjects.WellDefinition = Nothing, Optional dbConnection As String = Nothing, Optional userId As String = Nothing)
        '    _projectList = projectList
        '    Me.SelectTemplate = New SelectTemplateDialogViewModel(isDgr, isExpand)
        '    Me.SelectWell = ProjectSelectionDialogViewModel.CreateWellSelection(projectList, isDgr, currentWell, dbConnection, userId)
        '    Me.SelectWell.eventSelectWell(Nothing, Nothing)

        '    _Parameter = New DGRHideProperty()

        '    Me.DgrHideRequired = isDgr

        '    ''YFC 20130104
        '    'Me.SelectHideDGR = New DGRHideProperty(False, False, False, False, False, False, False, False, False, False, False, False)
        '    ''Me.SelectHideDGR = New SelectDGRHideUserControlViewModel(selectDGRHideProperty)

        'End Sub

        ''Add YFC 20150204 -- Add Group Template
        'Public Sub New(ByVal projectList As ObservableCollection(Of RWebObjects.Project), ByVal groupTemplateList As ObservableCollection(Of GroupTemplate), ByVal isDgr As Boolean, Optional ByVal currentWell As RWebObjects.WellDefinition = Nothing)
        '    Me.SelectTemplate = New SelectTemplateDialogViewModel(isDgr, groupTemplateList)
        '    Me.SelectWell = ProjectSelectionDialogViewModel.CreateWellSelection(projectList, groupTemplateList, Me.SelectTemplate, isDgr, currentWell)
        '    _Parameter = New DGRHideProperty()
        '    Me.DgrHideRequired = isDgr
        'End Sub

        Public Property SelectTemplate As SelectTemplateDialogViewModel
        Public Property SelectWell As ProjectSelectionDialogViewModel
        Public Property SelectDgrHide As DGRHideProperty
        Public Property DgrHideRequired As Boolean

        ''YFC 20130104
        'Public Property SelectHideDGR As DGRHideProperty


        Public Overrides Function Validate() As Boolean
            Me.SelectDgrHide = _Parameter

            Return SelectTemplate.Validate() AndAlso SelectWell.Validate()
        End Function

        Private Sub _Parameter_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _Parameter.PropertyChanged
            Select Case e.PropertyName
                Case "HideDGR_FS"
                    Me.NotifyPropertyChanged("IsCheckedFS")
                Case "HideDGR_MS"
                    Me.NotifyPropertyChanged("IsCheckedMSS")
                Case "HideDGR_SS"
                    Me.NotifyPropertyChanged("IsCheckedSS")
                Case "HideDGR_GS"
                    Me.NotifyPropertyChanged("IsCheckedGS")

                Case "HideDGR_LS"
                    Me.NotifyPropertyChanged("IsCheckedLS")
                Case "HideDGR_WS"
                    Me.NotifyPropertyChanged("IsCheckedWS")
                Case "HideDGR_FPS"
                    Me.NotifyPropertyChanged("IsCheckedFPS")
                Case "HideDGR_FTS"
                    Me.NotifyPropertyChanged("IsCheckedFTS")

                Case "HideDGR_RS"
                    Me.NotifyPropertyChanged("IsCheckedRS")
                Case "HideDGR_MWDS"
                    Me.NotifyPropertyChanged("IsCheckedMWDS")
                Case "HideDGR_CS"
                    Me.NotifyPropertyChanged("IsCheckedCS")
                Case "HideDGR_S"
                    Me.NotifyPropertyChanged("IsCheckedS")

            End Select
        End Sub


#Region "Expand Button"
        Public Property ExpandCommand As ICommand = New DialogExpandCommand(Me)

        Public Class DialogExpandCommand
            Implements ICommand

            Private WithEvents _VM As SelectTemplateAndWellDialogViewModel

            Public Sub New(ByVal vm As SelectTemplateAndWellDialogViewModel)
                _VM = vm
            End Sub

            Public Function CanExecute(parameter As Object) As Boolean Implements System.Windows.Input.ICommand.CanExecute
                Return True
            End Function

            Public Event CanExecuteChanged(sender As Object, e As System.EventArgs) Implements System.Windows.Input.ICommand.CanExecuteChanged

            Public Sub Execute(parameter As Object) Implements System.Windows.Input.ICommand.Execute
                Dim vm As SelectTemplateAndWellDialogViewModel = _VM
                vm.SelectTemplate.TemplateList.ModeExpand = BindingMode.TwoWay
                vm.SelectTemplate.TemplateList.Expanded = True
                vm.SelectTemplate.TemplateList.ModeExpand = BindingMode.OneTime
            End Sub
        End Class


#End Region

#Region "Collapse Button"
        Public Property CollapseCommand As ICommand = New DialogCollapseCommand(Me)

        Public Class DialogCollapseCommand
            Implements ICommand

            Private WithEvents _VM As SelectTemplateAndWellDialogViewModel

            Public Sub New(ByVal vm As SelectTemplateAndWellDialogViewModel)
                _VM = vm
            End Sub

            Public Function CanExecute(parameter As Object) As Boolean Implements System.Windows.Input.ICommand.CanExecute
                Return True
            End Function

            Public Event CanExecuteChanged(sender As Object, e As System.EventArgs) Implements System.Windows.Input.ICommand.CanExecuteChanged

            Public Sub Execute(parameter As Object) Implements System.Windows.Input.ICommand.Execute
                Dim vm As SelectTemplateAndWellDialogViewModel = _VM
                vm.SelectTemplate.TemplateList.Expanded = False
            End Sub
        End Class


#End Region
    End Class
End Namespace