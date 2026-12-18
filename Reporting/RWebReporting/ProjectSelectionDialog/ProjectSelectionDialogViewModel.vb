Imports RWebObjects
Imports System.Collections.ObjectModel
Imports System.ComponentModel

Public Class ProjectSelectionDialogViewModel
    Inherits DialogViewModelBase
    Implements INotifyPropertyChanged

    Private WithEvents _SelectWell As SelectWellUserControlViewModel
    Public Property SelectWell As SelectWellUserControlViewModel
        Get
            Return _SelectWell
        End Get
        Set(ByVal value As SelectWellUserControlViewModel)
            _SelectWell = value
        End Set
    End Property

    Private WithEvents _SelectTemplate As SelectTemplateUserControlViewModel
    Public Property SelectTemplate As SelectTemplateUserControlViewModel
        Get
            Return _SelectTemplate
        End Get
        Set(ByVal value As SelectTemplateUserControlViewModel)
            _SelectTemplate = value
        End Set
    End Property

    Private WithEvents _SelectDgrDate As SelectDgrDateUserControlViewModel
    Public Property SelectDgrDate As SelectDgrDateUserControlViewModel
        Get
            Return _SelectDgrDate
        End Get
        Set(ByVal value As SelectDgrDateUserControlViewModel)
            _SelectDgrDate = value
        End Set
    End Property

    Public Sub New(ByVal displayType As TemplateOperation, ByVal projectList As ObservableCollection(Of RWebObjects.Project))
        If {TemplateOperation.NewMasterTemplate,
            TemplateOperation.EditMasterTemplate,
            TemplateOperation.NewMasterDailyTemplate,
            TemplateOperation.EditMasterDailyTemplate,
            TemplateOperation.NewDailyReport,
            TemplateOperation.NewWellReport,
            TemplateOperation.NewWellTemplate,
            TemplateOperation.SaveAsMasterTemplate,
            TemplateOperation.SaveAsWellReport,
            TemplateOperation.WellSelection,
            TemplateOperation.SaveAsMasterDailyTemplate,
            TemplateOperation.SaveAsDailyTemplate}.Contains(displayType) Then
            Me.SelectWell = New SelectWellUserControlViewModel(projectList)
        Else
            Me.SelectWell = New SelectWellUserControlViewModel()
        End If

        Select Case displayType
            Case TemplateOperation.EditMasterTemplate, TemplateOperation.NewWellReport
                Me.SelectTemplate = New SelectTemplateUserControlViewModel(My.Settings.MasterTemplateFolderLocation)
            Case TemplateOperation.EditMasterDailyTemplate, TemplateOperation.NewDailyReport
                Me.SelectTemplate = New SelectTemplateUserControlViewModel(My.Settings.MasterDGRTemplateFolderLocation)
            Case TemplateOperation.EditWellDailyTemplate
                Me.SelectTemplate = New SelectTemplateUserControlViewModel(My.Settings.DailyTemplatesFolderLocation)
            Case TemplateOperation.EditWellTemplate
                Me.SelectTemplate = New SelectTemplateUserControlViewModel(My.Settings.TemplatesFolderLocation)
            Case Else
                Me.SelectTemplate = New SelectTemplateUserControlViewModel()
        End Select

        Me.SelectDgrDate = New SelectDgrDateUserControlViewModel({TemplateOperation.NewMasterDailyTemplate,
                                                                  TemplateOperation.EditMasterDailyTemplate,
                                                                  TemplateOperation.NewDailyReport,
                                                                  TemplateOperation.SaveAsMasterDailyTemplate,
                                                                  TemplateOperation.SaveAsDailyTemplate}.Contains(displayType))
    End Sub

    Private Sub _SelectWell_WellDefinitionSelected(ByVal sender As Object, ByVal e As WellDefinitionSelectedEventArgs) Handles _SelectWell.WellDefinitionSelected
        If e.WellDefinition IsNot Nothing Then
            Dim wellDefinition = e.WellDefinition.WellDefinition
            wellDefinition.LoadDailyGeologicalReportParameters(CType(Application.Current.MainWindow, RWebReportingWindow).repository)
            Me.SelectDgrDate.DgrParameterList = wellDefinition.DGRParameterList.Select(Function(dp) New DatasetParameterViewModel(dp)).ToList
        End If

        Me.SendValidateChanged()
    End Sub

    Private Sub ProjectSelectionViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
        Select Case e.PropertyName
            Case "DgrParameterList"
                If Me.SelectDgrDate.DgrParameterList IsNot Nothing AndAlso Me.SelectDgrDate.DgrParameterList.Any Then
                    Me.SelectDgrDate.DgrParameterList.Last.IsSelected = True
                End If
        End Select

        Me.SendValidateChanged()
    End Sub

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
        If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

    Protected Overrides Function Validate() As Boolean
        Return Not (Me.SelectWell.WellSelectionRequired AndAlso Me.SelectWell.SelectedWell Is Nothing) AndAlso
            Not (Me.SelectTemplate.TemplateSelectionRequired AndAlso Me.SelectTemplate.SelectedFileInfo Is Nothing) AndAlso
            Not (Me.SelectDgrDate.DgrDateSelectionRequired AndAlso Me.SelectDgrDate.SelectedDgrParameter Is Nothing)
    End Function
End Class

Public Enum TemplateOperation
    NewWellTemplate
    NewMasterTemplate
    NewMasterDailyTemplate

    NewDailyReport
    NewWellReport
    OpenWellReport
    SaveAsWellReport
    SaveAsMasterTemplate
    SaveAsMasterDailyTemplate
    SaveAsDailyTemplate

    EditWellTemplate
    EditWellDailyTemplate
    EditMasterTemplate
    EditMasterDailyTemplate

    WellSelection
End Enum