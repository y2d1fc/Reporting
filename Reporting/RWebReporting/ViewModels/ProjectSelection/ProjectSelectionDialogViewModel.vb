Imports RWebObjects
Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports RWebReporting.ViewModels

Namespace ViewModels.ProjectSelection
    Public Class ProjectSelectionDialogViewModel
        Inherits OkCancelDialogViewModelBase

        Public Shared Function CreateWellSelection(ByVal projectList As ObservableCollection(Of RWebObjects.Project), ByVal dgrDateRequired As Boolean, Optional ByVal currentWell As WellDefinition = Nothing, Optional ByVal dbConnection As String = Nothing, Optional ByVal userId As String = Nothing) As ProjectSelectionDialogViewModel
            Dim value = New ProjectSelectionDialogViewModel()

            value.SelectWell = New SelectWellViewModel(projectList, currentWell, dbConnection, userId)
            value.SelectDgrDate = New SelectDgrDateUserControlViewModel(dgrDateRequired)
            'value.SelectWell = New SelectWellViewModel(projectList, currentWell, value.SelectDgrDate, dgrDateRequired)

            value.SelectWell.SelectWell(currentWell)

            'value.eventSelectWell(Nothing, Nothing)

            'For intI As Integer = 0 To value.SelectWell.SelectedWellMulti.Count - 1
            '    currentWellMulti.Add(value.SelectWell.SelectedWellMulti(intI).WellDefinition)
            'Next

            Return value
        End Function

        ''Add YFC 20150204 -- Add Group Template
        'Public Shared Function CreateWellSelection(ByVal projectList As ObservableCollection(Of RWebObjects.Project), ByVal groupTemplateList As ObservableCollection(Of GroupTemplate), ByVal getTemplate As RWebReporting.ViewModels.TemplateSelection.SelectTemplateDialogViewModel, ByVal dgrDateRequired As Boolean, Optional ByVal currentWell As WellDefinition = Nothing) As ProjectSelectionDialogViewModel
        '    Dim value = New ProjectSelectionDialogViewModel()
        '    value.SelectWell = New SelectWellViewModel(projectList, groupTemplateList, getTemplate )
        '    value.SelectDgrDate = New SelectDgrDateUserControlViewModel(dgrDateRequired)
        '    value.SelectWell.SelectWell(currentWell)
        '    Return value
        'End Function

        

        Public Shared Function CreateDgrDateSelection() As ProjectSelectionDialogViewModel
            Dim value = New ProjectSelectionDialogViewModel()

            value.SelectWell = New SelectWellViewModel()
            value.SelectDgrDate = New SelectDgrDateUserControlViewModel(True)

            Return value
        End Function

        'Public Shared Function CreateDgrHide() As ProjectSelectionDialogViewModel
        '    Dim value = New ProjectSelectionDialogViewModel()


        '    value.SelectDgrHide = New DGRHideProperty(False, False, False, False, False, False, False, False, False, False, False, False)

        '    Return value
        'End Function

        Private Sub New()
        End Sub

        

        Private WithEvents _SelectWell As SelectWellViewModel
        Public Property SelectWell As SelectWellViewModel
            Get
                Return _SelectWell
            End Get
            Set(ByVal value As SelectWellViewModel)
                _SelectWell = value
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

        'Private WithEvents _SelectQueryLessonLearned As SelectDgrDateUserControlViewModel
        'Public Property SelectQueryLessonLearned As SelectDgrDateUserControlViewModel
        '    Get
        '        Return _SelectQueryLessonLearned
        '    End Get
        '    Set(ByVal value As SelectDgrDateUserControlViewModel)
        '        _SelectQueryLessonLearned = value
        '    End Set
        'End Property


        'Private WithEvents _SelectDgrHide As DGRHideProperty
        'Public Property SelectDgrHide As DGRHideProperty
        '    Get
        '        Return _SelectDgrHide
        '    End Get
        '    Set(ByVal value As DGRHideProperty)
        '        _SelectDgrHide = value
        '    End Set
        'End Property

        Public Sub eventSelectWell(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            If e Is Nothing Then
                e = New PropertyChangedEventArgs("SelectedWell")
            End If
            _SelectWell_PropertyChanged(sender, e)
        End Sub

        Private Sub _SelectWell_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles _SelectWell.PropertyChanged
            'YFC 20130213
            If Me.SelectWell.SelectedWell IsNot Nothing Then
                Select Case e.PropertyName
                    Case "SelectedWell"
                        Dim wellDefinition = Me.SelectWell.SelectedWell.WellDefinition
                        If wellDefinition IsNot Nothing Then
                            wellDefinition.LoadDailyGeologicalReportParameters(CType(Application.Current.MainWindow, RWebReportingWindow).Repository)

                            Me.SelectDgrDate.DgrParameterList = Aggregate dp In wellDefinition.DGRParameterList
                                                                Select New DatasetParameterViewModel(dp)
                                                                Into ToList()

                            ''YFC 20120719
                            'If Me.SelectWell.SelectedWell.WellDefinition.DGRDate Is Nothing Then
                            '    Me.SelectDgrDate.SelectedIndex = Me.SelectDgrDate.DgrParameterList.Count() - 1
                            'Else
                            '    Dim intIndex As Integer = 0
                            '    For i As Integer = 0 To Me.SelectDgrDate.DgrParameterList.Count - 1
                            '        If Me.SelectDgrDate.DgrParameterList(i).Description.Trim = Me.SelectWell.SelectedWell.WellDefinition.DGRDate.Trim Then
                            '            intIndex = i
                            '            Exit For
                            '        End If
                            '        intIndex += 1
                            '    Next
                            '    Me.SelectDgrDate.SelectedIndex = intIndex
                            'End If
                            Me.SelectDgrDate.SelectedIndex = Me.SelectDgrDate.DgrParameterList.Count() - 1


                        End If
                End Select

                Me.SendValidateChanged()
            End If

        End Sub

        Private Sub ProjectSelectionViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "DgrParameterList"
                    If Me.SelectDgrDate.DgrParameterList IsNot Nothing AndAlso Me.SelectDgrDate.DgrParameterList.Any Then
                        Me.SelectDgrDate.SelectedIndex = Me.SelectDgrDate.DgrParameterList.Count() - 1
                    End If
            End Select

            Me.SendValidateChanged()
        End Sub

        Public Overrides Function Validate() As Boolean
            Return Me.SelectWell.Validate() AndAlso Me.SelectDgrDate.Validate()
        End Function
    End Class
End Namespace