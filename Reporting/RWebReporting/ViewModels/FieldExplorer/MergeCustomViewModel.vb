Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel

Namespace ViewModels.FieldExplorer
    Public Class MergeCustomViewModel
        Inherits ViewModelBase

        
        'Private WithEvents _Field As MergeCustomField
        Private WithEvents _Field As MergeFieldItem

        Private WithEvents _DTypeList As CustomTypeViewModel    'ARS-20121203
        Private WithEvents _DObjectList As CustomObjectViewModel           'ARS-20121203
        Private WithEvents _DCustomParameter As CustomParameterViewModel
        Private WithEvents _MergeCustomListViewModel As MergeCustomListViewModel
        Private _DCustomParameterVisible As Visibility 'Add YFC 20230905 Company Logo
        Private _IsCheckedCustom As Boolean

         'Sub New(ByVal field As MergeCustomField)
        '    _Field = field
        '    '_DTypeList = New ObservableCollection(Of CustomTypeViewModel)(From dtypelist In _Field.DropdownTypeList
        '    '                                                                        Select New CustomTypeViewModel(dtypelist))

        '    _DTypeList = New CustomTypeViewModel(field.DropdownTypeList)

        '    _DObjectList = getObjectList(_DTypeList.DDTypeKey)  'ARS-20121203
        '    NotifyPropertyChanged("DObjectList")                'ARS-20121203
        'End Sub

        'Public Event RefreshCombo(ByRef sender As Object)

        'Protected Overridable Sub OnRefreshCombo(ByRef sender As Object)
        '    RaiseEvent RefreshCombo(sender)
        'End Sub

        Sub New(ByVal field As MergeFieldItem, Optional ByVal mergeCustomListViewModel As MergeCustomListViewModel = Nothing)
            'AddHandler _RefreshData.RefreshDataCombo, AddressOf _RefreshData_RefreshDataCombo
            _Field = field
            '_DTypeList = New ObservableCollection(Of CustomTypeViewModel)(From dtypelist In _Field.DropdownTypeList
            '                                                                        Select New CustomTypeViewModel(dtypelist))
            _DTypeList = New CustomTypeViewModel(field.CustomFieldDropdownTypeList, _Field.CustomFieldTypeKey)

            _DObjectList = getObjectList(_DTypeList.DDTypeKey, _Field.CustomFieldObjectKey)  'ARS-20121203
            NotifyPropertyChanged("DObjectList")                'ARS-20121203

            defaultCustomParameter(_DObjectList.DDObjectKey)
            _DCustomParameter = New CustomParameterViewModel(field.CustomFieldCustomParameter, _DObjectList.DDObjectKey)

            _IsCheckedCustom = field.CustomFieldIsCheckedCustom


            If mergeCustomListViewModel IsNot Nothing Then
                _MergeCustomListViewModel = mergeCustomListViewModel
                AddHandler _MergeCustomListViewModel.RefreshDataCombo, AddressOf MergeCustomViewModel_RefreshDataCombo
            End If
        End Sub

        Public Property IsCheckedCustom As Boolean
            Get
                Return _IsCheckedCustom
            End Get
            Set(ByVal value As Boolean)
                _IsCheckedCustom = value
                _Field.CustomFieldIsCheckedCustom = _IsCheckedCustom
                Me.NotifyPropertyChanged("IsCheckedCustom")
            End Set
        End Property

        Public ReadOnly Property DisplayName As String
            Get
                Return _Field.DisplayName
            End Get
        End Property

        Public ReadOnly Property DisplayParameters As Boolean
            Get
                Return _Field.DisplayParameters
            End Get
        End Property

        Public ReadOnly Property FieldId As Integer
            Get
                Return _Field.FieldId
            End Get
        End Property

        Public ReadOnly Property DCustomParameter As CustomParameterViewModel
            Get
                Return _DCustomParameter
            End Get
        End Property

        Public ReadOnly Property DTypeList As CustomTypeViewModel
            Get
                Return _DTypeList
            End Get
        End Property


        Public ReadOnly Property DObjectList As CustomObjectViewModel
            Get
                Return _DObjectList
            End Get
        End Property

        'Add YFC20230905 === Add Company Logo ==========================
        Public Property DCustomParameterVisible As Visibility
            Set(value As Visibility)
                _DCustomParameterVisible = value
            End Set
            Get
                Return _DCustomParameterVisible
            End Get
        End Property
        'Add YFC20230905 === Add Company Logo ==========================

        'Public ReadOnly Property SelectedTypeKey() As String
        '    Get
        '        Return _DTypeList.DDTypeKey
        '    End Get

        'End Property

        'Public ReadOnly Property SelectedObjectKey() As String
        '    Get
        '        Return _DObjectList.DDObjectKey
        '    End Get

        'End Property



        'Private _DTypeList As ObservableCollection(Of CustomTypeViewModel)
        'Public ReadOnly Property DTypeList As ObservableCollection(Of CustomTypeViewModel)
        '    Get
        '        Return _DTypeList
        '    End Get
        'End Property


        Private ReadOnly _DeleteField As ICommand = New DeleteFieldCommand(Me)
        Public ReadOnly Property DeleteField As ICommand
            Get
                Return _DeleteField
            End Get
        End Property

        Private ReadOnly _LocateField As ICommand = New LocateFieldCommand(Me)
        Public ReadOnly Property LocateField As ICommand
            Get
                Return _LocateField
            End Get
        End Property

        Private Class DeleteFieldCommand
            Inherits ViewModelCommandBase(Of MergeCustomViewModel)

            Public Sub New(ByVal model As MergeCustomViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                'RWebReportingWindow.DeleteFieldItemCommand.Execute(Me.Model._Field, Application.Current.MainWindow)

                '//ARS-Task-999b
                Dim obj = TryCast(parameter, MergeCustomViewModel)
                Dim strConfirm As String = "Delete this field"
                If obj IsNot Nothing Then
                    strConfirm += ": " & obj.DisplayName
                End If
                If MessageBox.Show(strConfirm & "?", "Delete field", MessageBoxButton.YesNo, MessageBoxImage.Question) = vbYes Then
                    RWebReportingWindow.DeleteFieldItemCommand.Execute(Me.Model._Field, Application.Current.MainWindow)
                End If
                '//end of ARS-Task-999b
            End Sub
        End Class
        Private Class LocateFieldCommand
            Inherits ViewModelCommandBase(Of MergeCustomViewModel)

            Public Sub New(ByVal model As MergeCustomViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                RWebReportingWindow.LocateFieldItemCommand.Execute(Me.Model._Field, Application.Current.MainWindow)
            End Sub
        End Class

        'ARS-20121203
        Private Sub _DTypeList_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _DTypeList.PropertyChanged
            'if selected Custom Type changed, refresh Custom Object list
            If (e.PropertyName = "DDTypeKey") Then
                _DObjectList = getObjectList(_DTypeList.DDTypeKey)
                _Field.CustomFieldTypeKey = _DTypeList.DDTypeKey

                NotifyPropertyChanged("DObjectList") 'ARS-20121203
                NotifyPropertyChanged("DDTypeKey")

            End If
        End Sub

        'ARS-20121203
        Private Function getObjectList(ByVal selectedType As String, Optional ByVal dropdownObjectKey As String = Nothing) As CustomObjectViewModel
            'get all Custom Objects filtered by selected Custom Type
            Dim obj = From e In _Field.CustomFieldDropdownObjectList Where e.DropdownObjectTypeKey = selectedType
                      Select e
            Dim ret As New CustomObjectViewModel(obj.ToList(), dropdownObjectKey)

            Return ret
        End Function

        Private Sub defaultCustomParameter(ByVal pTypeKey As String)
            If pTypeKey = "4" Then
                _Field.CustomFieldCustomParameter = "GraphTypeName=" & Chr(13) & "GraphSurveyName=" & Chr(13) & "UserSetName=" & Chr(13) & "Formation=" & Chr(13) & "Point=" & Chr(13) & "LockAspect="
                'YFC 20150218
            ElseIf pTypeKey = "1" Then
                _Field.CustomFieldCustomParameter = "UserSet="
            ElseIf pTypeKey = "3" Then
                _Field.CustomFieldCustomParameter = "Platform=" & Chr(13) & "PlatformName="
            ElseIf pTypeKey = "6" Then
                _Field.CustomFieldCustomParameter = "DateMud=" & Chr(13) & "PlotType=" & Chr(13) & "BHT=" & Chr(13) & "PlotTemp=" & Chr(13) & "Normalize=" & Chr(13) & "NormalizeCalc="
            ElseIf pTypeKey = "2" Then
                _Field.CustomFieldCustomParameter = "Show6AMSeries=" & Chr(13) & "ShowMidnightSeries=" & Chr(13) & "ShowLessonsSeries=" & Chr(13) & "ShowAllLabels="
            ElseIf pTypeKey = "5" Then
                _Field.CustomFieldCustomParameter = "Suite=" & Chr(13) & "Run=" & Chr(13) & "View="
                '_Field.CustomFieldCustomParameter = "View="
            ElseIf pTypeKey = "7" Then
                _Field.CustomFieldCustomParameter = "Cuttings=" & Chr(13) & "R-SWC=" & Chr(13) & "P-SWC=" & Chr(13) & "Coring=" & Chr(13) & "Other=" & Chr(13) & _
                    "Quartz=" & Chr(13) & "Plagioclase=" & Chr(13) & "K-feldspar=" & Chr(13) & "Apatite=" & Chr(13) & "Calcite=" & Chr(13) & "Dolomite=" & Chr(13) & _
                    "Siderite=" & Chr(13) & "Smectite=" & Chr(13) & "Illite=" & Chr(13) & "Chlorite=" & Chr(13) & "Kaolinite=" & Chr(13) & "Data="
            ElseIf pTypeKey = "8" Then
                _Field.CustomFieldCustomParameter = "Cuttings=" & Chr(13) & "R-SWC=" & Chr(13) & "P-SWC=" & Chr(13) & "Coring=" & Chr(13) & "Other=" & Chr(13) & _
                    "Alkane=" & Chr(13) & "Aromatic=" & Chr(13) & "Data="
            ElseIf pTypeKey = "9" Then
                _Field.CustomFieldCustomParameter = "View="
            ElseIf pTypeKey = "10" Then
                _Field.CustomFieldCustomParameter = "View="
            ElseIf pTypeKey = "11" Then
                _Field.CustomFieldCustomParameter = "View="
            ElseIf pTypeKey = "12" Then
                _Field.CustomFieldCustomParameter = "Run="
            ElseIf pTypeKey = "13" Then
                _Field.CustomFieldCustomParameter = "SuiteandRun="
            ElseIf pTypeKey = "14" Then
                _Field.CustomFieldCustomParameter = "Suite="
            Else
                _Field.CustomFieldCustomParameter = ""
            End If

            _DCustomParameter = New CustomParameterViewModel(_Field.CustomFieldCustomParameter, pTypeKey)
            _Field.CustomFieldCustomParameter = _DCustomParameter.DDCustomParameter
        End Sub

        'Add YFC 20230905 == Add Company Logo ====================
        Private Sub _DObjectList_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _DObjectList.PropertyChanged
            If (e.PropertyName = "DDObjectKey") Then
                _Field.CustomFieldObjectKey = _DObjectList.DDObjectKey
                If _DObjectList.DDObjectKey = "15" Or _DObjectList.DDObjectKey = "16" Then
                    _DCustomParameterVisible = Visibility.Hidden
                Else
                    _DCustomParameterVisible = Visibility.Visible
                End If
                defaultCustomParameter(_Field.CustomFieldObjectKey)

                NotifyPropertyChanged("DDObjectKey")
                NotifyPropertyChanged("DCustomParameter")
                NotifyPropertyChanged("DCustomParameterVisible")

            End If
        End Sub
        'Add YFC 20230905 == Add Company Logo ====================

        'Private Sub _DObjectList_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _DObjectList.PropertyChanged
        '    If (e.PropertyName = "DDObjectKey") Then
        '        _Field.CustomFieldObjectKey = _DObjectList.DDObjectKey
        '        defaultCustomParameter(_Field.CustomFieldObjectKey)
        '        NotifyPropertyChanged("DDObjectKey")
        '        NotifyPropertyChanged("DCustomParameter")
        '    End If
        'End Sub

        Private Sub _DCustomParameter_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _DCustomParameter.PropertyChanged
            If (e.PropertyName = "DDCustomParameter") Then
                _Field.CustomFieldCustomParameter = _DCustomParameter.DDCustomParameter
                NotifyPropertyChanged("DDCustomParameter")
            End If
        End Sub

        'Private Sub _Field_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _Field.PropertyChanged
        '    If (e.PropertyName = "DObjectKey") Then
        '        _DObjectList.DDObjectKey = _Field.DropdownObjectKey
        '    End If

        '    If (e.PropertyName = "DTypeKey") Then
        '        _DTypeList.DDTypeKey = _Field.DropdownTypeKey
        '    End If
        'End Sub

        'Private Sub _Field_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _Field.PropertyChanged
        '    If (e.PropertyName = "IsCheckedCustom") Then
        '        _Field.DropdownIsCheckedCustom = _IsCheckedCustom
        '        NotifyPropertyChanged("IsCheckedCustom")
        '    End If
        'End Sub




        
        'Private Sub _RefreshData_RefreshDataCombo(ByRef e As System.Windows.Input.ExecutedRoutedEventArgs) Handles _RefreshData.RefreshDataCombo
        '    MessageBox.Show("Ada Refresh Data")
        'End Sub

        Private Sub MergeCustomViewModel_RefreshDataCombo()
            defaultCustomParameter("1")
            NotifyPropertyChanged("DDObjectKey")
            NotifyPropertyChanged("DCustomParameter")

            defaultCustomParameter(_DObjectList.DDObjectKey)
            NotifyPropertyChanged("DDObjectKey")
            NotifyPropertyChanged("DCustomParameter")

        End Sub
    End Class
End Namespace

