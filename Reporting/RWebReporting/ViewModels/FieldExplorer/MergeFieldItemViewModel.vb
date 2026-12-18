Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel

Namespace ViewModels.FieldExplorer
    Public Class MergeFieldItemViewModel
        Inherits ViewModelBase

        Private WithEvents _Field As MergeFieldItem

        Sub New(ByVal field As MergeFieldItem)
            _Field = field
            _ParameterList = New ObservableCollection(Of DatasetParameterViewModel)(From parameter In _Field.ParameterList
                                                                                    Select New DatasetParameterViewModel(parameter))
        End Sub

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

        Private _ParameterList As ObservableCollection(Of DatasetParameterViewModel)
        Public ReadOnly Property ParameterList As ObservableCollection(Of DatasetParameterViewModel)
            Get
                Return _ParameterList
            End Get
        End Property

        Private Sub _Field_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _Field.PropertyChanged
            Select Case e.PropertyName
                Case "ParameterList"
                    _ParameterList = New ObservableCollection(Of DatasetParameterViewModel)(From parameter In _Field.ParameterList
                                                                                            Select New DatasetParameterViewModel(parameter))
                    Me.NotifyPropertyChanged("ParameterList")
            End Select
        End Sub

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
            Inherits ViewModelCommandBase(Of MergeFieldItemViewModel)

            Public Sub New(ByVal model As MergeFieldItemViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                'RWebReportingWindow.DeleteFieldItemCommand.Execute(Me.Model._Field, Application.Current.MainWindow)

                '//ARS-Task-999b
                Dim obj = TryCast(parameter, MergeFieldItemViewModel)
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
            Inherits ViewModelCommandBase(Of MergeFieldItemViewModel)

            Public Sub New(ByVal model As MergeFieldItemViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                RWebReportingWindow.LocateFieldItemCommand.Execute(Me.Model._Field, Application.Current.MainWindow)
            End Sub
        End Class
    End Class
End Namespace