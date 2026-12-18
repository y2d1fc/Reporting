Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel
Imports System.Collections.Specialized

Namespace ViewModels.FieldExplorer
    Public Class MergeTableViewModel
        Inherits ViewModelBase

        'Private WithEvents _Table As MergeTable
        Private _AvailableFields As IList(Of FieldDefinition)

        Private __Table As MergeTable
        Private Property _Table As MergeTable
            Set(ByVal value As MergeTable)
                If __Table IsNot Nothing Then
                    RemoveHandler __Table.PropertyChanged, AddressOf _Table_PropertyChanged
                End If
                __Table = value
                AddHandler __Table.PropertyChanged, AddressOf _Table_PropertyChanged
            End Set
            Get
                syncParameterList()
                Return __Table
            End Get
        End Property


        Sub New(ByVal table As MergeTable)
            _Table = table

            If _Table.GroupFieldList IsNot Nothing Then
                _GroupFieldList = New MergeFieldListViewModel(_Table.GroupFieldList)
            End If

            If _Table.ParameterList IsNot Nothing Then
                _ParameterList = New ObservableCollection(Of DatasetParameterViewModel)(From parameter In _Table.ParameterList
                                                                                        Select New DatasetParameterViewModel(parameter))
            End If

            _AvailableFields = FieldDefinition.GenerateDefinitions(_Table.GetBaseClass())

            _SortColumns = New SortColumnListViewModel(_Table.SortColumn, _AvailableFields)
        End Sub

        Public ReadOnly Property DataTableID As Integer
            Get
                Return _Table.DataTableID
            End Get
        End Property
        Public ReadOnly Property DataTableName As String
            Get
                Return _Table.DataTableName
            End Get
        End Property
        Public ReadOnly Property DisplayParameters As Boolean
            Get
                Return _Table.DisplayParameters
            End Get
        End Property

        Private _GroupFieldList As MergeFieldListViewModel
        Public ReadOnly Property GroupFieldList As MergeFieldListViewModel
            Get
                Return _GroupFieldList
            End Get
        End Property

        Private _IsSelected As Boolean
        Public Property IsSelected As Boolean
            Get
                Return _IsSelected
            End Get
            Set(ByVal value As Boolean)
                If value <> _IsSelected Then
                    _IsSelected = value
                    Me.NotifyPropertyChanged("IsSelected")
                End If
            End Set
        End Property

        Private _ParameterList As ObservableCollection(Of DatasetParameterViewModel)
        Public ReadOnly Property ParameterList As ObservableCollection(Of DatasetParameterViewModel)
            Get
                Return _ParameterList
            End Get
        End Property

        Public ReadOnly Property RepeatingTable As Boolean
            Get
                Return _Table.IsRepeatingTable
            End Get
        End Property

        Private ReadOnly _DeleteTable As ICommand = New DeleteTableCommand(Me)
        Public ReadOnly Property DeleteTable As ICommand
            Get
                Return _DeleteTable
            End Get
        End Property

        Private ReadOnly _LocateTable As ICommand = New LocateTableCommand(Me)
        Public ReadOnly Property LocateTable As ICommand
            Get
                Return _LocateTable
            End Get
        End Property

        Private WithEvents _SortColumns As SortColumnListViewModel
        Public ReadOnly Property SortColumns As SortColumnListViewModel
            Get
                Return _SortColumns
            End Get
        End Property

        Private Class DeleteTableCommand
            Inherits ViewModelCommandBase(Of MergeTableViewModel)

            Public Sub New(ByVal model As MergeTableViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                'RWebReportingWindow.DeleteTableItemCommand.Execute(Me.Model._Table, Application.Current.MainWindow)

                '//ARS-Task-999b
                Dim obj = TryCast(parameter, MergeTableViewModel)
                Dim strConfirm As String = "Delete this table"
                If obj IsNot Nothing Then
                    strConfirm += ": " & obj.DataTableName
                End If
                If MessageBox.Show(strConfirm & "?", "Delete table", MessageBoxButton.YesNo, MessageBoxImage.Question) = vbYes Then
                    RWebReportingWindow.DeleteTableItemCommand.Execute(Me.Model._Table, Application.Current.MainWindow)
                End If
                '//end of ARS-Task-999b
            End Sub
        End Class
        Private Class LocateTableCommand
            Inherits ViewModelCommandBase(Of MergeTableViewModel)

            Public Sub New(ByVal model As MergeTableViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                RWebReportingWindow.LocateTableItemCommand.Execute(Me.Model._Table, Application.Current.MainWindow)
            End Sub
        End Class


        Private Sub _Table_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) 'Handles _Table.PropertyChanged
            Select Case e.PropertyName
                Case "GroupFieldList"
                    _GroupFieldList = New MergeFieldListViewModel(_Table.GroupFieldList)
                    Me.NotifyPropertyChanged("GroupFieldList")
                Case "ParameterList"
                    _ParameterList = New ObservableCollection(Of DatasetParameterViewModel)(From parameter In _Table.ParameterList
                                                                                            Select New DatasetParameterViewModel(parameter))
                    Me.NotifyPropertyChanged("ParameterList")

                Case "Include"
                    'Dim sTemp As String = ""
                    'Dim dsp As RWebObjects.DatasetParameter = CType(sender, RWebObjects.DatasetParameter)
                    'Dim sTemp2 As String = ""

                    'syncParameterList()



            End Select
        End Sub

        Private Sub syncParameterList()
            'If __Table IsNot Nothing Then
            '    If __Table.ParameterList.Count = 0 Then
            '        If _ParameterList IsNot Nothing Then
            '            For Each p In _ParameterList
            '                __Table.ParameterList.Add(p.Parameter)
            '            Next
            '        End If
            '    End If
            'End If

            If _ParameterList IsNot Nothing AndAlso __Table.ParameterList IsNot Nothing Then
                __Table.ParameterList.Clear()
                For Each p In _ParameterList
                    __Table.ParameterList.Add(p.Parameter)
                Next


            End If

        End Sub
        

        Private Sub _SortColumns_Changed(ByVal sender As Object, ByVal e As System.EventArgs) Handles _SortColumns.Changed
            _Table.SortColumn = Me.SortColumns.ToString()
        End Sub

    End Class
End Namespace