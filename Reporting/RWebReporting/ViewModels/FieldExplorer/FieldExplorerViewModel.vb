Imports RWebReporting.TextUtility



Namespace ViewModels.FieldExplorer
    Public Class FieldExplorerViewModel
        Inherits ViewModelBase

        Public Event RefreshDataCombo()
        Protected Overridable Sub OnRefreshDataCombo()
            RaiseEvent RefreshDataCombo()
        End Sub

        Private WithEvents _RWebReportingWindow As RWebReportingWindow

        Public Sub New(ByVal rWebReportingWindow As RWebReportingWindow)
            _RWebReportingWindow = rWebReportingWindow
            _RWebReportingWindow_CurrentEditorChanged(_RWebReportingWindow, EventArgs.Empty)

            AddHandler _RWebReportingWindow.RefreshDataCombo, AddressOf _RWebReportingWindow_RefreshDataCombo
        End Sub

        Private _FieldList As MergeFieldListViewModel
        Public Property FieldList As MergeFieldListViewModel
            Get
                Return _FieldList
            End Get
            Set(ByVal value As MergeFieldListViewModel)
                If value IsNot _FieldList Then
                    _FieldList = value
                    Me.NotifyPropertyChanged("FieldList")
                End If
            End Set
        End Property

        Private _TableList As MergeTableListViewModel
        Public Property TableList As MergeTableListViewModel
            Get
                Return _TableList
            End Get
            Set(ByVal value As MergeTableListViewModel)
                If value IsNot _TableList Then
                    _TableList = value
                    Me.NotifyPropertyChanged("TableList")
                End If
            End Set
        End Property

        '---------------------------------------------------------------------
        'Add YFC 20130701
        '---------------------------------------------------------------------
        Private _CustomFieldList As MergeCustomListViewModel
        Public Property CustomFieldList As MergeCustomListViewModel
            Get
                Return _CustomFieldList
            End Get
            Set(ByVal value As MergeCustomListViewModel)
                If value IsNot _CustomFieldList Then
                    _CustomFieldList = value
                    Me.NotifyPropertyChanged("CustomFieldList")
                End If
            End Set
        End Property
        '---------------------------------------------------------------------

        Private Sub _RWebReportingWindow_CurrentEditorChanged(ByVal sender As Object, ByVal e As EventArgs) Handles _RWebReportingWindow.CurrentEditorChanged
            Dim editor = _RWebReportingWindow.GetCurrentEditor()
            If editor IsNot Nothing Then

                RemoveHandler editor.MergeTableList.CollectionChanged, AddressOf HandleMergeTableListCollectionChanged

                Me.FieldList = New MergeFieldListViewModel(editor.FieldsCollection)

                '---------------------------------------------------------------------------------
                'Add YFC 20130107
                '---------------------------------------------------------------------------------
                Me.CustomFieldList = New MergeCustomListViewModel(editor.CustomsCollection, Me)
                '---------------------------------------------------------------------------------

                Me.TableList = New MergeTableListViewModel(editor.MergeTableList)

                AddHandler editor.MergeTableList.CollectionChanged, AddressOf HandleMergeTableListCollectionChanged

            Else
                Me.FieldList = Nothing
                Me.TableList = Nothing
                Me.CustomFieldList = Nothing
            End If
        End Sub


        Private Sub HandleMergeTableListCollectionChanged(ByVal sender As Object, ByVal e As EventArgs)
            '
        End Sub

        Private Sub _RWebReportingWindow_RefreshDataCombo()
            OnRefreshDataCombo()
        End Sub

        
    End Class
End Namespace
