Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel
Imports System.Collections.Specialized

Namespace ViewModels.FieldExplorer
    Public Class MergeCustomListViewModel
        Inherits ViewModelBase

        Public Event RefreshDataCombo()
        Protected Overridable Sub OnRefreshDataCombo()
            RaiseEvent RefreshDataCombo()
        End Sub

        Private WithEvents _FieldExplorerViewModel As FieldExplorerViewModel

        
        'Private WithEvents _CustomFieldsCollection As ObservableCollection(Of MergeCustomField)
        'Public Sub New(ByVal customFieldsCollection As ObservableCollection(Of MergeCustomField))
        '    _CustomFieldsCollection = customFieldsCollection
        '    _CustomFields = New ObservableCollection(Of MergeCustomViewModel)(From customField In _CustomFieldsCollection
        '                                                                   Select New MergeCustomViewModel(customField))
        'End Sub

        'Public Sub New(ByVal fieldExplorerViewModel As FieldExplorerViewModel)
        '    _FieldExplorerViewModel = fieldExplorerViewModel
        '    AddHandler _FieldExplorerViewModel.RefreshDataCombo, AddressOf _FieldExplorerViewModel_RefreshDataCombo
        'End Sub

        Private WithEvents _CustomFieldsCollection As ObservableCollection(Of MergeFieldItem)
        Public Sub New(ByVal customFieldsCollection As ObservableCollection(Of MergeFieldItem), Optional ByVal fieldExplorerViewModel As FieldExplorerViewModel = Nothing)
            _CustomFieldsCollection = customFieldsCollection
            _CustomFields = New ObservableCollection(Of MergeCustomViewModel)(From customField In _CustomFieldsCollection
                                                                Select New MergeCustomViewModel(customField))

            _FieldExplorerViewModel = fieldExplorerViewModel
            AddHandler _FieldExplorerViewModel.RefreshDataCombo, AddressOf _FieldExplorerViewModel_RefreshDataCombo
        End Sub

        Private _CustomFields As ObservableCollection(Of MergeCustomViewModel)
        Public Property CustomFields As ObservableCollection(Of MergeCustomViewModel)
            Get
                Return _CustomFields
            End Get
            Set(ByVal value As ObservableCollection(Of MergeCustomViewModel))
                If value IsNot _CustomFields Then
                    _CustomFields = value
                    Me.NotifyPropertyChanged("CustomFields")
                End If
            End Set
        End Property

        Private _CustomSelectedIndex As Integer
        Public Property CustomSelectedIndex As Integer
            Get
                Return _CustomSelectedIndex
            End Get
            Set(ByVal value As Integer)
                If value <> _CustomSelectedIndex Then
                    _CustomSelectedIndex = value
                    Me.NotifyPropertyChanged("CustomSelectedIndex")
                End If
            End Set
        End Property
        Public Property CustomSelectedField As MergeCustomViewModel
            Get
                Return Me.CustomFields.ElementAtOrDefault(Me.CustomSelectedIndex)
            End Get
            Set(ByVal value As MergeCustomViewModel)
                Me.CustomSelectedIndex = Me.CustomFields.IndexOf(value)
            End Set
        End Property

        'Private Sub _CustomFieldsCollection_CollectionChanged(ByVal sender As Object, ByVal e As NotifyCollectionChangedEventArgs) Handles _CustomFieldsCollection.CollectionChanged
        '    If e.OldItems IsNot Nothing Then
        '        For Each removeField In Aggregate oldItem In e.OldItems.Cast(Of MergeCustomField)()
        '                                Join field In Me.CustomFields
        '                                On oldItem.FieldId Equals field.FieldId
        '                                Select field
        '                                Into ToList()

        '            Me.CustomFields.Remove(removeField)
        '        Next
        '    End If
        '    If e.NewItems IsNot Nothing Then
        '        For Each addField In e.NewItems.Cast(Of MergeCustomField)()
        '            Me.CustomFields.Add(New MergeCustomViewModel(addField))
        '        Next
        '    End If
        'End Sub

        Private Sub _CustomFieldsCollection_CollectionChanged(ByVal sender As Object, ByVal e As NotifyCollectionChangedEventArgs) Handles _CustomFieldsCollection.CollectionChanged

            If e.OldItems IsNot Nothing Then
                For Each removeField In Aggregate oldItem In e.OldItems.Cast(Of MergeFieldItem)()
                                        Join field In Me.CustomFields
                                        On oldItem.FieldId Equals field.FieldId
                                        Select field
                                        Into ToList()

                    Me.CustomFields.Remove(removeField)
                Next
            End If
            If e.NewItems IsNot Nothing Then
                For Each addField In e.NewItems.Cast(Of MergeFieldItem)()
                    Me.CustomFields.Add(New MergeCustomViewModel(addField, Me))
                Next
            End If


        End Sub

        Private Sub MergeCustomListViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "CustomSelectedIndex"
                    Me.NotifyPropertyChanged("CustomSelectedField")
            End Select
        End Sub

        Private Sub _FieldExplorerViewModel_RefreshDataCombo()
            OnRefreshDataCombo()
        End Sub
    End Class
End Namespace

