Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel
Imports System.Collections.Specialized

Namespace ViewModels.FieldExplorer
    Public Class MergeFieldListViewModel
        Inherits ViewModelBase

        Private WithEvents _FieldsCollection As ObservableCollection(Of MergeFieldItem)
        Public Sub New(ByVal fieldsCollection As ObservableCollection(Of MergeFieldItem))
            _FieldsCollection = fieldsCollection
            _Fields = New ObservableCollection(Of MergeFieldItemViewModel)(From field In _FieldsCollection
                                                                           Select New MergeFieldItemViewModel(field))
        End Sub

        Private _Fields As ObservableCollection(Of MergeFieldItemViewModel)
        Public Property Fields As ObservableCollection(Of MergeFieldItemViewModel)
            Get
                Return _Fields
            End Get
            Set(ByVal value As ObservableCollection(Of MergeFieldItemViewModel))
                If value IsNot _Fields Then
                    _Fields = value
                    Me.NotifyPropertyChanged("Fields")
                End If
            End Set
        End Property

        Private _SelectedIndex As Integer
        Public Property SelectedIndex As Integer
            Get
                Return _SelectedIndex
            End Get
            Set(ByVal value As Integer)
                If value <> _SelectedIndex Then
                    _SelectedIndex = value
                    Me.NotifyPropertyChanged("SelectedIndex")
                End If
            End Set
        End Property
        Public Property SelectedField As MergeFieldItemViewModel
            Get
                Return Me.Fields.ElementAtOrDefault(Me.SelectedIndex)
            End Get
            Set(ByVal value As MergeFieldItemViewModel)
                Me.SelectedIndex = Me.Fields.IndexOf(value)
            End Set
        End Property

        Private Sub _FieldsCollection_CollectionChanged(ByVal sender As Object, ByVal e As NotifyCollectionChangedEventArgs) Handles _FieldsCollection.CollectionChanged
            If e.OldItems IsNot Nothing Then
                For Each removeField In Aggregate oldItem In e.OldItems.Cast(Of MergeFieldItem)()
                                        Join field In Me.Fields
                                        On oldItem.FieldId Equals field.FieldId
                                        Select field
                                        Into ToList()

                    Me.Fields.Remove(removeField)
                Next
            End If
            If e.NewItems IsNot Nothing Then
                For Each addField In e.NewItems.Cast(Of MergeFieldItem)()
                    Me.Fields.Add(New MergeFieldItemViewModel(addField))
                Next
            End If
        End Sub

        Private Sub MergeFieldListViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "SelectedIndex"
                    Me.NotifyPropertyChanged("SelectedField")
            End Select
        End Sub
    End Class
End Namespace