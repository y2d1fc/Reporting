Imports RWebReporting.TextUtility
Imports System.Collections.Specialized
Imports System.Collections.ObjectModel

Namespace ViewModels.FieldExplorer
    Public Class MergeTableListViewModel
        Inherits ViewModelBase

        Private WithEvents _MergeTableList As ObservableCollection(Of MergeTable)
        Public Sub New(ByVal mergeTableList As ObservableCollection(Of MergeTable))
            _MergeTableList = mergeTableList
            _Tables = New ObservableCollection(Of MergeTableViewModel)(From table In _MergeTableList
                                                                       Select New MergeTableViewModel(table))
        End Sub

        Private _Tables As ObservableCollection(Of MergeTableViewModel)
        Public Property Tables As ObservableCollection(Of MergeTableViewModel)
            Get
                Return _Tables
            End Get
            Set(ByVal value As ObservableCollection(Of MergeTableViewModel))
                If value IsNot _Tables Then
                    _Tables = value
                    Me.NotifyPropertyChanged("Tables")
                End If
            End Set
        End Property

        Public Property SelectedTable As MergeTableViewModel
            Get
                Return Aggregate table In _Tables
                       Where table.IsSelected
                       Into SingleOrDefault()
            End Get
            Set(ByVal value As MergeTableViewModel)
                Dim currentValue = Me.SelectedTable
                If value IsNot currentValue Then
                    If currentValue IsNot Nothing Then
                        currentValue.IsSelected = False
                    End If
                    If value IsNot Nothing Then
                        value.IsSelected = True
                    End If
                End If
            End Set
        End Property

        Private Sub _MergeTableList_CollectionChanged(ByVal sender As Object, ByVal e As NotifyCollectionChangedEventArgs) Handles _MergeTableList.CollectionChanged
            If e.OldItems IsNot Nothing Then
                For Each oldTable In Aggregate oldItem In e.OldItems.Cast(Of MergeTable)()
                                     Join table In Me.Tables
                                     On oldItem.DataTableID Equals table.DataTableID
                                     Select table
                                     Into ToList()

                    Me.Tables.Remove(oldTable)
                Next
            End If
            If e.NewItems IsNot Nothing Then
                For Each newTable In e.NewItems.Cast(Of MergeTable)()
                    Me.Tables.Add(New MergeTableViewModel(newTable))
                Next
            End If
        End Sub


    End Class
End Namespace