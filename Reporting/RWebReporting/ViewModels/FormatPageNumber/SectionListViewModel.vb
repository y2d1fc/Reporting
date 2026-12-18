Imports System.Collections.ObjectModel
Imports System.ComponentModel

Namespace ViewModels.FormatPageNumber
    Public Class SectionListViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal sections As IDictionary(Of Integer, State.SectionState))
            For Each kvp In sections.OrderBy(Function(k) k.Key)
                _Sections.Add(New SectionViewModel(kvp.Key, kvp.Value))
            Next
        End Sub

        Private WithEvents _Sections As New ObservableCollection(Of SectionViewModel)
        Public ReadOnly Property Sections As ObservableCollection(Of SectionViewModel)
            Get
                Return _Sections
            End Get
        End Property

        Public Property CurrentSection As SectionViewModel
            Get
                Return Aggregate section In Me.Sections
                       Where section.IsSelected
                       Into FirstOrDefault()
            End Get
            Set(ByVal value As SectionViewModel)
                Dim currentValue = Me.CurrentSection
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

        Private Sub _Sections_CollectionChanged(ByVal sender As Object, ByVal e As System.Collections.Specialized.NotifyCollectionChangedEventArgs) Handles _Sections.CollectionChanged
            If e.OldItems IsNot Nothing Then
                For Each oldItem In e.OldItems.Cast(Of SectionViewModel)()
                    RemoveHandler oldItem.PropertyChanged, AddressOf _Sections_Item_PropertyChanged
                Next
            End If
            If e.NewItems IsNot Nothing Then
                For Each newItem In e.NewItems.Cast(Of SectionViewModel)()
                    AddHandler newItem.PropertyChanged, AddressOf _Sections_Item_PropertyChanged
                Next
            End If
        End Sub

        Private Sub _Sections_Item_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            Select Case e.PropertyName
                Case "IsSelected"
                    Me.NotifyPropertyChanged("CurrentSection")
            End Select
        End Sub
    End Class
End Namespace