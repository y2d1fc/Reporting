Imports System.ComponentModel
Imports System.Collections.ObjectModel

Namespace ViewModels.FormatPageNumber
    Public Class NumberFormatListViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal selectedNumberFormat As TXTextControl.NumberFormat)
            _NumberFormats.Add(New NumberFormatViewModel(TXTextControl.NumberFormat.ArabicNumbers, "Arabic numerals (1, 2, 3, …)", True))
            _NumberFormats.Add(New NumberFormatViewModel(TXTextControl.NumberFormat.CapitalLetters, "Capital letters (A, B, C, …)"))
            _NumberFormats.Add(New NumberFormatViewModel(TXTextControl.NumberFormat.Letters, "Lowercase letters (a, b, c, …)"))
            _NumberFormats.Add(New NumberFormatViewModel(TXTextControl.NumberFormat.RomanNumbers, "Capital Roman numerals (I, II, III, …)"))
            _NumberFormats.Add(New NumberFormatViewModel(TXTextControl.NumberFormat.SmallRomanNumbers, "Lowercase Roman numerals (i, ii, iii, …)"))
            Me.SelectedNumberFormat = selectedNumberFormat
        End Sub

        Private WithEvents _NumberFormats As New ObservableCollection(Of NumberFormatViewModel)()
        Public ReadOnly Property NumberFormats As ObservableCollection(Of NumberFormatViewModel)
            Get
                Return _NumberFormats
            End Get
        End Property

        Public Property SelectedIndex As Integer
            Get
                Return Aggregate i In Enumerable.Range(0, Me.NumberFormats.Count)
                       Where Me.NumberFormats(i).IsSelected
                       Into SingleOrDefault()
            End Get
            Set(ByVal value As Integer)
                For i = 0 To Me.NumberFormats.Count - 1
                    Me.NumberFormats(i).IsSelected = (value = i)
                Next
            End Set
        End Property

        Public Property SelectedNumberFormat As TXTextControl.NumberFormat
            Get
                Return (From nf In Me.NumberFormats
                        Where nf.IsSelected
                        Select nf.TxTextControlNumberFormat
                        ).SingleOrDefault()
            End Get
            Set(ByVal value As TXTextControl.NumberFormat)
                For Each numberFormatViewModel In Me.NumberFormats
                    numberFormatViewModel.IsSelected = (numberFormatViewModel.TxTextControlNumberFormat = value)
                Next
            End Set
        End Property

        Private Sub _NumberFormats_CollectionChanged(ByVal sender As Object, ByVal e As System.Collections.Specialized.NotifyCollectionChangedEventArgs) Handles _NumberFormats.CollectionChanged
            If e.OldItems IsNot Nothing Then
                For Each oldItem In e.OldItems.Cast(Of NumberFormatViewModel)()
                    RemoveHandler oldItem.PropertyChanged, AddressOf _NumberFormats_Item_PropertyChanged
                Next
            End If
            If e.NewItems IsNot Nothing Then
                For Each newItem In e.NewItems.Cast(Of NumberFormatViewModel)()
                    AddHandler newItem.PropertyChanged, AddressOf _NumberFormats_Item_PropertyChanged
                Next
            End If
        End Sub

        Private Sub _NumberFormats_Item_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            Select Case e.PropertyName
                Case "IsSelected"
                    Me.NotifyPropertyChanged("SelectedNumberFormat")
                    Me.NotifyPropertyChanged("SelectedIndex")
            End Select
        End Sub
    End Class
End Namespace