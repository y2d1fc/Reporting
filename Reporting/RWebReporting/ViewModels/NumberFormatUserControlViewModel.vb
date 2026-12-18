Imports System.ComponentModel

Public Class NumberFormatUserControlViewModel
    Implements INotifyPropertyChanged

    Public Sub New(ByVal selectedNumberFormat As TXTextControl.NumberFormat)
        Me.NumberFormats = {New NumberFormatViewModel(TXTextControl.NumberFormat.ArabicNumbers, "Arabic numerals (1, 2, 3, …)", True),
                            New NumberFormatViewModel(TXTextControl.NumberFormat.CapitalLetters, "Capital letters (A, B, C, …)"),
                            New NumberFormatViewModel(TXTextControl.NumberFormat.Letters, "Lowercase letters (a, b, c, …)"),
                            New NumberFormatViewModel(TXTextControl.NumberFormat.RomanNumbers, "Capital Roman numerals (I, II, III, …)"),
                            New NumberFormatViewModel(TXTextControl.NumberFormat.SmallRomanNumbers, "Lowercase Roman numerals (i, ii, iii, …)")}
        Me.SelectedNumberFormat = selectedNumberFormat
    End Sub

    Public Property NumberFormats As IEnumerable(Of NumberFormatViewModel)

    Public Property SelectedIndex As Integer
        Get
            Return Enumerable.Range(0, Me.NumberFormats.Count).Single(Function(i) Me.NumberFormats(i).IsSelected)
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

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
    Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
        If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class

Public Class NumberFormatViewModel
    Public Sub New(ByVal txTextControlNumberFormat As TXTextControl.NumberFormat, ByVal caption As String, Optional ByVal isSelected As Boolean = False)
        Me.TxTextControlNumberFormat = txTextControlNumberFormat
        Me.Caption = caption
        Me.IsSelected = isSelected
    End Sub
    Public Property TxTextControlNumberFormat As TXTextControl.NumberFormat
    Public Property Caption As String
    Public Property IsSelected As Boolean
End Class