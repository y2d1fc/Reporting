Imports System.ComponentModel

Public Class InsertPageNumberDialogViewModel
    Inherits OkCancelDialogViewModelBase

    Public Sub New(ByVal startNumber As Integer?, ByVal selectedNumberFormat As TXTextControl.NumberFormat)
        Me.NumberFormat = New NumberFormatUserControlViewModel(selectedNumberFormat)
        Me.PageNumberType = New PageNumberTypeUserControlViewModel(startNumber)
    End Sub

    Public Property NumberFormat As NumberFormatUserControlViewModel
    Public Property PageNumberType As PageNumberTypeUserControlViewModel
End Class