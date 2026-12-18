Namespace ViewModels.FormatPageNumber
    Public Class InsertPageNumberDialogViewModel
        Inherits OkCancelDialogViewModelBase

        Public Sub New(ByVal startNumber As Integer?, ByVal selectedNumberFormat As TXTextControl.NumberFormat)
            Me.NumberFormat = New NumberFormatListViewModel(selectedNumberFormat)
            Me.PageNumberType = New PageNumberTypeUserControlViewModel(startNumber)
        End Sub

        Public Property NumberFormat As NumberFormatListViewModel
        Public Property PageNumberType As PageNumberTypeUserControlViewModel
    End Class
End Namespace