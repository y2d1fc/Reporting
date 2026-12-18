Imports System.Data

Namespace ViewModels.DataExplorer
    Public Class PreviewColumnViewModel
        Inherits ViewModelBase

        Public Shared Function Create(ByVal dataColumn As DataColumn) As PreviewColumnViewModel
            Return New PreviewColumnViewModel() With {.Caption = dataColumn.Caption,
                                                      .ColumnName = dataColumn.ColumnName}
        End Function

        Private Sub New()
        End Sub

        Public Property Caption As String
        Public Property ColumnName As String
    End Class
End Namespace