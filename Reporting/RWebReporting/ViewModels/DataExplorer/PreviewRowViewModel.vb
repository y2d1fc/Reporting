Imports System.Data

Namespace ViewModels.DataExplorer
    Public Class PreviewRowViewModel
        Inherits ViewModelBase

        Public Shared Function Create(ByVal dataRow As datarow) As PreviewRowViewModel
            Dim items = Aggregate item In dataRow.ItemArray
                        Select s = item.ToString()
                        Into ToList()

            Return New PreviewRowViewModel(items)
        End Function

        Private Sub New(ByVal items As IList(Of String))
            _Items = items
        End Sub

        Private ReadOnly _Items As IList(Of String)
        Default Public ReadOnly Property Items(ByVal index As Integer) As String
            Get
                Return _Items(index)
            End Get
        End Property
    End Class
End Namespace