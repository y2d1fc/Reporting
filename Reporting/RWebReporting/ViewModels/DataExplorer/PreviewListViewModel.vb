Imports System.Data

Namespace ViewModels.DataExplorer
    Public Class PreviewListViewModel
        Inherits ViewModelBase

        Public Shared Function Create(ByVal dataTable As DataTable) As PreviewListViewModel
            Dim columns = Aggregate column In dataTable.Columns.Cast(Of DataColumn)()
                          Select PreviewColumnViewModel.Create(column)
                          Into ToList()

            Dim rows = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                       Select PreviewRowViewModel.Create(row)
                       Into ToList()

            Dim previewList = New PreviewListViewModel(columns, rows)

            Return previewList
        End Function

        Private Sub New(ByVal columns As IList(Of PreviewColumnViewModel), ByVal rows As IList(Of PreviewRowViewModel))
            _Columns = columns
            _Rows = rows
        End Sub

        Private ReadOnly _Columns As IList(Of PreviewColumnViewModel)
        Public ReadOnly Property Columns As IList(Of PreviewColumnViewModel)
            Get
                Return _Columns
            End Get
        End Property

        Private ReadOnly _Rows As IList(Of PreviewRowViewModel)
        Public ReadOnly Property Rows As IList(Of PreviewRowViewModel)
            Get
                Return _Rows
            End Get
        End Property

        Public Sub MoveColumn(ByVal oldIndex As Integer, ByVal newIndex As Integer)
            If oldIndex > newIndex Then
                Me.MoveColumnBackward(oldIndex, newIndex)
            Else
                Me.MoveColumnForward(oldIndex, newIndex)
            End If
        End Sub

        Private Sub MoveColumnBackward(ByVal oldIndex As Integer, ByVal newIndex As Integer)
            Dim column = Me.Columns(oldIndex)

            For i = oldIndex To newIndex + 1 Step -1
                Me.Columns(i) = Me.Columns(i - 1)
            Next

            Me.Columns(newIndex) = column
        End Sub

        Private Sub MoveColumnForward(ByVal oldIndex As Integer, ByVal newIndex As Integer)
            Dim column = Me.Columns(oldIndex)

            For i = oldIndex To newIndex - 1
                Me.Columns(i) = Me.Columns(i + 1)
            Next

            Me.Columns(newIndex) = column
        End Sub
    End Class
End Namespace