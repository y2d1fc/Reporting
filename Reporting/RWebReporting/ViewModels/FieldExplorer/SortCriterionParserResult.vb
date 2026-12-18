Namespace ViewModels.FieldExplorer
    Public Class SortCriterionParserResult
        Public Sub New(ByVal columnName As String, ByVal direction As SortDirection)
            Me.ColumnName = columnName
            Me.Direction = direction
        End Sub

        Public Property ColumnName As String
        Public Property Direction As SortDirection
    End Class
End Namespace