Namespace ViewModels.FieldExplorer
    Public Class SortCriterionParser
        Public Function Parse(ByVal str As String) As SortCriterionParserResult
            If str Is Nothing Then
                Throw New ArgumentNullException("str")
            End If

            Dim tokens = Me.Tokenise(str)

            If tokens.Count() <> 2 Then
                Throw New ArgumentException("Input must be a sort criterion in the form 'column {{ASC | DESC}}'.", str)
            End If

            Dim columnName = tokens(0).Trim()
            Dim direction = Me.GetDirection(tokens(1))

            Return New SortCriterionParserResult(columnName, direction)
        End Function

        Private Function Tokenise(ByVal str As String) As IEnumerable(Of String)
            If str.Contains("[") AndAlso str.Contains("]") Then
                Return str.Trim().Split({"["c, "]"c}, 2, StringSplitOptions.RemoveEmptyEntries)
            Else
                Return str.Trim().Split({" "c}, 2, StringSplitOptions.RemoveEmptyEntries)
            End If
        End Function

        Private Function GetDirection(ByVal str As String) As SortDirection
            Dim normalised = str.Trim().ToUpper()
            Select Case normalised
                Case "DESC", "DESCENDING"
                    Return SortDirection.Descending
                Case "ASC", "ASCENDING"
                    Return SortDirection.Ascending
                Case Else
                    Throw New ArgumentException("Input must be a sort criterion in the form 'column {{ASC | DESC}}'.", str)
            End Select
        End Function
    End Class
End Namespace