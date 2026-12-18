Imports System.Runtime.CompilerServices

Namespace Conversion
    Public Module Conversion
        Public Function CNBool(ByVal source As Object) As Boolean?
            If IsDBNull(source) Then
                Return Nothing
            Else
                Return CBool(source)
            End If
        End Function

        'Public Function CNDate(ByVal source As Object) As Date?
        '    If IsDBNull(source) Then
        '        Return Nothing
        '    Else
        '        Return CDate(source)
        '    End If
        'End Function


        Public Function CNDate(ByVal source As Object) As DateTime?
            If IsDBNull(source) Then
                Return Nothing
            Else
                Return CDate(source)
            End If
        End Function

        Public Function CNDbl(ByVal source As Object) As Double?
            If IsDBNull(source) Then
                Return Nothing
            Else
                Return CDbl(source)
            End If
        End Function

        Public Function CNGuid(ByVal source As Object) As Guid?
            If IsDBNull(source) Then
                Return Nothing
            Else
                Return DirectCast(source, Guid)
            End If
        End Function

        Public Function CNInt(ByVal source As Object) As Integer?
            If IsDBNull(source) Then
                Return Nothing
            Else
                Return CInt(source)
            End If
        End Function

        Public Function SafeToString(ByVal source As Object) As String
            If IsDBNull(source) Then
                Return Nothing
            Else
                Return source.ToString()
            End If
        End Function

        Public Function Abs(ByVal value As Double?) As Double?
            If value.HasValue Then
                Return Math.Abs(value.Value)
            Else
                Return Nothing
            End If
        End Function
    End Module
End Namespace