
Namespace TextUtility
    Public Class NoWellException
        Inherits Exception

        Public Sub New(ByVal wellId As String, ByVal holeId As String)
            MyBase.New(<temp>Either the well for the specified template was not found, or you do not have access to it.
Well ID: <%= wellId %>
Hole ID: <%= holeId %></temp>.Value)
        End Sub
    End Class
End Namespace
