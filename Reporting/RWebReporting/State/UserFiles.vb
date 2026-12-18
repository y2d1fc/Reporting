Option Strict On

Imports RWebObjects
Imports RWebReporting.TextUtility

Namespace State
    Public Class UserFiles
        Public Sub New()

        End Sub

        Public Property UserFiles As List(Of UserFile)

       

        Public Sub AddFile(ByVal fileName As String)
            If Me.UserFiles Is Nothing Then
                Me.UserFiles = New List(Of UserFile)
            End If

            Dim add As Boolean = True
            For Each s As UserFile In Me.UserFiles
                If s.FullName.ToLower.Equals(fileName.ToLower) Then
                    add = False
                    Exit For
                End If
            Next

            If add Then
                If Me.UserFiles.Count > 20 Then
                    Me.UserFiles.RemoveAt(0)
                End If


                Me.UserFiles.Add(New UserFile(fileName))
            End If

        End Sub

    End Class


    Public Class UserFile
        Public Sub New()

        End Sub

        Public Sub New(ByVal forFile As String)
            If Not String.IsNullOrEmpty(forFile) Then
                Dim s As String() = forFile.Split("\"c)
                If s.Count > 1 Then
                    Me.ShortName = s(s.Count - 1)
                End If
                Me.FullName = forFile
            End If
        End Sub

        Public Property ShortName As String
        Public Property FullName As String

        Public Overrides Function ToString() As String
            Return Me.ShortName
        End Function
    End Class
End Namespace
