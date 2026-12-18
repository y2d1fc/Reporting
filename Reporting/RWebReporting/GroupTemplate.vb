Imports System.Collections.ObjectModel
Imports System.ComponentModel

<CLSCompliant(True)>
Public Class GroupTemplate
    Public Sub New(ByVal pathTemplate As String, ByVal folderName As String)
        Me.PathTemplate = pathTemplate
        Me.FolderName = folderName
    End Sub

    Public Property PathTemplate As String
    Public Property FolderName As String
End Class
