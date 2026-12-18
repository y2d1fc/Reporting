Imports System.Collections.ObjectModel
Imports System.ComponentModel

<CLSCompliant(True)>
Public Class Project
    Public Sub New(ByVal projectId As String, ByVal projectName As String)
        Me.ProjectId = projectId
        Me.ProjectName = projectName
    End Sub

    Public Property ProjectId As String
    Public Property ProjectName As String
    Public Property WellDefintionList As New ObservableCollection(Of WellDefinition)
End Class
