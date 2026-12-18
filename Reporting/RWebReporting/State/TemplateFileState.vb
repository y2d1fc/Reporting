Option Strict On

Imports RWebObjects
Imports RWebReporting.TextUtility
Imports RWebReporting.State

Namespace State
    Public Class TemplateFileState

        Public Sub New()
            Me.SavedInVersion = My.Application.Info.Version.ToString()
            Me.TypeTemplate = String.Empty
        End Sub

        Public Property SavedInVersion As String

        'YFC 20150207
        Public Property TypeTemplate As String

        Public Property DataFieldsList() As New List(Of TableState)
        Public Property DataTablesList() As New List(Of TableState)
        'Public Property DataCustomList() As New List(Of TableState)

        Public Property MainDocumentState As DocumentState

        Public Sub RemoveDataField(ByVal fieldID As Integer)
            Dim fieldToBeDeleted = Me.DataFieldsList.FirstOrDefault(Function(item) item.ControlIdentifier = fieldID)
            If fieldToBeDeleted IsNot Nothing Then
                Me.DataFieldsList.Remove(fieldToBeDeleted)
            End If
        End Sub

        Public Sub RemoveDataTable(ByVal tableID As Integer)
            Dim tableToBeDeleted = Me.DataTablesList.FirstOrDefault(Function(item) item.ControlIdentifier = tableID)
            If tableToBeDeleted IsNot Nothing Then
                Me.DataTablesList.Remove(tableToBeDeleted)
            End If
        End Sub

        'Public Sub RemoveCustomTable(ByVal customID As Integer)
        '    Dim customToBeDeleted = Me.DataCustomList.FirstOrDefault(Function(item) item.ControlIdentifier = customID)
        '    If customToBeDeleted IsNot Nothing Then
        '        Me.DataTablesList.Remove(customToBeDeleted)
        '    End If
        'End Sub

    End Class
End Namespace