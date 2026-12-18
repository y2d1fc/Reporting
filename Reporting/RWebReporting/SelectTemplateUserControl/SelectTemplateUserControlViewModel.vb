Imports System.IO

Public Class SelectTemplateUserControlViewModel
    Public Sub New()
        Me.FileCollection = Enumerable.Empty(Of FileInfoViewModel)()
        Me.TemplateSelectionRequired = False
    End Sub

    Public Sub New(ByVal templateDirectory As String)
        Me.FileCollection = (From fileName In Directory.GetFiles(templateDirectory)
                            Select New FileInfoViewModel(New FileInfo(fileName))).ToList()
        Me.TemplateSelectionRequired = True
    End Sub

    Public Property FileCollection As IEnumerable(Of FileInfoViewModel)
    Public Property TemplateSelectionRequired As Boolean

    Public ReadOnly Property SelectedFileInfo As FileInfo
        Get
            If Me.FileCollection IsNot Nothing Then
                Return (From f In Me.FileCollection
                       Where f.IsSelected
                       Select f.FileInfo).SingleOrDefault()
            Else
                Return Nothing
            End If
        End Get
    End Property
End Class

Public Class FileInfoViewModel
    Public Sub New(ByVal fileInfo As FileInfo)
        Me.FileInfo = fileInfo
        Me.Name = fileInfo.Name
        Me.LastWriteTime = fileInfo.LastWriteTime
    End Sub
    Public Property FileInfo As FileInfo
    Public Property IsSelected As Boolean
    Public Property Name As String
    Public Property LastWriteTime As Date
End Class