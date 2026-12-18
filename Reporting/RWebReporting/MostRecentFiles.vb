Public Class MostRecentFiles
    Public Sub New()

    End Sub

    Public Shared Function RecentFileList() As Specialized.StringCollection
        Return My.Settings.recentFileList
    End Function


    Public Shared Sub AddFile(ByVal fileName As String)
        If My.Settings.recentFileList.Count > 10 Then
            My.Settings.recentFileList.RemoveAt(My.Settings.recentFileList.Count - 1)
        End If
        My.Settings.recentFileList.Add(fileName)

        My.Settings.Save()
    End Sub
End Class
