Imports Microsoft.Practices.EnterpriseLibrary.Logging
Imports System.IO
Imports System.Text


Public Class Logger
    Private Shared Sub Log(ByVal message As String, ByVal title As String, ByVal eventType As TraceEventType)
        Try
            Dim logInput As New LogEntry
            logInput.Title = title
            logInput.Message = message
            logInput.Severity = eventType
            logInput.Categories.Add(logInput.Severity.ToString)
            Microsoft.Practices.EnterpriseLibrary.Logging.Logger.Write(logInput)
        Catch ex As Exception
            'writeToLog(ex)

            'Throw ex
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub createFileLog()
        Dim fileLocation As String = Environment.CurrentDirectory & "/Reporting.Log"
        Dim fs As FileStream = Nothing
        If (Not File.Exists(fileLocation)) Then
            fs = File.Create(fileLocation)
        End If
    End Sub


    Public Shared Sub Log(ByVal ex As Exception)
        'Dim strMessage As String = String.Empty
        Dim strMessage As StringBuilder = New StringBuilder()

        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
            strMessage.Append("" + ex.Message + Environment.NewLine + ex.StackTrace + ", " + Environment.NewLine)
        End While


        Log(strMessage.ToString, "R-WEB Reporting", TraceEventType.Error)
    End Sub

    'Private Shared Sub writeToLog(ByVal ex As Exception)
    '    Dim fileLocation As String = Environment.CurrentDirectory
    '    Dim objWriter As New System.IO.StreamWriter(fileLocation)
    '    objWriter.Write("Date Error: " & Date.Now)
    '    objWriter.Write("-------------------------")
    '    objWriter.Write(ex.Message)
    '    objWriter.Write("-------------------------")
    '    objWriter.Close()
    'End Sub

    Public Shared Sub Log(ByVal Message As String, ByVal eventType As TraceEventType)
        Log(Message, "R-WEB Reporting", eventType)
    End Sub

    Public Shared Sub OpenLocationLogger()
        Dim process As Process = New Process
        process.StartInfo.UseShellExecute = True
        process.StartInfo.FileName = "C:\Documents and Settings\All Users\Application Data\RWEB\"
        process.Start()
    End Sub

    Public Shared Sub OpenLocationWellTemplate(ByVal path As String)
        Dim process As Process = New Process
        process.StartInfo.UseShellExecute = True
        process.StartInfo.FileName = path
        process.Start()
    End Sub
End Class
