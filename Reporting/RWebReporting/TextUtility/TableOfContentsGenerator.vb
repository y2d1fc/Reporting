Option Strict Off

Public Class TableOfContentsGenerator

    Private txControl As TXTextControl.TextControl
    Private iLevels As Integer
    Private initialPos As Integer

    Public MatchList As String() = New String(8) {}

    Public IndentValue As Integer = 400
    Public ShowPageNumbers As Boolean = True
    Public RightAlignPageNumbers As Boolean = True
    Public PageNumberPrefix As String = "Page "
    Public SeparatorString As String = vbTab
    Public Title As String = "Table of contents" & vbCr & vbLf
    Public TitleFormattingStyle As String = "Style1"
    Public EntriesFormattingStyle As String = "[Normal]"

    Public Property Levels() As Integer
        Get
            Return iLevels
        End Get
        Set(ByVal value As Integer)
            If value > 0 AndAlso value < 10 Then
                iLevels = value
            Else
                Throw New Exception("The value must be between 1 and 9")
            End If
        End Set
    End Property

    Public Sub New()

    End Sub

    Public Sub New(ByVal forControl As TXTextControl.TextControl)
        txControl = forControl
        Levels = 1
        initialPos = txControl.Selection.Start

        MatchList = New String() {"Heading 1", "Heading 2"}

        txControl.DocumentTargetMarkers = True


    End Sub



    Public Sub generate()

        txControl.Select(initialPos, 0)
        txControl.Selection.Text = ""

        markTOCParagraphs()

        txControl.Select(initialPos, 0)
        txControl.Selection.Text = ""


        txControl.DocumentTargets.Add(New TXTextControl.DocumentTarget("TOC_Start"))

        txControl.Selection.FormattingStyle = TitleFormattingStyle
        txControl.Selection.Text = Title + vbCr & vbLf




        'create TOC
        'Dim TitleFormattingStyle As String = "[Normal]"
        'Dim Title As String = "Table of contents\r\n"





        Dim EntriesFormattingStyle As String = "[Normal]"
        Dim RightAlignPageNumbers As Boolean = True
        Dim IndentValue As Integer = 400

        For Each curTarget As TXTextControl.DocumentTarget In txControl.DocumentTargets
            If Not curTarget.TargetName.StartsWith("target,") Then Continue For



            Dim linkName As String = curTarget.TargetName.Split(",").GetValue(3).ToString

            Dim newLink As TXTextControl.DocumentLink = New TXTextControl.DocumentLink(linkName, curTarget)

            txControl.DocumentLinks.Add(newLink)

            txControl.Selection.FormattingStyle = EntriesFormattingStyle
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Numbered
            txControl.Selection.ListFormat.Level = Convert.ToInt32(curTarget.TargetName.Split(",").GetValue(1).ToString())

            If RightAlignPageNumbers Then
                txControl.Selection.ParagraphFormat.TabPositions = New Integer() {1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0}
                txControl.Selection.ParagraphFormat.TabTypes = New TXTextControl.TabType() {TXTextControl.TabType.RightBorderTab}
            End If

            If Not txControl.Selection.ListFormat.Level = 1 Then
                txControl.Selection.ListFormat.LeftIndent = IndentValue * txControl.Selection.ListFormat.Level
            Else
                txControl.Selection.ListFormat.LeftIndent = 0
            End If

            txControl.Selection.Text = vbCr & vbLf

        Next

        txControl.Selection.ListFormat.Type = TXTextControl.ListType.None
        txControl.Selection.Text = vbCr & vbLf
        txControl.DocumentTargets.Add(New TXTextControl.DocumentTarget("TOC_End"))

        'get the page numbers
        Dim PageNumberPrefix As String = "Page "
        Dim SeparatorString As String = vbTab
        Dim ShowPageNumbers As Boolean = True

        For Each curLink As TXTextControl.DocumentLink In txControl.DocumentLinks
            If Not curLink.DocumentTarget.TargetName.StartsWith("target,") Then Continue For


            txControl.Selection.Start = curLink.DocumentTarget.Start - 1
            curLink.Text += SeparatorString + PageNumberPrefix + txControl.InputPosition.Page.ToString()

        Next

        txControl.Select(initialPos, 0)
    End Sub

    Private Sub markTOCParagraphs()
        'Mark all paragraphs that will be indexed
        For Each para As TXTextControl.Paragraph In txControl.Paragraphs

            Dim styleCount As Integer = 1

            For Each s As String In MatchList
                If para.FormattingStyle = s Then
                    If Not String.IsNullOrEmpty(para.Text.Trim) Then
                        Dim newTarget As TXTextControl.DocumentTarget = New TXTextControl.DocumentTarget("target," & styleCount.ToString & "," & s & "," & para.Text & "," & para.Start.ToString)
                        txControl.Select(para.Start, 0)
                        txControl.DocumentTargets.Add(newTarget)
                    End If



                End If

                styleCount += 1
            Next
        Next
    End Sub
End Class
