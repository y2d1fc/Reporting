Option Strict On

Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Wordprocessing
Imports System.Runtime.CompilerServices
Imports System.Text.RegularExpressions

Imports <xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">

Public Module WordProcessingMLPostProcessor
    'Public Sub ProcessFileTest(ByVal newFile As String, ByVal templateState As State.TemplateFileState)
    '    Using document = WordprocessingDocument.Create(newFile, WordprocessingDocumentType.Template) ' .Open(newFile, True)
    '        'Dim parts = New List(Of OpenXmlPart) From {document.MainDocumentPart}
    '        'parts.AddRange(document.MainDocumentPart.HeaderParts.Cast(Of OpenXmlPart))
    '        'parts.AddRange(document.MainDocumentPart.FooterParts.Cast(Of OpenXmlPart))
    '        'For Each part In parts
    '        '    WordProcessingMLPostProcessor.SetSectionPageNumberStarts(part.RootElement, templateState.MainDocumentState.Sections)
    '        '    WordProcessingMLPostProcessor.FlattenMergeFields(part.RootElement)
    '        'Next part
    '        document.Close()
    '    End Using
    'End Sub


    Public Sub ProcessFile(ByVal newFile As String, ByVal templateState As State.TemplateFileState)
        If System.Diagnostics.Debugger.IsAttached Then
            Try
                My.Computer.FileSystem.CopyFile(newFile, newFile & ".Before.zip", True)
            Catch
            End Try
        End If
        Using document = WordprocessingDocument.Open(newFile, True)
            Dim parts = New List(Of OpenXmlPart) From {document.MainDocumentPart}
            parts.AddRange(document.MainDocumentPart.HeaderParts.Cast(Of OpenXmlPart))
            parts.AddRange(document.MainDocumentPart.FooterParts.Cast(Of OpenXmlPart))
            For Each part In parts
                WordProcessingMLPostProcessor.SetSectionPageNumberStarts(part.RootElement, templateState.MainDocumentState.Sections)
                WordProcessingMLPostProcessor.FlattenMergeFields(part.RootElement)
            Next part
            document.Close()
            'document.Dispose()
        End Using
        If System.Diagnostics.Debugger.IsAttached Then
            Try
                My.Computer.FileSystem.CopyFile(newFile, newFile & ".After.zip", True)
            Catch
            End Try
        End If

    End Sub

    Private Function FindWordFields(ByVal root As OpenXmlElement) As IEnumerable(Of WordField)
        ' Use a finite state machine to step through the child elements and find groups of five consecutive runs that make up a field
        ' Note: this will only work on non-nested fields, but I think the reporter only creates those (for now)

        Dim currentState As WordFieldReaderStateEnum
        Dim progress As List(Of Run) = Nothing
        Dim results = New List(Of WordField)

        For Each run In root.Descendants(Of Run)()
            'Dim run = TryCast(element, Run)

            'If run IsNot Nothing Then
            Select Case currentState
                Case WordFieldReaderStateEnum.None
                    progress = New List(Of Run)

                    If run.ChildElements.OfType(Of FieldChar).Any(Function(fc) fc.FieldCharType.Value = FieldCharValues.Begin) Then
                        progress.Add(run)
                        currentState = WordFieldReaderStateEnum.AfterBegin
                    Else
                        currentState = WordFieldReaderStateEnum.None
                    End If
                Case WordFieldReaderStateEnum.AfterBegin
                    If run.ChildElements.OfType(Of FieldCode).Any() Then
                        progress.Add(run)
                        currentState = WordFieldReaderStateEnum.AfterCode
                    ElseIf run.ChildElements.OfType(Of FieldChar).Any(Function(fc) fc.FieldCharType.Value = FieldCharValues.Begin) Then
                        progress = New List(Of Run)
                        progress.Add(run)
                        currentState = WordFieldReaderStateEnum.AfterBegin
                    Else
                        currentState = WordFieldReaderStateEnum.None
                    End If
                Case WordFieldReaderStateEnum.AfterCode
                    If run.ChildElements.OfType(Of FieldChar).Any(Function(fc) fc.FieldCharType.Value = FieldCharValues.Separate) Then
                        progress.Add(run)
                        currentState = WordFieldReaderStateEnum.AfterSeparator
                    ElseIf run.ChildElements.OfType(Of FieldChar).Any(Function(fc) fc.FieldCharType.Value = FieldCharValues.Begin) Then
                        progress = New List(Of Run)
                        progress.Add(run)
                        currentState = WordFieldReaderStateEnum.AfterBegin
                    Else
                        currentState = WordFieldReaderStateEnum.None
                    End If
                Case WordFieldReaderStateEnum.AfterSeparator
                    If run.ChildElements.OfType(Of Text).Any() Then
                        ' Keep going
                    ElseIf run.ChildElements.OfType(Of FieldChar).Any(Function(fc) fc.FieldCharType.Value = FieldCharValues.End) Then
                        progress.Add(run)
                        results.Add(New WordField(progress))
                        currentState = WordFieldReaderStateEnum.None
                    ElseIf run.ChildElements.OfType(Of FieldChar).Any(Function(fc) fc.FieldCharType.Value = FieldCharValues.Begin) Then
                        progress = New List(Of Run)
                        progress.Add(run)
                        currentState = WordFieldReaderStateEnum.AfterBegin
                    Else
                        currentState = WordFieldReaderStateEnum.None
                    End If
            End Select
        Next
        Return results
    End Function

    Private Sub FlattenMergeFields(ByVal root As OpenXmlElement)
        'Standard merge fields with 5 runs including formating and replacement data
        For Each field In From f In WordProcessingMLPostProcessor.FindWordFields(root)
                          Where f.Code.ChildElements.OfType(Of FieldCode).Any(Function(fc) fc.Text.Contains("MERGEFIELD"))

            field.Flatten()
        Next
    End Sub

    <Extension()>
    Private Function GroupBySection(ByVal root As OpenXmlElement) As IEnumerable(Of OpenXmlSection)
        Dim sections = New List(Of OpenXmlSection)
        Dim contents = New List(Of OpenXmlElement)
        For Each child In root.ChildElements
            contents.Add(child)
            Dim sectionProperties = If(TryCast(child, SectionProperties), child.Descendants.OfType(Of SectionProperties).SingleOrDefault)
            If sectionProperties IsNot Nothing Then
                sections.Add(New OpenXmlSection(sectionProperties, contents))
                contents = New List(Of OpenXmlElement)
            End If
        Next
        Return sections
    End Function

    Private Sub SetSectionPageNumberStarts(ByVal root As OpenXmlElement, ByVal sections As IDictionary(Of Integer, State.SectionState))
        Dim index As Integer
        For Each group In From body In root.ChildElements.OfType(Of Body)()
                          From g In body.GroupBySection()
                          Select g

            Dim section As State.SectionState = Nothing
            If sections.TryGetValue(index + 1, section) AndAlso section IsNot Nothing Then
                If section.StartPageNumber.HasValue Then
                    group.SetPageNumberType(section.StartPageNumber.Value)
                Else
                    group.ClearPageNumberType()
                End If
            End If

            index += 1
        Next
    End Sub

    Private Class OpenXmlSection
        Public Sub New(ByVal sectionProperties As SectionProperties, ByVal contents As IEnumerable(Of OpenXmlElement))
            Me.SectionProperties = sectionProperties
            Me.Contents = contents
        End Sub

        Public Property SectionProperties As SectionProperties
        Public Property Contents As IEnumerable(Of OpenXmlElement)

        Public Sub SetPageNumberType(ByVal startFrom As Integer)
            Dim pageNumberTypes = Me.SectionProperties.ChildElements.OfType(Of PageNumberType)()
            If Not pageNumberTypes.Any Then Me.SectionProperties.AppendChild(New PageNumberType)
            Dim pageNumberType = pageNumberTypes.SingleOrDefault
            pageNumberType.Start = startFrom
        End Sub

        Public Sub ClearPageNumberType()
            Dim pageNumberTypes = Me.SectionProperties.ChildElements.OfType(Of PageNumberType)().ToList()
            For Each pageNumberType In pageNumberTypes
                pageNumberType.Remove()
            Next
        End Sub
    End Class

    Private Class WordField
        Public Sub New(ByVal runs As IEnumerable(Of Run))
            Debug.Assert(runs.Count = 4)
            Me.Begin = runs(0)
            Me.Code = runs(1)
            Me.Separator = runs(2)
            Me.End = runs(3)
        End Sub

        Public Property Begin As Run
        Public Property Code As Run
        Public Property Separator As Run
        Public Property [End] As Run

        Public Sub Flatten()
            Me.Begin.Remove()
            Me.Code.Remove()
            Me.Separator.Remove()
            Me.End.Remove()
        End Sub
    End Class

    Private Enum WordFieldReaderStateEnum
        None
        AfterBegin
        AfterCode
        AfterSeparator
    End Enum
End Module

