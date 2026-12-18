Option Strict Off

Imports System.Collections.Generic
Imports System.Collections
Imports System.Text
Imports System.Collections.Specialized
'Imports Microsoft.Office.Interop

''' <summary>
''' this class is for generating references tables such as:
''' 1. Tables of Contents
''' 2. Table of Figures
''' 3. Table of Appendices
''' 
''' .createTOC function will generate TOC only
''' .createTOF function is more flexible function that can be used for generating TOF and TOA 
''' based on parameter supplied (hashTag and addedStyle)
''' </summary>
''' <remarks></remarks>
Class TableOfContents
    Private strDocPath As String

    Private Const Microsoft_Office_Interop_Word_WdUnits_wdStory = 6
    Private Const Word_WdTabLeader_wdTabLeaderDots = 1
    Private Const Word_WdIndexType_wdIndexIndent = 0
    Private Const Word_WdTocFormat_wdTOCFormal = 5

    Public Sub New(ByVal docxFilePath As String)
        strDocPath = docxFilePath
    End Sub

    Private _getWord As Object
    Public Property GetWord As Object
        Get
            Return _getWord
        End Get
        Set(value As Object)
            _getWord = value
        End Set
    End Property

    ''YFC 20121019 
    'Private Function IsWordApplicationInstalled() As Boolean
    '    Try
    '        Dim obj As Object = CreateObject("Word.Application")
    '        obj = Nothing
    '        Return True
    '    Catch ex As Exception
    '        Return False
    '    End Try
    'End Function

    Private Function IsWordApplicationInstalled(ByRef strMessage As String) As Boolean
        Try
            Dim obj As Object = CreateObject("Word.Application")
            obj.Quit()
            obj = Nothing
            Return True
        Catch ex As Exception
            RWebReportingWindow.MessageLogger(ex)

            strMessage = ex.Message.ToString()
            Return False
        End Try
    End Function

    Public Function GenerateReferences(ByVal contents As Boolean, ByVal figures As Boolean, ByVal appendices As Boolean, ByRef messageError As String) As Boolean
        Try
            Return GenerateReferences(contents, figures, appendices, False, False, messageError)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)

        End Try

    End Function

    'Remark YFC 20121019 -- Remark
    'Public Function GenerateReferences(ByVal contents As Boolean, ByVal figures As Boolean, ByVal appendices As Boolean) As Boolean
    '    Return GenerateReferences(contents, figures, appendices, False, False)
    'End Function

    Public Function GenerateReferences(ByVal contents As Boolean, ByVal figures As Boolean, ByVal appendices As Boolean, ByVal tables As Boolean, ByVal enclosures As Boolean, ByRef messageError As String) As Boolean
        Dim isTOCCreated As Boolean = False
        Dim isTOFCreated As Boolean = False
        Dim isTOACreated As Boolean = False
        Dim isTOTCreated As Boolean = False
        Dim isTOECreated As Boolean = False

        Dim blnCreated As Boolean = False

        Try
            'MessageBox.Show("Generate Reference")

            'if no Microsoft Word application installed, skip this process
            If Not Me.IsWordApplicationInstalled(messageError) Then Return blnCreated

            'MessageBox.Show("Create Word Application")

            'ARS-20121017 change reference Word to object
            Dim objWordApp As Object = CreateObject("Word.Application") 'Word.Application = New Word.Application()
            Dim objDoc As Object '= CreateObject("Word.Document")

            'Dim a As Microsoft.Office.Interop.Word.Application = New Microsoft.Office.Interop.Word.Application
            'Dim b As Microsoft.Office.Interop.Word.Document = New Microsoft.Office.Interop.Word.Document

            'b.Saved = False
            'a.NormalTemplate.
            objWordApp.Documents.Open(strDocPath)
            objDoc = objWordApp.ActiveDocument


            ''objWordApp.Documents.Delete(strDocPath)

            'cleanupUnsedStyle(objWordApp, objDoc)

            'generate TOC
            If contents Then
                'MessageBox.Show("TOC")
                isTOCCreated = createTOC(objWordApp, objDoc, messageError)
                If messageError <> String.Empty Then Return blnCreated
            End If

            'generate TOF
            If figures Then
                'MessageBox.Show("TOF")
                isTOFCreated = createTOF(objWordApp, objDoc, "###TOF###", "Figures", messageError)
                If messageError <> String.Empty Then Return blnCreated
            End If

            'generate TOA
            If appendices Then
                'MessageBox.Show("TOA")
                isTOACreated = createTOF(objWordApp, objDoc, "###TOA###", "Appendix", messageError)
                If messageError <> String.Empty Then Return blnCreated
            End If

            'generate TOT
            If tables Then
                'MessageBox.Show("TOT")
                isTOTCreated = createTOF(objWordApp, objDoc, "###TOT###", "Table", messageError)
                If messageError <> String.Empty Then Return blnCreated
            End If

            'generate TOE
            If enclosures Then
                'MessageBox.Show("TOE")
                isTOECreated = createTOF(objWordApp, objDoc, "###TOE###", "Enclosure", messageError)
                If messageError <> String.Empty Then Return blnCreated
            End If

            '---unremark this line if we want to autosave the doc
            If contents Or figures Or appendices Or tables Or enclosures Then
                'jika reporting dipanggil atau load dari rweb5, maka dokumen default jangan disaved
                If My.Settings.CategoryTemplate = "RWEB5" Then
                    objDoc.Saved = False
                Else
                    objDoc.Save()
                End If
            End If

            '---use these lines to clean up word objects if we don't want to show the newly saved document automatically
            ''objWordApp.ActiveDocument.Close()
            ''objDoc = Nothing
            ''objWordApp.Quit()
            ''objWordApp = Nothing
            '---


            'MessageBox.Show("Generate Reference Path: " & My.Settings.PathFileReport.ToString())

            If My.Settings.PathFileReport = String.Empty Then
                '---or this line if we want to show the new document
                objWordApp.Visible = True
                'jika reporting dipanggil atau load dari rweb5, maka dokumen default jangan disaved
                If My.Settings.CategoryTemplate <> "RWEB5" Then
                    objWordApp.NormalTemplate.Saved = True
                End If
                'YFC 20121116
                'objWordApp.Activewindow = True
                objWordApp.Activate()
                _getWord = objWordApp
            Else
                objWordApp.Visible = False
                objWordApp.NormalTemplate.Saved = True
                objWordApp.Documents.Close()
                objWordApp.Quit()
            End If

            'MessageBox.Show("SUCCESS")

            ''---or this line if we want to show the new document
            'objWordApp.Visible = True

            ''YFC 20121116
            'objWordApp.Activate()

            objDoc = Nothing
            objWordApp = Nothing
            'MessageBox.Show("SUCCESS")

        Catch ex As Exception
            'RWebReportingWindow.MessageLogger(ex)

            'MessageBox.Show("Masuk Error Generate Reference : " & ex.Message)

            RWebReportingWindow.MessageLogger(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)

            'messageError = ex.Message.ToString()

            'Return False
        End Try


    End Function

    'Remark YFC 20121019 -- Remark
    'Public Function GenerateReferences(ByVal contents As Boolean, ByVal figures As Boolean, ByVal appendices As Boolean, ByVal tables As Boolean, ByVal enclosures As Boolean) As Boolean
    '    Dim isTOCCreated As Boolean = False
    '    Dim isTOFCreated As Boolean = False
    '    Dim isTOACreated As Boolean = False
    '    Dim isTOTCreated As Boolean = False
    '    Dim isTOECreated As Boolean = False

    '    Dim blnCreated As Boolean = False

    '    'if no Microsoft Word application installed, skip this process
    '    If Not Me.IsWordApplicationInstalled() Then Return blnCreated

    '    'ARS-20121017 change reference Word to object
    '    Dim objWordApp As Object = CreateObject("Word.Application") 'Word.Application = New Word.Application()
    '    Dim objDoc As Object = CreateObject("Word.Document")

    '    objWordApp.Documents.Open(strDocPath)
    '    objDoc = objWordApp.ActiveDocument

    '    'cleanupUnsedStyle(objWordApp, objDoc)

    '    'generate TOC
    '    If contents Then
    '        isTOCCreated = createTOC(objWordApp, objDoc)
    '    End If

    '    'generate TOF
    '    If figures Then
    '        isTOFCreated = createTOF(objWordApp, objDoc, "###TOF###", "Figures")
    '    End If

    '    'generate TOA
    '    If appendices Then
    '        isTOACreated = createTOF(objWordApp, objDoc, "###TOA###", "Appendix")
    '    End If

    '    'generate TOT
    '    If tables Then
    '        isTOTCreated = createTOF(objWordApp, objDoc, "###TOT###", "Table")
    '    End If

    '    'generate TOE
    '    If enclosures Then
    '        isTOECreated = createTOF(objWordApp, objDoc, "###TOE###", "Enclosure")
    '    End If

    '    '---unremark this line if we want to autosave the doc
    '    If contents Or figures Or appendices Or tables Or enclosures Then
    '        objDoc.Save()
    '    End If

    '    '---use these lines to clean up word objects if we don't want to show the newly saved document automatically
    '    ''objWordApp.ActiveDocument.Close()
    '    ''objDoc = Nothing
    '    ''objWordApp.Quit()
    '    ''objWordApp = Nothing
    '    '---

    '    '---or this line if we want to show the new document
    '    objWordApp.Visible = True
    'End Function

    'Remark YFC 20121019 -- Remark
    'Public Function GenerateReferences() As Boolean
    '    Return GenerateReferences(True, True, True, True, True)
    'End Function

    Public Function GenerateReferences(ByRef messageError As String) As Boolean
        Try
            Return GenerateReferences(True, True, True, True, True, messageError)
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)

            'MessageBox.Show("Masuk error Generate TOC")

            RWebReportingWindow.MessageLogger(ex)

        End Try

    End Function



    ''' <summary>
    ''' Tables of Figures
    ''' </summary>
    ''' <param name="objWordApp">word application</param>
    ''' <param name="objDoc">word document</param>
    ''' <param name="hashTag">triple hashtag to be replaced by TOF</param>
    ''' <param name="addedStyle">style that will be used for generate TOF</param>
    ''' <returns>will return TRUE when TOF has been created</returns>
    ''' <remarks>
    ''' for example
    ''' TOF: hashTag=###TOF###, addedStyle=Figures
    ''' TOA: hashtag=###TOA###, addedStyle=Appendix
    ''' 'ARS-20121017 change reference Word to object
    ''' </remarks>
    Private Function createTOF(ByRef objWordApp As Object, ByRef objDoc As Object, _
                               ByVal hashTag As String, ByVal addedStyle As String, ByRef messageError As String) As Boolean

        Try
            Dim blnCreated As Boolean = False

            'set position to the top of document
            objWordApp.Selection.HomeKey(Unit:=Microsoft_Office_Interop_Word_WdUnits_wdStory)
            objDoc.Range(Start:=0, End:=0)

            ''find the first ###TOF### tag
            Dim isTOFTagFound As Boolean = _
            objWordApp.Selection.Find.Execute(FindText:=hashTag, ReplaceWith:="")

            If isTOFTagFound Then
                Dim rngWord As Object '= CreateObject("Word.Range")  '20121017

                rngWord = objWordApp.Selection.Range

                Dim intNewIndex As Integer = objDoc.TablesOfFigures.Count + 1

                objDoc.TablesOfFigures.Add( _
                    Range:=rngWord, _
                    AddedStyles:=addedStyle
                    )

                objDoc.TablesOfFigures(intNewIndex).TabLeader = Word_WdTabLeader_wdTabLeaderDots
                objDoc.TablesOfFigures.Format = Word_WdIndexType_wdIndexIndent

                rngWord = Nothing

                blnCreated = True


            End If

            Return blnCreated
        Catch ex As Exception
            messageError = ex.Message.ToString()

            Return False
        End Try

    End Function

    ''' <summary>
    ''' Tables of Contents
    ''' </summary>
    ''' <param name="objWordApp"></param>
    ''' <param name="objDoc"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' ARS-20121017 change reference from Word to Object
    ''' </remarks>
    Private Function createTOC(ByRef objWordApp As Object, ByRef objDoc As Object, ByRef messageError As String) As Boolean

        'http://support.microsoft.com/kb/316383
        'http://www.java2s.com/Tutorial/VB/0440__Windows/EditWorddocument.htm

        'development notes:
        'docx yang sudah dibuatkan TOC nya, saat view pertama, paragraph styles nya sesuai dengan template
        'tetapi jika ditutup dan dibuka kembali maka spacingnya berubah semua
        'padahal jika ditest menggunakan aplikasi mandiri baik dgn vb6 dan vb.net 
        'memodifikasi suatu file docx dengan menambahkan TOC tidak mengubah paragraph styles.
        'tetapi jika docx disaveas menjadi doc, paragraph styles normal
        '!!! Harus dilakukan cek lagi mengenai penyebab masalah ini
        '!!! Suspect: Styles yang terlalu banyak dan kemungkinan bernama sama
        'jika disisakan hanya Header 1, Header 2, Header 3, Figures dan [Normal], 
        'Premier template dapat digenerate TOC nya dgn normal

        Try
            Dim blnCreated As Boolean = False

            ''if no Microsoft Word application installed, skip this process
            'If Not Me.IsWordApplicationInstalled() Then Return blnCreated

            'Dim objWordApp As Word.Application = New Word.Application()
            'Dim objDoc As Word.Document

            'objWordApp.Documents.Open(strDocPath)
            'objDoc = objWordApp.ActiveDocument

            objWordApp.Selection.HomeKey(Unit:=Microsoft_Office_Interop_Word_WdUnits_wdStory)
            objDoc.Range(Start:=0, End:=0)

            ''find the first ###TOC### tag
            Dim isTOCTagFound As Boolean = _
            objWordApp.Selection.Find.Execute(FindText:="###TOC###", ReplaceWith:="")

            If isTOCTagFound Then
                Dim rngWord As Object '= CreateObject("Word.Range")  'ARS-20121017
                rngWord = objWordApp.Selection.Range

                objDoc.TablesOfContents.Add( _
                    Range:=rngWord, _
                    UseHeadingStyles:=True, _
                    LowerHeadingLevel:=3, _
                    UpperHeadingLevel:=1, _
                    RightAlignPageNumbers:=True, _
                    IncludePageNumbers:=True, _
                    AddedStyles:="", _
                    UseHyperlinks:=False, _
                    HidePageNumbersInWeb:=True, _
                    UseOutlineLevels:=True)

                objDoc.TablesOfContents(1).TabLeader = Word_WdTabLeader_wdTabLeaderDots
                objDoc.TablesOfContents.Format = Word_WdTocFormat_wdTOCFormal

                rngWord = Nothing

                'Save and close the document.
                'objWordApp.Documents.Item(1).Save()


                'objDoc.Save()

                blnCreated = True


            End If

            'objWordApp.Documents.Close(Microsoft.Office.Interop.Word.WdSaveOptions.wdDoNotSaveChanges)
            ''objWordApp.ActiveDocument.Close()
            ''objDoc = Nothing

            ''objWordApp.Quit()
            ''objWordApp = Nothing

            'objWordApp.Visible = True
            Return blnCreated
        Catch ex As Exception
            messageError = ex.Message.ToString()

            Return False
        End Try


    End Function


    '' ''' <summary>
    '' ''' Tables of Appendices
    '' ''' </summary>
    '' ''' <returns></returns>
    '' ''' <remarks></remarks>
    ''Private Function createTOA(ByVal objWordApp As Word.Application, ByVal objDoc As Word.Document) As Boolean
    ''    Dim blnCreated As Boolean = False

    ''    'set position to the top of document
    ''    'objWordApp.Selection.HomeKey(Unit:=Microsoft.Office.Interop.Word.WdUnits.wdStory)
    ''    objDoc.Range(Start:=0, End:=0)

    ''    ''find the first ###TOF### tag
    ''    Dim isTOATagFound As Boolean = _
    ''    objWordApp.Selection.Find.Execute(FindText:="###TOA###", ReplaceWith:="")

    ''    If isTOATagFound Then
    ''        Dim rngWord As Word.Range
    ''        rngWord = objWordApp.Selection.Range

    ''        objDoc.TablesOfFigures.Add(
    ''            Range:=rngWord, _
    ''            IncludePageNumbers:=True, _
    ''            AddedStyles:="Appendix")

    ''        rngWord = Nothing

    ''        blnCreated = True


    ''    End If

    ''    Return blnCreated
    ''End Function

    ''Private Sub cleanupUnsedStyle(ByVal objWordApp As Word.Application, ByVal objDoc As Word.Document)
    ''    Dim existingStyles As Word.Styles = objDoc.Styles
    ''    Dim existingParagraphs As Word.Paragraphs = objDoc.Paragraphs

    ''    Dim isUnusedStyle As Boolean

    ''    For Each _style As Word.Style In existingStyles
    ''        isUnusedStyle = True

    ''        For Each _par As Word.Paragraph In existingParagraphs
    ''            Dim _parStyle As Word.Style = _par.Style
    ''            If _parStyle.NameLocal = _style.NameLocal Then
    ''                isUnusedStyle = False
    ''                Exit For
    ''            End If
    ''        Next

    ''        If isUnusedStyle Then
    ''            Dim docStyle As Word.Style = objDoc.Styles.Item(_style)
    ''            If docStyle IsNot Nothing Then
    ''                Try
    ''                    objDoc.Styles.Item(_style).Delete()
    ''                Catch ex As Exception

    ''                End Try

    ''            End If
    ''        End If
    ''    Next
    ''End Sub

End Class
