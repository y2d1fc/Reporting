Option Strict Off

Imports System
Imports System.Collections.Specialized
Imports System.IO
Imports System.Windows.Forms
Imports RWebReporting.My
Imports RWebReporting.State
Imports TXTextControl
Imports RWebReporting.ViewModels.TemplateSelection

Namespace TextUtility


    Public Class FileHandler

#Region " Constructor "
        Public Sub New(ByVal mainForm As ucBaseEditor, ByVal textControl As TXTextControl.TextControl)
            m_editor = mainForm
            m_TextControl = textControl
            m_PDFEmbeddableFontsOnly = m_TextControl.FontSettings.EmbeddableFontsOnly
        End Sub
#End Region

#Region "  Class variables  "
        Const DefaultExportTypes As TXTextControl.StreamType = TXTextControl.StreamType.AdobePDF Or TXTextControl.StreamType.AdobePDFA Or TXTextControl.StreamType.CascadingStylesheet
        Public Const DefaultSaveTypes As TXTextControl.StreamType = TXTextControl.StreamType.All And Not DefaultExportTypes And Not TXTextControl.StreamType.XMLFormat
        Const DefaultInsertTypes As TXTextControl.StreamType = TXTextControl.StreamType.All And Not DefaultExportTypes And Not TXTextControl.StreamType.XMLFormat
        Const DefaultLoadTypes As TXTextControl.StreamType = TXTextControl.StreamType.All And Not TXTextControl.StreamType.XMLFormat And Not TXTextControl.StreamType.CascadingStylesheet

        Private m_DocumentFileName As String = ""
        Private m_DocumentStreamType As TXTextControl.StreamType
        Private m_TextControl As TXTextControl.TextControl
        Private m_DocumentWellID As String
        Private m_OldFileName As String 'YFC 20130314
        Private m_DocumentTitleCetak As String 'YFC 20130314

        Private m_editor As ucBaseEditor
        Private m_ClientMenu As ToolStripMenuItem
        Private FileList As StringCollection
        Private maxFiles As Integer

        Private m_DocumentDirty As Boolean
        Private m_CanUndo As Boolean

        ' CSS related options
        Private m_CSSFileName As String = ""
        Private m_CSSSaveMode As TXTextControl.CssSaveMode

        ' PDF related options
        Private m_PDFMasterPassword As String = ""
        Private m_PDFUserPassword As String = ""
        Private m_PDFDocumentAccessPermissions As TXTextControl.DocumentAccessPermissions = TXTextControl.DocumentAccessPermissions.AllowAll
        Private m_PDFImportSettings As TXTextControl.PDFImportSettings = TXTextControl.PDFImportSettings.GenerateTextFrames
        Private m_PDFEmbeddableFontsOnly As Boolean

        Public Const ReportingSettingFileName As String = "Reporting.config" 'Add YFC 20221217 =Add Reporting Config=
        Public Const RWeb6SettingFolderName As String = "RWeb6" 'Add YFC 20221217 =Add Reporting Config=
#End Region

#Region " Class properties  "

        Public WriteOnly Property mainForm() As ucBaseEditor
            Set(ByVal value As ucBaseEditor)
                m_editor = value
            End Set
        End Property

        Public WriteOnly Property TextControl() As TXTextControl.TextControl
            Set(ByVal value As TXTextControl.TextControl)
                m_TextControl = value
            End Set
        End Property

        Public Property DocumentFileName() As String
            Get
                Return m_DocumentFileName
            End Get
            Set(ByVal value As String)
                m_DocumentFileName = value
            End Set
        End Property

        'YFC 20130314
        Public Property OldFileName() As String
            Get
                Return m_OldFileName
            End Get
            Set(ByVal value As String)
                m_OldFileName = value
            End Set
        End Property

        Public ReadOnly Property DocumentTitle() As String
            Get
                If m_DocumentFileName <> "" Then
                    Return m_DocumentFileName
                Else
                    Return "[untitled.rwx]"
                End If
            End Get
        End Property

        Public ReadOnly Property DocumentShortTitle() As String
            Get
                If m_DocumentFileName <> "" Then
                    Return m_DocumentFileName.Split("\").Last
                Else
                    Return "[untitled.rwx]"
                End If
            End Get
        End Property

        'YFC 20130314
        Public Property DocumentTitleCetak() As String
            Get
                Return m_DocumentTitleCetak
            End Get
            Set(ByVal value As String)
                m_DocumentTitleCetak = value
            End Set
        End Property

        Public Property DocumentWellID() As String
            Get
                Return m_DocumentWellID
            End Get
            Set(ByVal value As String)
                m_DocumentWellID = value
            End Set
        End Property

        Public WriteOnly Property RecentFilesMenuItem() As ToolStripMenuItem
            Set(ByVal value As ToolStripMenuItem)
                m_ClientMenu = value
            End Set
        End Property

        Public Property DocumentDirty() As Boolean
            Get
                Return m_DocumentDirty
            End Get
            Set(ByVal value As Boolean)
                m_DocumentDirty = value
            End Set
        End Property

        Public Property CSSFileName() As String
            Get
                Return m_CSSFileName
            End Get
            Set(ByVal value As String)
                m_CSSFileName = value
            End Set
        End Property

        Public Property CSSSaveMode() As TXTextControl.CssSaveMode
            Get
                Return m_CSSSaveMode
            End Get
            Set(ByVal value As TXTextControl.CssSaveMode)
                m_CSSSaveMode = value
            End Set
        End Property

        Public Property PDFMasterPassword() As String
            Get
                Return m_PDFMasterPassword
            End Get
            Set(ByVal value As String)
                m_PDFMasterPassword = value
            End Set
        End Property
        Public Property PDFUserPassword() As String
            Get
                Return m_PDFUserPassword
            End Get
            Set(ByVal value As String)
                m_PDFUserPassword = value
            End Set
        End Property
        Public Property PDFDocumentAccessPermissions() As TXTextControl.DocumentAccessPermissions
            Get
                Return m_PDFDocumentAccessPermissions
            End Get
            Set(ByVal value As TXTextControl.DocumentAccessPermissions)
                m_PDFDocumentAccessPermissions = value
            End Set
        End Property

        Public Property PDFImportSettings() As TXTextControl.PDFImportSettings
            Get
                Return m_PDFImportSettings
            End Get
            Set(ByVal value As TXTextControl.PDFImportSettings)
                m_PDFImportSettings = value
            End Set
        End Property

        Public Property PDFEmbeddableFontsOnly() As Boolean
            Get
                Return m_PDFEmbeddableFontsOnly
            End Get
            Set(ByVal value As Boolean)
                m_PDFEmbeddableFontsOnly = value
                m_TextControl.FontSettings.EmbeddableFontsOnly = m_PDFEmbeddableFontsOnly
            End Set
        End Property

        Public WriteOnly Property CanUndo() As Boolean
            Set(ByVal value As Boolean)
                m_CanUndo = value
            End Set
        End Property
#End Region

#Region " File methods and functions "
        Public Sub setDocumentDirty(ByVal isDirty As Boolean, ByVal canUndo As Boolean)

            If canUndo = False Then
                m_DocumentDirty = False

                If m_editor.Text.EndsWith("*") Then
                    m_editor.Text = m_editor.Text.Remove(m_editor.Text.Length - 1, 1)
                End If
            Else
                If isDirty = True Then
                    m_DocumentDirty = True
                    If Not m_editor.Text.EndsWith("*") Then
                        m_editor.Text = m_editor.Text + "*"
                    End If
                Else
                    m_DocumentDirty = False
                End If
            End If

        End Sub

        'YFC 20130612
        Public Sub FileStreamOpenForReportVersion()
            openFromPackageForReportVersion(DocumentFileName)
        End Sub

        ''YFC 20150313
        'Public Sub FileStreamOpen(ByVal templateState As TemplateFileState)
        '    If DocumentFileName.EndsWith(".rwx") Then
        '        FileStreamOpenPackage(templateState)
        '        Exit Sub
        '    End If

        'End Sub

        'Private Sub FileStreamOpenPackage(ByVal templateState As TemplateFileState)
        '    openFromPackage(DocumentFileName)

        '    Dim LoadSettings As New TXTextControl.LoadSettings()
        '    LoadSettings.ApplicationFieldFormat = TXTextControl.ApplicationFieldFormat.MSWord
        '    LoadSettings.PDFImportSettings = m_PDFImportSettings

        '    m_DocumentFileName = ""
        '    If Not m_editor.DocumentWellDefinition Is Nothing Then
        '        m_DocumentWellID = templateState.MainDocumentState.WellId
        '    End If

        '    m_DocumentDirty = False
        '    m_CSSFileName = LoadSettings.CssFileName
        '    m_CSSSaveMode = TXTextControl.CssSaveMode.None
        'End Sub

        Public Sub FileStreamOpen()
            If DocumentFileName.EndsWith(".rwx") Or DocumentFileName.EndsWith(".RWX") Then
                FileStreamOpenPackage()
                Exit Sub
            End If


            Dim fi As New FileInfo(DocumentFileName)
            Dim fs As FileStream = fi.OpenRead



            Dim LoadSettings As New TXTextControl.LoadSettings()
            LoadSettings.ApplicationFieldFormat = TXTextControl.ApplicationFieldFormat.MSWord
            LoadSettings.PDFImportSettings = m_PDFImportSettings





            If DocumentFileName.ToLower().EndsWith(".rtf") Then
                m_TextControl.Load(fs, TXTextControl.StreamType.RichTextFormat, LoadSettings)
                m_DocumentStreamType = TXTextControl.StreamType.RichTextFormat
            ElseIf DocumentFileName.ToLower().EndsWith(".doc") Then
                m_TextControl.Load(fs, TXTextControl.StreamType.MSWord, LoadSettings)
                m_DocumentStreamType = TXTextControl.StreamType.MSWord
            ElseIf DocumentFileName.ToLower().EndsWith(".docx") Then
                m_TextControl.Load(fs, TXTextControl.StreamType.WordprocessingML, LoadSettings)
                m_DocumentStreamType = TXTextControl.StreamType.WordprocessingML
            ElseIf DocumentFileName.ToLower().EndsWith(".txt") Then
                m_TextControl.Load(fs, TXTextControl.StreamType.PlainText, LoadSettings)
                m_DocumentStreamType = TXTextControl.StreamType.PlainText
            ElseIf DocumentFileName.ToLower().EndsWith(".htm") OrElse m_DocumentFileName.EndsWith(".html") Then
                m_TextControl.Load(fs, TXTextControl.StreamType.HTMLFormat, LoadSettings)
                m_DocumentStreamType = TXTextControl.StreamType.HTMLFormat
            ElseIf DocumentFileName.ToLower().EndsWith(".pdf") Then
                m_TextControl.Load(fs, TXTextControl.StreamType.AdobePDF, LoadSettings)
                m_DocumentStreamType = TXTextControl.StreamType.AdobePDF
            End If


            m_DocumentFileName = ""
            If Not m_editor.DocumentWellDefinition Is Nothing Then
                m_DocumentWellID = m_editor.DocumentWellDefinition.WellId
            End If



            m_DocumentDirty = False
            m_CSSFileName = LoadSettings.CssFileName
            m_CSSSaveMode = TXTextControl.CssSaveMode.None
            AddRecentFile(m_DocumentFileName)
        End Sub

        Private Sub FileStreamOpenPackage()
            openFromPackage(DocumentFileName)

            Dim LoadSettings As New TXTextControl.LoadSettings()
            LoadSettings.ApplicationFieldFormat = TXTextControl.ApplicationFieldFormat.MSWord
            LoadSettings.PDFImportSettings = m_PDFImportSettings

            m_DocumentFileName = ""
            If Not m_editor.DocumentWellDefinition Is Nothing Then
                m_DocumentWellID = m_editor.DocumentWellDefinition.WellId
            End If

            m_DocumentDirty = False
            m_CSSFileName = LoadSettings.CssFileName
            m_CSSSaveMode = TXTextControl.CssSaveMode.None
        End Sub


        Public Sub FilePackageOpen()
            Dim LoadSettings As New TXTextControl.LoadSettings()
            LoadSettings.ApplicationFieldFormat = TXTextControl.ApplicationFieldFormat.MSWord
            LoadSettings.PDFImportSettings = m_PDFImportSettings

            If Not m_DocumentFileName Is Nothing And m_DocumentFileName <> "" Then
                Using txp = TXPackage.Open(m_DocumentFileName)
                    Dim imgLength As Integer
                    imgLength = txp.TXFileStream.Length
                    If imgLength > 0 Then
                        Dim imgBytes(imgLength) As Byte
                        txp.TXFileStream.Read(imgBytes, 0, imgLength)
                        m_TextControl.Load(imgBytes, TXTextControl.BinaryStreamType.InternalFormat, LoadSettings)

                        Dim xmlLength As Integer
                        xmlLength = txp.ObjFileStream.Length
                        Dim xmlBytes(xmlLength) As Byte
                        txp.ObjFileStream.Read(xmlBytes, 0, xmlLength)
                        Dim uc = Text.Encoding.UTF8
                        Dim xmlString As String = uc.GetString(xmlBytes)

                        m_editor.TemplateState = State.StateHelper.DeSerialize(xmlString.Substring(0, xmlString.LastIndexOf(">") + 1), GetType(State.TemplateFileState))
                        m_editor.TemplateState.MainDocumentState.PopulateSections(m_TextControl)
                    Else
                        Throw New BlankTemplateException()
                    End If
                End Using
            End If


            m_DocumentWellID = Me.m_editor.TemplateState.MainDocumentState.WellId
            m_DocumentFileName = m_DocumentFileName
            m_DocumentStreamType = LoadSettings.LoadedStreamType
            m_DocumentDirty = False
            m_CSSFileName = LoadSettings.CssFileName
            m_CSSSaveMode = TXTextControl.CssSaveMode.None
        End Sub



        Public Sub FileOpen()
            Dim LoadSettings As New TXTextControl.LoadSettings()
            LoadSettings.ApplicationFieldFormat = TXTextControl.ApplicationFieldFormat.MSWord
            LoadSettings.PDFImportSettings = m_PDFImportSettings

            If m_DocumentFileName.ToLower().EndsWith(".tx") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.InternalFormat, LoadSettings)

            ElseIf m_DocumentFileName.ToLower().EndsWith(".rtf") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.RichTextFormat, LoadSettings)
            ElseIf m_DocumentFileName.ToLower().EndsWith(".doc") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.MSWord, LoadSettings)
            ElseIf m_DocumentFileName.ToLower().EndsWith(".docx") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.WordprocessingML, LoadSettings)

            ElseIf m_DocumentFileName.ToLower().EndsWith(".txt") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.PlainText, LoadSettings)
            ElseIf m_DocumentFileName.ToLower().EndsWith(".htm") OrElse m_DocumentFileName.EndsWith(".html") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.HTMLFormat, LoadSettings)
            ElseIf m_DocumentFileName.ToLower().EndsWith(".pdf") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.AdobePDF, LoadSettings)
            ElseIf m_DocumentFileName.ToLower().EndsWith(".rwx") Then
                m_TextControl.Load(m_DocumentFileName, TXTextControl.StreamType.All, LoadSettings)
            End If


            If LoadSettings.LoadedFile <> "" Then
                If m_DocumentFileName.ToLower().EndsWith(".tx") Then
                    Me.m_editor.TemplateState = StateHelper.DeSerialize(LoadSettings.DocumentTitle, GetType(State.DocumentState))
                    m_DocumentWellID = Me.m_editor.TemplateState.MainDocumentState.WellId
                Else
                    Me.m_editor.TemplateState = New TemplateFileState
                    Me.m_editor.TemplateState.MainDocumentState = New DocumentState
                    Me.m_editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.Document
                End If



                m_DocumentFileName = LoadSettings.LoadedFile
                m_DocumentStreamType = LoadSettings.LoadedStreamType
                m_DocumentDirty = False
                m_CSSFileName = LoadSettings.CssFileName
                m_CSSSaveMode = TXTextControl.CssSaveMode.None
            End If
        End Sub

        Public DocPackage As TXPackage

        'YFC 20150211
        Private Sub saveToPackage(ByVal savePath As String, ByVal state As TemplateFileState, Optional ByVal typeTemplate As String = "")
            Try
                Dim saveSettings As New TXTextControl.SaveSettings()
                saveSettings.CssFileName = m_CSSFileName
                saveSettings.CssSaveMode = m_CSSSaveMode
                saveSettings.DocumentBasePath = savePath

                'YFC 20130529 ---Update Version dengan yang Baru
                state.SavedInVersion = System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString()
                state.TypeTemplate = typeTemplate





                savePath = savePath.Replace(".tx", ".rwx")
                'DocPackage = New TXPackage(savePath)
                Using txp = New TXPackage(savePath)
                    Dim documentData As Byte() = Nothing
                    m_TextControl.Save(documentData, TXTextControl.BinaryStreamType.InternalFormat, saveSettings)

                    Dim imgFile = documentData
                    Dim xml = StateHelper.Serialize(state)
                    Dim uc = Text.Encoding.UTF8
                    Dim xmlBytes = uc.GetBytes(xml.ToString)
                    txp.TXFileStream.Write(imgFile, 0, imgFile.Length)
                    txp.ObjFileStream.Write(xmlBytes, 0, xmlBytes.Length)
                End Using


                m_DocumentFileName = savePath
                m_DocumentStreamType = saveSettings.SavedStreamType
                m_DocumentDirty = False

                'Add YFC 20130624
                '-------------------------------------------------------------
                Dim fileInfo As FileInfo = New FileInfo(savePath)
                Dim objTemplateMaster As FileInfoViewModel = TemplateManager.Instance.GetMasterTemplates(savePath)
                If Not objTemplateMaster Is Nothing Then
                    objTemplateMaster.ReportVersion = state.SavedInVersion

                    objTemplateMaster.Type = state.TypeTemplate 'YFC 20150211

                    objTemplateMaster.FileInfo = fileInfo
                    objTemplateMaster.Name = fileInfo.Name
                    objTemplateMaster.LastWriteTime = fileInfo.LastWriteTime
                End If


                Dim objTemplateDGR As FileInfoViewModel = TemplateManager.Instance.GetMasterDgrTemplates(savePath)
                If Not objTemplateDGR Is Nothing Then
                    objTemplateDGR.ReportVersion = state.SavedInVersion

                    objTemplateDGR.Type = state.TypeTemplate 'YFC 20150211

                    objTemplateDGR.FileInfo = fileInfo
                    objTemplateDGR.Name = fileInfo.Name
                    objTemplateDGR.LastWriteTime = fileInfo.LastWriteTime
                End If

                Dim objReportTemplate As FileInfoViewModel = TemplateManager.Instance.GetReportTemplates(savePath)
                If Not objReportTemplate Is Nothing Then
                    objReportTemplate.ReportVersion = state.SavedInVersion

                    objReportTemplate.Type = state.TypeTemplate 'YFC 20150211

                    objReportTemplate.FileInfo = fileInfo
                    objReportTemplate.Name = fileInfo.Name
                    objReportTemplate.LastWriteTime = fileInfo.LastWriteTime
                End If


                Dim objReportTemplateDGR As FileInfoViewModel = TemplateManager.Instance.GetReportDgrTemplates(savePath)
                If Not objReportTemplateDGR Is Nothing Then
                    objReportTemplateDGR.ReportVersion = state.SavedInVersion

                    objReportTemplateDGR.Type = state.TypeTemplate 'YFC 20150211

                    objReportTemplateDGR.FileInfo = fileInfo
                    objReportTemplateDGR.Name = fileInfo.Name
                    objReportTemplateDGR.LastWriteTime = fileInfo.LastWriteTime
                End If
                '-------------------------------------------------------------
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Sub

        Private Sub openFromPackage(ByVal savePath As String)
            Dim LoadSettings As New TXTextControl.LoadSettings()
            LoadSettings.ApplicationFieldFormat = TXTextControl.ApplicationFieldFormat.MSWord
            LoadSettings.PDFImportSettings = m_PDFImportSettings


            Using txp = TXPackage.Open(savePath)
                Dim imgLength As Integer
                imgLength = txp.TXFileStream.Length
                Dim imgBytes(imgLength) As Byte
                txp.TXFileStream.Read(imgBytes, 0, imgLength)
                m_TextControl.Load(imgBytes, TXTextControl.BinaryStreamType.InternalFormat, LoadSettings)

                Dim xmlLength As Integer
                xmlLength = txp.ObjFileStream.Length
                Dim xmlBytes(xmlLength) As Byte
                txp.ObjFileStream.Read(xmlBytes, 0, xmlLength)
                Dim uc = Text.Encoding.UTF8
                Dim xmlString As String = uc.GetString(xmlBytes)

                Dim prevWellID As String = Nothing
                Dim prevHoleID As String = Nothing
                'Add YFC 20120724
                Dim prevDGRDate As String = Nothing

                Dim prevDGRDateKey As String = Nothing 'YFC 20130107

                Dim prevQueryLessonLearned As String = Nothing 'YFC 20130522
                'Dim prevReportVersion As String = Nothing 'YFC 20130522

                If Not m_editor.TemplateState Is Nothing AndAlso Not m_editor.TemplateState.MainDocumentState Is Nothing Then
                    prevHoleID = m_editor.TemplateState.MainDocumentState.HoleID
                    prevWellID = m_editor.TemplateState.MainDocumentState.WellId
                    'Add YFC 20120724
                    prevDGRDate = m_editor.TemplateState.MainDocumentState.DGRDate
                    prevDGRDateKey = m_editor.TemplateState.MainDocumentState.DGRDateKey 'YFC 20130107

                    prevQueryLessonLearned = m_editor.TemplateState.MainDocumentState.QueryLessonLearned  'YFC 20130522
                    'prevReportVersion = m_editor.TemplateState.MainDocumentState.ReportVersion 'YFC 20130522

                    'If m_editor.TemplateState.MainDocumentState.DGRTemplate Then
                    '    prevDGRDate = m_editor.TemplateState.MainDocumentState.DGRDate
                    'Else
                    '    prevDGRDate = Nothing
                    'End If

                End If
                m_editor.TemplateState = State.StateHelper.DeSerialize(xmlString.Substring(0, xmlString.LastIndexOf(">") + 1), GetType(State.TemplateFileState))

                If m_editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate Then
                    m_editor.TemplateState.MainDocumentState.WellId = prevWellID
                    m_editor.TemplateState.MainDocumentState.HoleID = prevHoleID
                    'Add YFC 20120724
                    m_editor.TemplateState.MainDocumentState.DGRDate = prevDGRDate

                    m_editor.TemplateState.MainDocumentState.DGRDateKey = prevDGRDateKey 'YFC 20130107

                    m_editor.TemplateState.MainDocumentState.QueryLessonLearned = prevQueryLessonLearned  'YFC 20130522
                    'm_editor.TemplateState.MainDocumentState.ReportVersion = prevReportVersion   'YFC 20130522

                    'If m_editor.TemplateState.MainDocumentState.DGRTemplate Then
                    '    m_editor.TemplateState.MainDocumentState.DGRDate = prevDGRDate
                    'Else
                    '    m_editor.TemplateState.MainDocumentState.DGRDate = Nothing
                    'End If

                End If

            End Using
        End Sub

        'YFC 20130612
        Private Sub openFromPackageForReportVersion(ByVal savePath As String)
            Using txp = TXPackage.Open(savePath)
                Dim xmlLength As Integer
                xmlLength = txp.ObjFileStream.Length
                Dim xmlBytes(xmlLength) As Byte
                txp.ObjFileStream.Read(xmlBytes, 0, xmlLength)
                Dim uc = Text.Encoding.UTF8
                Dim xmlString As String = uc.GetString(xmlBytes)

                m_editor.TemplateState = State.StateHelper.DeSerialize(xmlString.Substring(0, xmlString.LastIndexOf(">") + 1), GetType(State.TemplateFileState))
            End Using

        End Sub

        'YFC 20150211
        Public Sub FileSave(ByVal curStreamType As TXTextControl.StreamType, Optional ByVal savePath As String = "", Optional ByVal typeTemplate As String = "")
            Try
                Dim SaveSettings As New TXTextControl.SaveSettings()
                SaveSettings.CssFileName = m_CSSFileName
                SaveSettings.CssSaveMode = m_CSSSaveMode
                SaveSettings.DocumentBasePath = savePath

                If Not String.IsNullOrEmpty(DocumentFileName) Then
                    ' save under same name and type
                    saveToPackage(DocumentFileName, m_editor.TemplateState, typeTemplate)
                    Exit Sub
                Else
                    ' save as..
                    If Not String.IsNullOrEmpty(savePath) Then
                        saveToPackage(savePath, m_editor.TemplateState, typeTemplate)
                        Exit Sub
                    Else
                        m_TextControl.Save(curStreamType, SaveSettings)
                    End If


                End If

                If SaveSettings.SavedFile <> "" Then
                    m_DocumentFileName = SaveSettings.SavedFile
                    m_DocumentStreamType = SaveSettings.SavedStreamType
                    m_DocumentDirty = False
                End If
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try

        End Sub




        Public Function FileSaveNewTemplate(ByVal curStreamType As TXTextControl.StreamType, ByRef newSaveSettings As SaveSettings, ByVal newFile As String, ByVal newTemplateState As TemplateFileState, ByVal typeTemplate As String) As Boolean
            newSaveSettings.CssFileName = m_CSSFileName
            newSaveSettings.CssSaveMode = m_CSSSaveMode
            saveToPackage(newFile, newTemplateState, typeTemplate)
            Return True
        End Function

        'YFC 20150317 
        Public Function FileSaveAs(ByVal curStreamType As TXTextControl.StreamType, ByVal newSaveSettings As SaveSettings) As Boolean
            Try
                Return FileSaveAs(curStreamType, newSaveSettings, String.Empty)
            Catch ex As Exception
                MsgBox("Your version of Word is unsuitable for use with this application. Please consult Microsoft's help pages for information on how to do an upgrade to the MSI installed version of Office. Detail: " & ex.Message.ToString())
                Return False
            End Try
        End Function

        'YFC 20150317 -- Update
        Public Function FileSaveAs(ByVal curStreamType As TXTextControl.StreamType, ByVal newSaveSettings As SaveSettings, ByVal pathFile As String) As Boolean
            newSaveSettings.CssFileName = m_CSSFileName
            newSaveSettings.CssSaveMode = m_CSSSaveMode

            Try
                'YFC 20121113
                m_TextControl.Focus()
                'm_TextControl.Save(curStreamType, newSaveSettings)

                If My.Settings.CategoryTemplate = "RWEB5" Then
                    Dim fileName As String = ""
                    fileName = "Automation_Report_" & Format(Date.Now, "ddMMyyyyhhmmss") & ".docx"
                    pathFile = My.Settings.TemplatesFolderLocation & "\" & fileName
                    'm_TextControl.EditMode = EditMode.Edit
                End If


                If pathFile = String.Empty Then
                    m_TextControl.Save(curStreamType, newSaveSettings)
                Else
                    m_TextControl.Save(pathFile, curStreamType, newSaveSettings)
                End If

                Return newSaveSettings.SavedFile <> ""
            Catch ex As Exception
                'MsgBox(ex.Message)
                'YFC 20120807
                MsgBox("Your version of Word is unsuitable for use with this application. Please consult Microsoft's help pages for information on how to do an upgrade to the MSI installed version of Office. Detail: " & ex.Message.ToString())
                Return False
            End Try
        End Function

        
        Public Sub Export()
            Dim SaveSettings As New TXTextControl.SaveSettings()
            Dim PDFAErrorString As String = "Exporting to PDF/A is currently not possible because the PDF/A-Setting has not been enabled." + Environment.NewLine + "The PDF/A-Setting can be enabled at 'Options' → 'PDF Settings' → 'Export Settings'" + Environment.NewLine + "The export process will now be canceled."

            SaveSettings.UserPassword = m_PDFUserPassword
            SaveSettings.MasterPassword = m_PDFMasterPassword
            SaveSettings.DocumentAccessPermissions = m_PDFDocumentAccessPermissions

            Dim exportFileDlg As New SaveFileDialog()
            exportFileDlg.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Personal)
            exportFileDlg.CheckPathExists = True
            exportFileDlg.DefaultExt = "pdf"
            exportFileDlg.FileName = ""
            exportFileDlg.Filter = "Adobe PDF Files(*.pdf)|*.pdf|Adobe PDF/A (*.pdf)|*.pdf|Cascading Style Sheet (*.css)|*.css"
            exportFileDlg.FilterIndex = 1
            Try
                If exportFileDlg.ShowDialog() = DialogResult.OK And exportFileDlg.FileName.Length >= 1 Then
                    For Each img As TXTextControl.Image In m_TextControl.Images
                        img.ExportFilterIndex = 4
                        img.ExportCompressionQuality = 100
                    Next
                    Select Case exportFileDlg.FilterIndex
                        Case 1
                            m_TextControl.Save(exportFileDlg.FileName, TXTextControl.StreamType.AdobePDF, SaveSettings)
                            Exit Select
                        Case 2
                            If Not m_PDFEmbeddableFontsOnly Then
                                MessageBox.Show(PDFAErrorString, "Exporting to PDF/A not possible", MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                                Return
                            End If
                            m_TextControl.Save(exportFileDlg.FileName, TXTextControl.StreamType.AdobePDFA, SaveSettings)
                            Exit Select
                        Case 3
                            m_TextControl.Save(exportFileDlg.FileName, TXTextControl.StreamType.CascadingStylesheet)
                            Exit Select
                    End Select
                End If
            Catch x As Exception
                Console.WriteLine(x.ToString())
            End Try
        End Sub

        Public Sub Insert()
            Dim LoadSettings As New TXTextControl.LoadSettings()
            m_TextControl.Append(DefaultInsertTypes, LoadSettings, TXTextControl.AppendSettings.StartWithNewSection)
            If LoadSettings IsNot Nothing AndAlso LoadSettings.LoadedFile <> "" Then
                m_DocumentDirty = True
            End If
        End Sub
#End Region

#Region "  Recent File Handling "

        Public Sub UpdateMenu()
            Dim i As Integer
            For i = m_ClientMenu.DropDownItems.Count - 1 To 0 Step -1
                ' Clear current menu
                m_ClientMenu.DropDownItems.RemoveAt(i)
            Next
            ' Check all recent files if they still exist
            CheckFiles()
            For i = 0 To FileList.Count - 1
                ' Setup Recent files menu
                Dim mnuItm As ToolStripItem = New ToolStripMenuItem()
                mnuItm.Text = GetFileName(FileList(i))
                mnuItm.Tag = FileList(i)
                'AddHandler mnuItm.Click, AddressOf mnuItm_Click

                m_ClientMenu.DropDownItems.Add(mnuItm)
            Next
            ' Insert Clear menu entry
            If m_ClientMenu.DropDownItems.Count >= 1 Then
                m_ClientMenu.Enabled = True
                m_ClientMenu.DropDownItems.Add("-")
                Dim clearListItm As New ToolStripMenuItem("Clear list")
                m_ClientMenu.DropDownItems.Add(clearListItm)
                AddHandler clearListItm.Click, AddressOf clearListItm_Click
            Else
                m_ClientMenu.Enabled = False
            End If
        End Sub

        Private Sub clearListItm_Click(ByVal sender As Object, ByVal e As EventArgs)
            FileList.Clear()
            UpdateMenu()
        End Sub



        ''' <summary>
        ''' Retrieves the file title from the file path
        ''' </summary>
        Private Function GetFileName(ByVal path As String) As String
            Dim p1 As Integer = path.LastIndexOf("\")
            Dim p2 As Integer = path.LastIndexOf("/")
            p1 = Math.Max(p1, p2)
            Dim p3 As Integer = path.LastIndexOf(".")
            Dim rtn As String
            If p3 > p1 Then
                rtn = path.Substring(p1 + 1, p3 - p1 - 1)
            Else
                rtn = path.Substring(p1 + 1)
            End If
            Return rtn
        End Function

        ''' <summary>
        ''' Adds a new file path to the top of the list
        ''' </summary>
        Private Sub AddRecentFile(ByVal filePath As String)
            Dim usrSettings As New UserSettingManager
            usrSettings.SetUserFileList(filePath)

        End Sub

        Private Sub TrimList()
            For bynd As Integer = FileList.Count - 1 To maxFiles Step -1
                FileList.RemoveAt(bynd)
            Next
        End Sub
        Public Sub InitRecentFiles()

            UpdateMenu()
        End Sub
        Private Sub CheckFiles()
            For i As Integer = 0 To FileList.Count - 1
                If Not File.Exists(FileList(i)) Then
                    FileList.Remove(FileList(i))
                End If
            Next
        End Sub

#End Region

    End Class

End Namespace
