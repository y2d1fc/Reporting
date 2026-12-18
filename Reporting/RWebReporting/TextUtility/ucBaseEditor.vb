Option Strict Off

Imports RWebObjects
Imports RWebObjects.BaseProperty
Imports RWebReporting.State
Imports System.Collections.ObjectModel
Imports System.ComponentModel
Imports System.Data
Imports System.IO.Packaging
Imports System.Windows.Forms
Imports TextControlWrapper
Imports TXTextControl.DocumentServer.Fields
Imports TXTextControl
Imports TXTextControl.DocumentServer
Imports System.Text
Imports System.Windows.Forms.DataVisualization.Charting
Imports System.Drawing
Imports RWebReporting
Imports TimeVsDepth
'Imports FontCombo

'--------------------------------
'Add YFC 20130701
'--------------------------------
Imports WellsketchGraphics
Imports PlatformGraphics
Imports SurveyGraphics
Imports HornerGraphics
Imports SixAMGraphics
Imports PressureGraphics
'--------------------------------

Imports RWeb.Modules.FTiR
Imports RWeb.UI.Components
Imports RWeb.UI.Components.Interface
Imports System.Windows.Controls
Imports RWeb.Modules.FTiR.FtirControl.Interface
Imports System.Reflection
Imports System.Windows.Threading
Imports System.Windows
Imports System.IO


Namespace TextUtility
    Public Class ucBaseEditor
        Implements INotifyPropertyChanged

        'Add YFC 20120703
        Private objTableCrossTab As IDictionary(Of Integer, Boolean)


        Public Enum EditorDisplayMode
            EditorMode
            MessageMode
        End Enum

        Public Sub New(Optional ByVal blnGetVersion As Boolean = False)
            Initialize(blnGetVersion)

            'If System.Windows.Threading.Dispatcher.CurrentDispatcher.Thread Is System.Threading.Thread.CurrentThread Then
            '    Me.Initialize()
            'Else
            '    System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(New Action(AddressOf Me.Initialize))

            'End If
        End Sub

        Private Sub Initialize(Optional ByVal blnGetVersion As Boolean = False)
            ' This call is required by the Windows Form Designer.
            InitializeComponent()

            ' Add any initialization after the InitializeComponent() call.
            If Not blnGetVersion Then
                txControl.CreateControl()
                txControl.FormattingPrinter = Nothing ' "Display"
                txTempControl.CreateControl()
                txTempControl.FormattingPrinter = Nothing ' "Display"
            End If

            FileManager = New FileHandler(Me, txControl)


            If System.Globalization.RegionInfo.CurrentRegion.IsMetric Then
                txTopRulerBar.ScaleUnit = RulerBarScaleUnit.Millimeter
                txSideRulerBar.ScaleUnit = RulerBarScaleUnit.Millimeter
            Else
                txTopRulerBar.ScaleUnit = RulerBarScaleUnit.Inch
                txSideRulerBar.ScaleUnit = RulerBarScaleUnit.Inch
            End If


            'Add YFC 20120703
            Me.objTableCrossTab = New Dictionary(Of Integer, Boolean)



            'Dim fontCombo As FontComboBox = New FontComboBox
            'fontCombo.Populate(False)

            ''Dim cbFontName As ToolStripComboBox = New ToolStripComboBox

            ''For intI As Integer = 0 To fontCombo.Items.Count - 1
            ''    cbFontName = New ToolStripComboBox
            ''    cbFontName.ComboBox.Items.Add(cbFontName.Font)
            ''Next

            'Dim cb As ToolStripComboBox = New ToolStripComboBox


            'For intI As Integer = 0 To fontCombo.Items.Count - 1
            '    cb.ComboBox.Items.Add(fontCombo.Items(intI).ToString)
            'Next

            'ToolStrip1.Items.Add(cb)




        End Sub

        Public Sub New(ByVal forDocType As DocumentType)
            MyClass.New()
        End Sub

        Public Sub New(ByVal mainTemplateState As TemplateFileState, ByVal forWellDefn As WellDefinition) ', Optional ByVal forWellDefnMulti As ObservableCollection(Of WellDefinition) = Nothing)
            MyClass.New()

            TemplateState = mainTemplateState
            DocumentWellDefinition = forWellDefn
            'DocumentWellDefinitionMulti = forWellDefnMulti
        End Sub

        Private WithEvents progrssPanel As System.Windows.Forms.Panel
        Private _selFormatPainter As Selection
        Public Property TemplateState As TemplateFileState

        Private _DefaultDGRParameter As DatasetParameter
        Public Property DefaultDGRParameter As DatasetParameter
            Get
                Return _DefaultDGRParameter
            End Get
            Set(ByVal value As DatasetParameter)
                _DefaultDGRParameter = value
            End Set
        End Property

        'YFC 20130106
        Private _DefaultDGRHide As DGRHideProperty
        Public Property DefaultDGRHide As DGRHideProperty
            Get
                Return _DefaultDGRHide
            End Get
            Set(ByVal value As DGRHideProperty)
                _DefaultDGRHide = value
            End Set
        End Property
        '-----------------------------------------------------

        Public ReadOnly Property IsReportTemplate As Boolean
            Get
                Return Me.TemplateState IsNot Nothing AndAlso
                       Me.TemplateState.MainDocumentState IsNot Nothing AndAlso
                       (Me.TemplateState.MainDocumentState.DocType = DocumentType.MasterTemplate OrElse
                        Me.TemplateState.MainDocumentState.DocType = DocumentType.Template)
            End Get
        End Property

        Public ReadOnly Property IsMasterReportTemplate As Boolean
            Get
                Return Me.TemplateState IsNot Nothing AndAlso
                       Me.TemplateState.MainDocumentState IsNot Nothing AndAlso
                       Me.TemplateState.MainDocumentState.DocType = DocumentType.MasterTemplate
            End Get
        End Property

        Private _LivePreview As Boolean
        Public Property LivePreview As Boolean
            Get
                Return _LivePreview
            End Get
            Set(ByVal value As Boolean)
                If value <> _LivePreview Then
                    _LivePreview = value
                    Me.RefreshEditor()
                    Me.NotifyPropertyChanged("LivePreview")
                End If
            End Set
        End Property

        Private _FieldsProcessed As HashSet(Of MergeFieldItem)
        'Private _CustomProcessed As HashSet(Of MergeFieldItem)
        Private _TablesProcessed As HashSet(Of MergeTable)

        Public Property RecentHeaderFooter As HeaderFooter
        Public Sub FlipDisplay(ByVal md As EditorDisplayMode, ByVal message As String)
            Try
                Me.lblMessage.Text = message

                _FieldsProcessed = New HashSet(Of MergeFieldItem)
                If Me.FieldsCollection IsNot Nothing Then
                    Me.DataFieldsProgressBar.Maximum = Me.FieldsCollection.Count
                Else
                    Me.DataFieldsProgressBar.Visible = False
                End If

                '_CustomProcessed = New HashSet(Of MergeFieldItem)
                'If Me.CustomsCollection IsNot Nothing Then
                '    Me.DataFieldsProgressBar.Maximum = Me.CustomsCollection.Count
                'Else
                '    Me.DataFieldsProgressBar.Visible = False
                'End If

                _TablesProcessed = New HashSet(Of MergeTable)
                If Me.MergeTableList IsNot Nothing Then
                    Me.TableFieldsProgressBar.Maximum = Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize)
                Else
                    Me.TableFieldsProgressBar.Visible = False
                End If

                Me.updateInfoPanel()

                Select Case md
                    Case EditorDisplayMode.EditorMode
                        Me.txControlPanel.BringToFront()
                    Case EditorDisplayMode.MessageMode
                        Me.informationPanel.BringToFront()
                    Case Else
                        Debug.Assert(False)
                End Select

                Me.Refresh()
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Sub

        Public Function GetDocumentType() As String
            Dim docType As String = String.Empty
            If TemplateState Is Nothing Then
                docType = "Document"
            Else
                If TemplateState.MainDocumentState.DGRTemplate Then
                    Select Case TemplateState.MainDocumentState.DocType
                        Case DocumentType.MasterTemplate
                            docType = "Daily Template"
                        Case DocumentType.Template
                            docType = "Daily Report"
                        Case DocumentType.Document
                            docType = "Document"
                    End Select
                Else
                    Select Case TemplateState.MainDocumentState.DocType
                        Case DocumentType.MasterTemplate
                            docType = "Well Template"
                        Case DocumentType.Template
                            docType = "Well Report"
                        Case DocumentType.Document
                            docType = "Document"
                    End Select
                End If
            End If
            Return docType
        End Function


        Public Enum DocumentType
            MasterTemplate
            Template
            Document
        End Enum

        Public WithEvents FieldsCollection As New ObservableCollection(Of MergeFieldItem)

        '-------------------------------------------------------------------------------------
        'Add YFC 20130701
        '-------------------------------------------------------------------------------------
        Public WithEvents CustomsCollection As New ObservableCollection(Of MergeFieldItem)
        '-------------------------------------------------------------------------------------

        Private WithEvents _MergeTableList As New ObservableCollection(Of MergeTable)
        Public ReadOnly Property MergeTableList As ObservableCollection(Of MergeTable)
            Get
                Return _MergeTableList
            End Get
        End Property

        '//ARS-TASK-999
        Private Sub HandleMergeTablePropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            If e.PropertyName = "Include" Then
                Dim mt As MergeTable = CType(sender, MergeTable)

                'For Each tbl In Me.MergeTableList
                '    If tbl.DataTableID = mt.DataTableID Then
                '        '
                '    End If
                'Next

                'sync parameterlist in template with parameter in screen
                For Each tbl In Me.TemplateState.DataTablesList
                    If tbl.ControlIdentifier = mt.DataTableID Then
                        tbl.ParameterList.Clear()
                        For Each p In mt.ParameterList
                            tbl.ParameterList.Add(New ParameterState(p))
                        Next
                    End If
                Next
            End If
        End Sub

        '//end of ARS-TASK-999





        Public FileManager As FileHandler
        Public DocumentWellDefinition As WellDefinition
        'Public DocumentWellDefinitionMulti As ObservableCollection(Of WellDefinition)

        Private DocumentStreamType As TXTextControl.StreamType


        Public lastUsedDocumentID As Integer = 10
        Public lastUsedMergeID As Integer = 10


        Public Shared ReadOnly Property MainWindow() As RWebReportingWindow
            Get
                Return Application.Current.MainWindow
            End Get
        End Property

        Public ReadOnly Property DocumentShortTitle() As String
            Get
                Return FileManager.DocumentShortTitle
            End Get
        End Property

        Public ReadOnly Property DocumentLongTitle() As String
            Get
                Return FileManager.DocumentTitle
            End Get
        End Property

        Public Event MergeFieldEntered()

        '-----------------------------------------------------------------------------------------------
        'Remark Untuk Toolbar Manual 
        'YFC 20130624
        '-----------------------------------------------------------------------------------------------

        'Private fontNameCollection As FontComboBox
        'Private separatorManual As ToolStripSeparator

        'Private cbFontStyleCombo As ToolStripComboBox
        'Private cbFontNameCombo As ToolStripComboBox
        'Private cbFontSizeCombo As ToolStripComboBox
        'Private cbZoomCombo As ToolStripComboBox

        'Private btnFontBold As ToolStripButton
        'Private btnFontItalic As ToolStripButton
        'Private btnFontUnderline As ToolStripButton
        'Private btnAlignmentFontLeft As ToolStripButton
        'Private btnAlignmentFontRight As ToolStripButton
        'Private btnAlignmentFontCenter As ToolStripButton
        'Private btnAlignmentFontJustified As ToolStripButton
        'Private btnListBulleted As ToolStripButton
        'Private btnListNumbered As ToolStripButton
        'Private btnListStructured As ToolStripButton
        'Private btnControlChars As ToolStripButton





        'Private Sub addComboBox(ByRef cb As ToolStripComboBox, ByVal name As String, ByVal width As Integer, ByVal arlValue As String())
        '    cb.Name = name
        '    cb.Width = width
        '    For intI As Integer = 0 To arlValue.Count - 1
        '        cb.ComboBox.Items.Add(arlValue(intI).ToString)
        '    Next

        '    If name = "ZoomCombo" Then
        '        cb.ComboBox.SelectedIndex = 5
        '    ElseIf name = "FontSizeCombo" Then
        '        cb.ComboBox.SelectedIndex = 6
        '    ElseIf name = "FontNameCombo" Then
        '        cb.ComboBox.SelectedItem = "Arial"
        '    Else
        '        cb.ComboBox.SelectedIndex = 0
        '    End If


        '    ToolStripManual.Items.Add(cb)
        'End Sub

        'Private Sub addButton(ByRef btn As ToolStripButton, ByVal name As String, ByVal displayStyle As ToolStripItemDisplayStyle, ByVal checkOnClick As Boolean, Optional ByVal text As String = "", Optional ByVal folderImage As String = "")
        '    btn.Name = name
        '    btn.DisplayStyle = displayStyle
        '    btn.CheckOnClick = checkOnClick

        '    If displayStyle = ToolStripItemDisplayStyle.Image Then
        '        Dim image As System.Drawing.Image
        '        image = System.Drawing.Image.FromFile(folderImage)
        '        btn.Image = image
        '    Else
        '        btn.Text = text
        '    End If

        '    ToolStripManual.Items.Add(btn)
        'End Sub

        'Private Sub loadToolbar()
        '    Dim arlValue As String()

        '    arlValue = Nothing
        '    ReDim arlValue(1)
        '    arlValue = {"Normal", "Paragraf"}
        '    cbFontStyleCombo = New ToolStripComboBox
        '    addComboBox(cbFontStyleCombo, "FontStyleCombo", 150, arlValue)
        '    AddHandler cbFontStyleCombo.ComboBox.SelectedValueChanged, AddressOf cbFontStyleCombo_SelectedValueChanged

        '    fontNameCollection = New FontComboBox
        '    fontNameCollection.Populate(False)
        '    arlValue = Nothing
        '    ReDim arlValue(fontNameCollection.Items.Count - 1)
        '    For intI As Integer = 0 To fontNameCollection.Items.Count - 1
        '        arlValue(intI) = fontNameCollection.Items(intI).ToString
        '    Next
        '    cbFontNameCombo = New ToolStripComboBox
        '    addComboBox(cbFontNameCombo, "FontNameCombo", 150, arlValue)
        '    AddHandler cbFontNameCombo.ComboBox.SelectedValueChanged, AddressOf cbFontNameCombo_SelectedValueChanged

        '    arlValue = Nothing
        '    ReDim arlValue(17)
        '    arlValue = {"6", "7", "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "36", "48", "60", "72", "84", "96"}
        '    cbFontSizeCombo = New ToolStripComboBox
        '    addComboBox(cbFontSizeCombo, "FontSizeCombo", 50, arlValue)
        '    AddHandler cbFontSizeCombo.ComboBox.SelectedValueChanged, AddressOf cbFontSizeCombo_SelectedValueChanged

        '    separatorManual = New ToolStripSeparator
        '    ToolStripManual.Items.Add(separatorManual)

        '    btnFontBold = New ToolStripButton
        '    addButton(btnFontBold, "FontBold", ToolStripItemDisplayStyle.Text, True, "B")
        '    AddHandler btnFontBold.CheckedChanged, AddressOf btnFontBold_CheckedChanged

        '    btnFontItalic = New ToolStripButton
        '    addButton(btnFontItalic, "FontItalic", ToolStripItemDisplayStyle.Text, True, "I")
        '    AddHandler btnFontItalic.CheckedChanged, AddressOf btnFontItalic_CheckedChanged

        '    btnFontUnderline = New ToolStripButton
        '    addButton(btnFontUnderline, "FontUnderline", ToolStripItemDisplayStyle.Text, True, "U")
        '    AddHandler btnFontUnderline.CheckedChanged, AddressOf btnFontUnderline_CheckedChanged

        '    separatorManual = New ToolStripSeparator
        '    ToolStripManual.Items.Add(separatorManual)

        '    btnAlignmentFontLeft = New ToolStripButton
        '    addButton(btnAlignmentFontLeft, "AlignmentFontLeft", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\AlignmentFontLeft.png")
        '    AddHandler btnAlignmentFontLeft.CheckedChanged, AddressOf btnAlignmentFontLeft_CheckedChanged

        '    btnAlignmentFontRight = New ToolStripButton
        '    addButton(btnAlignmentFontRight, "AlignmentFontRight", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\AlignmentFontRight.png")
        '    AddHandler btnAlignmentFontRight.CheckedChanged, AddressOf btnAlignmentFontRight_CheckedChanged

        '    btnAlignmentFontCenter = New ToolStripButton
        '    addButton(btnAlignmentFontCenter, "AlignmentFontCenter", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\AlignmentFontCenter.png")
        '    AddHandler btnAlignmentFontCenter.CheckedChanged, AddressOf btnAlignmentFontCenter_CheckedChanged

        '    btnAlignmentFontJustified = New ToolStripButton
        '    addButton(btnAlignmentFontJustified, "AlignmentFontJustified", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\AlignmentFontJustified.png")
        '    AddHandler btnAlignmentFontJustified.CheckedChanged, AddressOf btnAlignmentFontJustified_CheckedChanged

        '    separatorManual = New ToolStripSeparator
        '    ToolStripManual.Items.Add(separatorManual)

        '    btnListBulleted = New ToolStripButton
        '    addButton(btnListBulleted, "ListBulleted", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\ListBulleted.png")
        '    AddHandler btnListBulleted.CheckedChanged, AddressOf btnListBulleted_CheckedChanged

        '    btnListNumbered = New ToolStripButton
        '    addButton(btnListNumbered, "ListNumbered", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\ListNumbered.png")
        '    AddHandler btnListNumbered.CheckedChanged, AddressOf btnListNumbered_CheckedChanged

        '    btnListStructured = New ToolStripButton
        '    addButton(btnListStructured, "ListStructured", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\ListStructured.png")
        '    AddHandler btnListStructured.CheckedChanged, AddressOf btnListStructured_CheckedChanged

        '    separatorManual = New ToolStripSeparator
        '    ToolStripManual.Items.Add(separatorManual)

        '    arlValue = Nothing
        '    ReDim arlValue(11)
        '    arlValue = {"10%", "20%", "25%", "50%", "75%", "100%", "150%", "200%", "250%", "300%", "400%", "1000%"}
        '    cbZoomCombo = New ToolStripComboBox
        '    addComboBox(cbZoomCombo, "ZoomCombo", 50, arlValue)
        '    AddHandler cbZoomCombo.ComboBox.SelectedValueChanged, AddressOf cbZoomCombo_SelectedValueChanged

        '    separatorManual = New ToolStripSeparator
        '    ToolStripManual.Items.Add(separatorManual)

        '    btnControlChars = New ToolStripButton
        '    addButton(btnControlChars, "ControlChars", ToolStripItemDisplayStyle.Image, True, "", "C:\SVN\Reporting\Reporting16\RWebReporting\Images\ControlChars.png")
        '    AddHandler btnControlChars.CheckedChanged, AddressOf btnControlChars_CheckedChanged

        '    separatorManual = New ToolStripSeparator
        '    ToolStripManual.Items.Add(separatorManual)

        'End Sub

        'Private Sub cbFontStyleCombo_SelectedValueChanged(ByVal sender As Object, ByVal e As EventArgs)
        'End Sub

        'Private Sub cbFontNameCombo_SelectedValueChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    txControl.Selection.FontName = cbFontNameCombo.SelectedItem.ToString
        'End Sub

        'Private Sub cbFontSizeCombo_SelectedValueChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    txControl.Selection.FontSize = CInt(cbFontSizeCombo.SelectedItem.ToString) * 20
        'End Sub

        'Private Sub cbZoomCombo_SelectedValueChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    txControl.ZoomFactor = CInt(Mid(cbZoomCombo.SelectedItem.ToString, 1, Len(cbZoomCombo.SelectedItem.ToString) - 1))
        'End Sub

        'Private Sub btnFontBold_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    If btnFontBold.Checked Then
        '        txControl.Selection.Bold = True
        '    Else
        '        txControl.Selection.Bold = False
        '    End If

        'End Sub

        'Private Sub btnFontItalic_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    If btnFontItalic.Checked Then
        '        txControl.Selection.Italic = True
        '    Else
        '        txControl.Selection.Italic = False
        '    End If
        'End Sub

        'Private Sub btnFontUnderline_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    If btnFontUnderline.Checked Then
        '        txControl.Selection.Underline = TXTextControl.FontUnderlineStyle.Single
        '    Else
        '        txControl.Selection.Underline = TXTextControl.FontUnderlineStyle.None
        '    End If
        'End Sub

        'Private Sub btnAlignmentFontLeft_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)

        '    If btnAlignmentFontLeft.Checked Then
        '        btnAlignmentFontRight.Checked = False
        '        btnAlignmentFontCenter.Checked = False
        '        btnAlignmentFontJustified.Checked = False

        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
        '    Else
        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
        '    End If


        'End Sub

        'Private Sub btnAlignmentFontRight_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)

        '    If btnAlignmentFontRight.Checked Then
        '        btnAlignmentFontLeft.Checked = False
        '        btnAlignmentFontCenter.Checked = False
        '        btnAlignmentFontJustified.Checked = False

        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Right
        '    Else
        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
        '    End If


        'End Sub

        'Private Sub btnAlignmentFontCenter_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)

        '    If btnAlignmentFontCenter.Checked Then
        '        btnAlignmentFontLeft.Checked = False
        '        btnAlignmentFontRight.Checked = False
        '        btnAlignmentFontJustified.Checked = False

        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Center
        '    Else
        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
        '    End If


        'End Sub

        'Private Sub btnAlignmentFontJustified_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)

        '    If btnAlignmentFontJustified.Checked Then
        '        btnAlignmentFontLeft.Checked = False
        '        btnAlignmentFontRight.Checked = False
        '        btnAlignmentFontCenter.Checked = False

        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Justify
        '    Else
        '        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
        '    End If


        'End Sub

        'Private Sub btnListBulleted_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    Dim lf As TXTextControl.ListFormat

        '    If btnListBulleted.Checked Then
        '        btnListNumbered.Checked = False
        '        btnListStructured.Checked = False

        '        lf = New TXTextControl.ListFormat
        '        lf.Type = TXTextControl.ListType.Bulleted
        '        lf.BulletSize = 5

        '        txControl.Selection.ListFormat = lf
        '    Else
        '        lf = New TXTextControl.ListFormat
        '        lf.Type = TXTextControl.ListType.None
        '        lf.BulletSize = 5

        '        txControl.Selection.ListFormat = lf
        '    End If
        'End Sub

        'Private Sub btnListNumbered_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    Dim lf As TXTextControl.ListFormat

        '    If btnListNumbered.Checked Then
        '        btnListBulleted.Checked = False
        '        btnListStructured.Checked = False

        '        lf = New TXTextControl.ListFormat
        '        lf.Type = TXTextControl.ListType.Numbered
        '        lf.BulletSize = 5

        '        txControl.Selection.ListFormat = lf
        '    Else
        '        lf = New TXTextControl.ListFormat
        '        lf.Type = TXTextControl.ListType.None
        '        lf.BulletSize = 5

        '        txControl.Selection.ListFormat = lf
        '    End If
        'End Sub

        'Private Sub btnListStructured_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    Dim lf As TXTextControl.ListFormat

        '    If btnListStructured.Checked Then
        '        btnListBulleted.Checked = False
        '        btnListNumbered.Checked = False

        '        lf = New TXTextControl.ListFormat
        '        lf.Type = TXTextControl.ListType.Structured
        '        lf.BulletSize = 5

        '        txControl.Selection.ListFormat = lf
        '    Else
        '        lf = New TXTextControl.ListFormat
        '        lf.Type = TXTextControl.ListType.None
        '        lf.BulletSize = 5

        '        txControl.Selection.ListFormat = lf
        '    End If
        'End Sub

        'Private Sub btnControlChars_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs)
        '    If btnControlChars.Checked Then
        '        txControl.ControlChars = AcceptRejectRule.Cascade
        '    Else
        '        txControl.ControlChars = AcceptRejectRule.None
        '    End If
        'End Sub
        '-----------------------------------------------------------------------------------------------

        Private Sub ucBaseEditor_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Me.txControl.ButtonBar = txButtonBar
            Me.txControl.RulerBar = txTopRulerBar
            Me.txControl.VerticalRulerBar = txSideRulerBar
            Me.txControl.StatusBar = txStatusBar
            Me.txControl.ViewMode = ViewMode.PageView
            ' makes the target markers visible
            Me.txControl.DocumentTargetMarkers = True

            'Remark untuk Toolbar Manual
            'YFC 20130624
            'Call loadToolbar()



            ' Attempted fix for WE 1781
            'Dim inlineStyles = Me.txControl.InlineStyles.OfType(Of InlineStyle).OrderBy(Function(s) s.Name).ToList
            'For Each styleName In Me.txControl.InlineStyles.OfType(Of InlineStyle).Select(Function(s) s.Name).ToList
            '    Me.txControl.InlineStyles.Remove(styleName)
            'Next
            'For Each style In inlineStyles
            '    Me.txControl.InlineStyles.Add(style)
            'Next

            'Dim paragraphStyles = Me.txControl.ParagraphStyles.OfType(Of ParagraphStyle).OrderBy(Function(s) s.Name).ToList
            'For Each styleName In Me.txControl.ParagraphStyles.OfType(Of ParagraphStyle).Select(Function(s) s.Name).ToList
            '    Me.txControl.ParagraphStyles.Remove(styleName)
            'Next
            'For Each style In paragraphStyles
            '    Me.txControl.ParagraphStyles.Add(style)
            'Next
        End Sub

        Public Sub Save(Optional ByVal savePath As String = "")
            Me.LivePreview = False

            Try
                'Add YFC 20130624
                '-------------------------------------------------------------
                If Not TemplateState.MainDocumentState.HoleID Is Nothing Then
                    Me.ForPublishHoleID = TemplateState.MainDocumentState.HoleID
                    Me.ForPublishWellId = TemplateState.MainDocumentState.WellId
                End If
                '-------------------------------------------------------------

                Me.FlipDisplay(EditorDisplayMode.MessageMode, "Saving document...")
                MainWindow.Cursor = Input.Cursors.Wait
                Dim curStreamType As TXTextControl.StreamType

                If Me.TemplateState Is Nothing Then
                    curStreamType = FileHandler.DefaultSaveTypes
                Else
                    Select Case Me.TemplateState.MainDocumentState.DocType

                        Case DocumentType.Document
                            curStreamType = FileHandler.DefaultSaveTypes

                        Case DocumentType.MasterTemplate
                            curStreamType = TXTextControl.StreamType.InternalFormat
                            Me.removeWellFromTemplate()
                            Me.SaveFieldandTableState()

                        Case DocumentType.Template
                            curStreamType = TXTextControl.StreamType.InternalFormat
                            Me.SaveFieldandTableState()

                    End Select
                End If



                Me.FileManager.FileSave(curStreamType, savePath, TemplateState.TypeTemplate)

                Me.FlipDisplay(EditorDisplayMode.EditorMode, String.Empty)
                MainWindow.Cursor = Input.Cursors.Arrow

            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
                'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")
            End Try

        End Sub

        Private Sub removeWellFromTemplate()
            Me.TemplateState.MainDocumentState.WellId = Nothing
            Me.TemplateState.MainDocumentState.HoleID = Nothing
        End Sub

        Private Sub SaveFieldandTableState()
            Me.TemplateState.DataFieldsList.Clear()
            For Each mf As MergeFieldItem In Me.FieldsCollection
                Me.TemplateState.DataFieldsList.Add(mf.XMLTableState)

            Next

            '--------------------------------------------------------------
            'Add YFC 20130701
            '--------------------------------------------------------------
            'Me.TemplateState.DataFieldsList.Clear()
            For Each mc As MergeFieldItem In Me.CustomsCollection
                Me.TemplateState.DataFieldsList.Add(mc.XMLTableState)
            Next
            '--------------------------------------------------------------

            Me.TemplateState.DataTablesList.Clear()
            For Each mt As MergeTable In Me.MergeTableList
                Me.TemplateState.DataTablesList.Add(mt.XMLTableState)
            Next


        End Sub

        'YFC 20150211
        Public Function SaveAsTemplate(ByVal docType As DocumentType, ByVal forWell As WellDefinition, ByRef newFile As String, ByVal isDGRTemplate As Boolean, Optional ByVal typeTemplate As String = "") As Boolean
            'Me.LivePreview = False


            Try

                'need to copy the existing state of the fields and tables

                Dim newtemplateState = New TemplateFileState() With {
                    .MainDocumentState = New DocumentState(docType, forWell, isDGRTemplate) With {
                        .Sections = Me.TemplateState.MainDocumentState.Sections
                    }
                }
                For Each mfi As MergeFieldItem In Me.FieldsCollection
                    newtemplateState.DataFieldsList.Add(mfi.XMLTableState)
                Next

                '---------------------------------------------------------------
                'Add YFC 20130701 
                '---------------------------------------------------------------
                For Each mcf As MergeFieldItem In Me.CustomsCollection
                    newtemplateState.DataFieldsList.Add(mcf.XMLTableState)
                Next
                '---------------------------------------------------------------

                For Each mg As MergeTable In Me.MergeTableList
                    newtemplateState.DataTablesList.Add(mg.XMLTableState)
                Next

                Dim curStreamType = TXTextControl.StreamType.InternalFormat
                Dim newSaveSettings As New TXTextControl.SaveSettings()


                Return FileManager.FileSaveNewTemplate(curStreamType, newSaveSettings, newFile, newtemplateState, typeTemplate)

            Catch ex As Exception
                'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try


        End Function



#Region "New File Stuff"

        Public Sub NewFile()
            FileManager.DocumentFileName = ""
            FileManager.DocumentDirty = False
        End Sub

        Public Sub OpenFileForVersion(ByVal selectedFile As String)
            FileManager.DocumentFileName = selectedFile
            FileManager.FileStreamOpenForReportVersion()
        End Sub

        Public Sub OpenFileStream(ByVal selectedFile As String)
            Try


                FileManager.DocumentFileName = selectedFile

                FileManager.FileStreamOpen()

                'set the well

                If Not String.IsNullOrEmpty(FileManager.DocumentWellID) Then
                    DocumentWellDefinition = MainWindow.CurrentWellDefinition
                ElseIf FileManager.DocumentFileName.EndsWith(".rwx") Or FileManager.DocumentFileName.EndsWith(".RWX") Then
                    Me.TemplateState.MainDocumentState.DocType = DocumentType.MasterTemplate
                End If

                If Me.TemplateState IsNot Nothing AndAlso
                    Me.DocumentWellDefinition IsNot Nothing AndAlso
                    Me.TemplateState.MainDocumentState.DocType <> DocumentType.Document Then



                    Me.CreateDataBindings()
                End If
            Catch ex As Exception
                'Logger.Log(ex)

                ''YFC Tested
                'System.Windows.MessageBox.Show("From OpenFileStream:  " & selectedFile)
                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Sub

        'Public Sub OpenFileStream(ByVal selectedFile As String, ByVal templateState As TemplateFileState)
        '    Try
        '        FileManager.DocumentFileName = selectedFile

        '        FileManager.FileStreamOpen()

        '        'set the well

        '        If Not String.IsNullOrEmpty(FileManager.DocumentWellID) Then
        '            DocumentWellDefinition = MainWindow.CurrentWellDefinition
        '        ElseIf FileManager.DocumentFileName.EndsWith(".rwx") Then
        '            Me.TemplateState.MainDocumentState.DocType = DocumentType.MasterTemplate
        '        End If

        '        If Me.TemplateState IsNot Nothing AndAlso
        '            Me.DocumentWellDefinition IsNot Nothing AndAlso
        '            Me.TemplateState.MainDocumentState.DocType <> DocumentType.Document Then



        '            Me.CreateDataBindings()
        '        End If
        '    Catch ex As Exception
        '        'Logger.Log(ex)

        '        Throw New Exception("Detail Error: " & ex.Message, ex)
        '    End Try
        'End Sub



        Public Sub OpenFile(ByVal selectedFile As String)
            FileManager.DocumentFileName = selectedFile
            FileManager.FileOpen()

        End Sub

        Public Sub OpenTemplate(ByVal selectedFile As String, ByVal repository As DataRepository)
            Me.InternalOpenTemplate(selectedFile, True, repository)
        End Sub

        Public Sub OpenMasterTemplate(ByVal filename As String, ByVal repository As DataRepository)
            Me.InternalOpenTemplate(filename, True, repository)
        End Sub

        Private Sub InternalOpenTemplate(ByVal filename As String, ByVal attachWell As Boolean, ByVal repository As DataRepository)
            Me.FileManager.DocumentFileName = filename

            Me.FileManager.FilePackageOpen()
            'FileManager.FileStreamOpen()    '//ARS-20120209

            If attachWell Then
                Try

                    'YFC 20130524
                    If Me.TemplateState.SavedInVersion <> System.Reflection.Assembly.GetEntryAssembly().GetName().Version.ToString Then
                        Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait
                        If MsgBox("You are attempting to load a template created by different version of R-WEB Reporting." & vbCrLf & "Please contact R-WEB support if you can not preview or publish the report." & vbCrLf & "Report Version is " & Me.TemplateState.SavedInVersion & ".", MsgBoxStyle.OkCancel, "Confirmation") = vbCancel Then
                            Throw New UserCancelledException()
                            'Else
                            '    Me.Save()
                        End If
                        Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait
                    End If

                    'Add Parameter Optional untuk DGRDate, YFC 20120812
                    'Add Parameter Optional untuk DGRDateKey, YFC 20130107
                    'Add Parameter Optional untuk QueryLessonLearned, YFC 20130524


                    'YFC 20150211
                    Me.AttachTemplateToWell(repository, Me.TemplateState.MainDocumentState.WellId, Me.TemplateState.MainDocumentState.HoleID, Me.TemplateState.MainDocumentState.DGRDate, False, Me.TemplateState.MainDocumentState.DGRDateKey, Me.TemplateState.MainDocumentState.QueryLessonLearned)
                Catch ex As NoWellException
                    Mouse.OverrideCursor = Input.Cursors.Arrow 'Add YFC Akhir Mouse Wait
                    Select Case MsgBox(String.Format("{0}{1}Do you want to open the template with a different well instead?", ex.Message, vbCrLf), MsgBoxStyle.YesNo)
                        Case MsgBoxResult.Yes
                            Me.GetWellSelection(repository)
                            Me.AttachTemplateToWell(repository, Me.TemplateState.MainDocumentState.WellId, Me.TemplateState.MainDocumentState.HoleID, Me.TemplateState.MainDocumentState.DGRDate, True, Me.TemplateState.MainDocumentState.DGRDateKey, Me.TemplateState.MainDocumentState.QueryLessonLearned, Me.TemplateState.MainDocumentState.HoleIDMulti)
                            Mouse.OverrideCursor = Input.Cursors.Wait 'Add YFC Awal Mouse Wait
                        Case MsgBoxResult.No
                            Throw New UserCancelledException()
                    End Select
                End Try
            End If

            'reorganizeTableID() '//ARS-20111111-1
            'Update YFC 20120810
            Me.CreateDataBindings(repository)
            Me.EnsureLivePreviewIsOff()
        
        End Sub

        ''Private Sub reorganizeTableID()
        ''    '//ARS-20111111-1
        ''    'to reorganize existing table id
        ''    Dim intResult As System.Windows.Forms.DialogResult = MessageBox.Show("Organize this table?", "Development Message", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        ''    If intResult = Forms.DialogResult.No Then Exit Sub

        ''    Dim minTableId As Integer = 10
        ''    Dim lastId As Integer = minTableId      'this is the minimum value for table Id created by user

        ''    For Each tbl As TXTextControl.Table In Me.txControl.Tables
        ''        Dim oldTableId As Integer = tbl.ID
        ''        If tbl.ID >= minTableId Then
        ''            tbl.ID = lastId

        ''            For Each tblStateOuter As TableState In Me.TemplateState.DataTablesList
        ''                If tblStateOuter.ControlIdentifier = oldTableId Then
        ''                    tblStateOuter.ControlIdentifier = lastId
        ''                End If
        ''            Next
        ''            lastId += 1
        ''        End If
        ''    Next
        ''End Sub


        'Update YFC 20120812
        Private Sub AttachTemplateToWell(ByVal repository As DataRepository, ByVal wellId As String, ByVal holeId As String, Optional ByVal DGRDate As String = Nothing, Optional ByVal isMasterDailyTemplate As Boolean = False, Optional ByVal DGRDateKey As String = Nothing, Optional ByVal QueryLessonLearned As String = Nothing, Optional ByVal HoleIdMulti As ObservableCollection(Of String) = Nothing) ', Optional ByVal typeTemplate As String = "")
            Dim wellDefinition = repository.GetWellDefinition(wellId, holeId)
            If HoleIdMulti IsNot Nothing Then
                wellDefinition.HoleIdMulti = HoleIdMulti
            End If


            If Not QueryLessonLearned Is Nothing Then
                wellDefinition.QueryLessonLearned = QueryLessonLearned
            End If

            'Add YFC 20120812
            If Not DGRDate Is Nothing And isMasterDailyTemplate = False Then
                wellDefinition.DGRDate = DGRDate

                wellDefinition.DGRDateKey = DGRDateKey 'YFC 20130107
            End If

            If wellDefinition Is Nothing Then
                Throw New NoWellException(wellId, holeId)
            Else
                Me.AttachTemplateToWell(wellDefinition, repository, isMasterDailyTemplate) ', typeTemplate)
            End If
        End Sub

        Private Sub AttachTemplateToWell(ByVal wellDefinition As WellDefinition, ByVal repository As DataRepository, Optional ByVal isMasterDailyTemplate As Boolean = False) ', Optional ByVal typeTemplate As String = "")
            repository.PopulateCategories(wellDefinition)
            Me.DocumentWellDefinition = wellDefinition

            Me.ForceRechooseParameters(isMasterDailyTemplate) ', typeTemplate)
        End Sub

        Private Sub GetWellSelection(ByVal repository As DataRepository)
            Dim wellWindowViewModel = ViewModels.ProjectSelection.ProjectSelectionDialogViewModel.CreateWellSelection(repository.ProjectList, Me.TemplateState.MainDocumentState.DGRTemplate, repository.CurrentWell.WellDefn, repository.dbConnectionString, repository.CurrentUser.UserId)
            Dim wellWindow = New ProjectSelectionWindow(wellWindowViewModel)
            wellWindow.Owner = Application.Current.MainWindow
            wellWindow.WindowStartupLocation = WindowStartupLocation.CenterOwner

            If Not wellWindow.ShowDialog() Then
                Throw New UserCancelledException()
            End If

            Dim selectedWell = wellWindowViewModel.SelectWell.SelectedWell.WellDefinition
            'Dim a = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterDescription
            'Dim b = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterKey

            Dim selectedWellMulti As New ObservableCollection(Of WellDefinition)
            For intI As Integer = 0 To wellWindowViewModel.SelectWell.SelectedWellMulti.Count - 1
                selectedWellMulti.Add(wellWindowViewModel.SelectWell.SelectedWellMulti(intI).WellDefinition)
            Next

            Me.TemplateState.MainDocumentState.HoleIDMulti = New ObservableCollection(Of String)
            Me.TemplateState.MainDocumentState.WellNameMulti = New ObservableCollection(Of String)
            Dim idGuid As String = String.Empty
            For intI As Integer = 0 To selectedWellMulti.Count - 1
                'selectedWell.HoleIdMulti.Add(selectedWellMulti(intI).HoleId)
                'selectedWell.WellNameMulti.Add(IIf(selectedWellMulti(intI).WellType.ToUpper.Trim = "MAIN", selectedWellMulti(intI).WellName, selectedWellMulti(intI).WellType))
                If idGuid <> selectedWellMulti(intI).HoleId Then
                    idGuid = selectedWellMulti(intI).HoleId
                    Me.TemplateState.MainDocumentState.HoleIDMulti.Add(selectedWellMulti(intI).HoleId)
                    Me.TemplateState.MainDocumentState.WellNameMulti.Add(IIf(selectedWellMulti(intI).WellType.ToUpper.Trim = "MAIN", selectedWellMulti(intI).WellName, selectedWellMulti(intI).WellType))
                End If
            Next

            'repository.CurrentWell.WellDefn.HoleIdMulti = Me.TemplateState.MainDocumentState.HoleIDMulti
            'repository.CurrentWell.WellDefn.HoleId = Me.TemplateState.MainDocumentState.HoleID

            Me.TemplateState.MainDocumentState.WellId = selectedWell.WellId
            Me.TemplateState.MainDocumentState.HoleID = selectedWell.HoleId
            Me.TemplateState.MainDocumentState.UomType = selectedWell.WellUomType
            'Add YFC 20120721

            'If Not wellWindowViewModel.SelectDgrDate.SelectedDgrParameter Is Nothing Then
            '    Me.TemplateState.MainDocumentState.DGRDate = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterDescription ' selectedWell.DGRDate
            '    Me.TemplateState.MainDocumentState.DGRDateKey = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterKey 'selectedWell.DGRDateKey 'YFC 20130107
            'End If

            If Me.TemplateState.MainDocumentState.DGRTemplate Then
                Me.TemplateState.MainDocumentState.DGRDate = selectedWell.DGRDate
                Me.TemplateState.MainDocumentState.DGRDateKey = selectedWell.DGRDateKey
            Else
                Me.TemplateState.MainDocumentState.DGRDate = Nothing
                Me.TemplateState.MainDocumentState.DGRDateKey = Nothing
            End If

            Me.TemplateState.MainDocumentState.QueryLessonLearned = selectedWell.QueryLessonLearned 'YFC 20130524

            'If Me.TemplateState.MainDocumentState.DGRTemplate Then
            '    Me.TemplateState.MainDocumentState.DGRDate = selectedWell.DGRDate
            'Else
            '    Me.TemplateState.MainDocumentState.DGRDate = Nothing
            'End If

            Dim mainWindow = ucBaseEditor.MainWindow
            mainWindow.CurrentWellDefinition = selectedWell

            If Me.TemplateState.MainDocumentState.DGRTemplate Then
                If Not wellWindowViewModel.SelectDgrDate.SelectedDgrParameter Is Nothing Then
                    mainWindow.CurrentWellDefinition.DGRDate = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterDescription
                    mainWindow.CurrentWellDefinition.DGRDateKey = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterKey
                End If
            Else
                mainWindow.CurrentWellDefinition.DGRDate = Nothing
                mainWindow.CurrentWellDefinition.DGRDateKey = Nothing
            End If

            'If Not wellWindowViewModel.SelectDgrDate.SelectedDgrParameter Is Nothing Then
            '    mainWindow.CurrentWellDefinition.DGRDate = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterDescription
            '    mainWindow.CurrentWellDefinition.DGRDateKey = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter.ParameterKey
            'End If

            mainWindow.CurrentWellDefinition.QueryLessonLearned = selectedWell.QueryLessonLearned 'YFC 20130534
            mainWindow.WorkingDGRDateParameter = wellWindowViewModel.SelectDgrDate.SelectedDgrParameter
        End Sub

        Private Sub EnsureLivePreviewIsOff()
            If My.Settings.AutomaticLivePreview And _LivePreview = True Then
                ' Force live preview to toggle off and on
                _LivePreview = True
                Utilities.EnsureAllTablesHaveIDs(Me.txControl)
                Me.LivePreview = False
            End If
        End Sub

        Public Sub PurgeFile()
            Try
                Me.txControl.DocumentTargets.Clear()
                Me.txControl.TextFields.Clear(True)
                For Each s As Section In txControl.Sections
                    For Each hf As HeaderFooter In s.HeadersAndFooters
                        If Not hf Is Nothing Then
                            hf.Activate()
                            Me.txControl.DocumentTargets.Clear()
                            Me.txControl.TextFields.Clear(True)
                            hf.Deactivate()
                        End If
                    Next
                Next
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Sub
#End Region

        '//ARS-20120210 test
        Private Sub refreshLoadedParameters2(ByVal mfi As MergeFieldItem)
            'Add YFC 
            'Merubah internalname dari kalimat 'Crosstab' menjadi 'CrossTab'
            '-----------------------------------------------------------------------------------------------------------------------
            If Microsoft.VisualBasic.Right(mfi.FieldItemDef.TableName, 8) = "Crosstab" Then
                mfi.FieldItemDef.TableName = Mid(mfi.FieldItemDef.TableName, 1, Len(mfi.FieldItemDef.TableName) - 8) & "CrossTab"
            End If
            '-----------------------------------------------------------------------------------------------------------------------

            Dim bc As ReportCategory = MainWindow.Repository.CurrentWell.GetCategory(mfi.FieldItemDef.TableName)
            Dim intIndex As Integer
            Dim intIndexCount As Integer

            If bc Is Nothing Then
                mfi.ParameterList.Clear()
            Else
                If bc.DatasetParameterList Is Nothing OrElse bc.DatasetParameterList.Count = 0 Then
                    mfi.ParameterList.Clear()
                    mfi.DisplayParameters = False
                Else
                    mfi.ParameterList.Clear()

                    'YFC 20120604
                    For Each sTableState In Me.TemplateState.DataFieldsList
                        If sTableState.ControlIdentifier = mfi.FieldId Then
                            intIndex = 0

                            intIndexCount = bc.DatasetParameterList.Count - 1
                            For Each sParam1 In sTableState.ParameterList
                                If intIndexCount >= intIndex Then
                                    bc.DatasetParameterList(intIndex).Include = sParam1.Include
                                    mfi.ParameterList.Add(New DatasetParameter(bc.DatasetParameterList(intIndex).ParameterKey, bc.DatasetParameterList(intIndex).ParameterDescription, bc.DatasetParameterList(intIndex).Include))
                                End If
                                intIndex += 1
                            Next
                            mfi.DisplayParameters = True
                            Exit For
                        End If
                    Next


                    'For Each sTableState In Me.TemplateState.DataCustomList
                    '    If sTableState.ControlIdentifier = mfi.FieldId Then
                    '        intIndex = 0

                    '        intIndexCount = bc.DatasetParameterList.Count - 1
                    '        For Each sParam1 In sTableState.ParameterList
                    '            If intIndexCount >= intIndex Then
                    '                bc.DatasetParameterList(intIndex).Include = sParam1.Include
                    '                mfi.ParameterList.Add(New DatasetParameter(bc.DatasetParameterList(intIndex).ParameterKey, bc.DatasetParameterList(intIndex).ParameterDescription, bc.DatasetParameterList(intIndex).Include))
                    '            End If
                    '            intIndex += 1
                    '        Next
                    '        mfi.DisplayParameters = True
                    '        Exit For
                    '    End If
                    'Next

                    'Dim UpdatedParameterList = New List(Of DatasetParameter)
                    'For Each ps As DatasetParameter In bc.DatasetParameterList
                    '    Dim updatedPara As DatasetParameter = New DatasetParameter(ps.ParameterKey, ps.ParameterDescription, ps.Include)
                    '    UpdatedParameterList.Add(updatedPara)

                    '    ''For Each oldPara As DatasetParameter In mfi.ParameterList
                    '    ''    If oldPara.ParameterKey = updatedPara.ParameterKey Then
                    '    ''        updatedPara.Include = oldPara.Include
                    '    ''        Exit For
                    '    ''    End If
                    '    ''Next

                    'Next
                    'mfi.ParameterList = UpdatedParameterList

                End If
            End If

        End Sub


        Private Sub refreshLoadedParameters(ByVal mfi As MergeFieldItem)

            refreshLoadedParameters2(mfi)
            Return

            'Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList(mfi.FieldItemDef.TableName)

            'If bc Is Nothing Then
            '    mfi.ParameterList.Clear()
            'Else
            '    If bc.DatasetParameterList Is Nothing OrElse bc.DatasetParameterList.Count = 0 Then
            '        mfi.ParameterList.Clear()
            '    Else

            '        Dim UpdatedParameterList = New List(Of DatasetParameter)
            '        For Each ps As DatasetParameter In bc.DatasetParameterList
            '            Dim updatedPara As DatasetParameter = New DatasetParameter(ps.ParameterKey, ps.ParameterDescription, False)
            '            UpdatedParameterList.Add(updatedPara)
            '            For Each oldPara As DatasetParameter In mfi.ParameterList
            '                If oldPara.ParameterKey = updatedPara.ParameterKey Then
            '                    updatedPara.Include = oldPara.Include
            '                    Exit For
            '                End If
            '            Next
            '        Next
            '        mfi.ParameterList = UpdatedParameterList

            '    End If
            'End If

        End Sub



        Public Sub UpdateAllParameters(ByVal msg As UpdateParametersMessage)
            Dim dgr As Boolean
            If Not Me.TemplateState Is Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate Then
                dgr = True
            End If

            For Each bc As BaseClass In msg.SelectedCategory.DatasetList
                For Each mfi As MergeFieldItem In Me.FieldsCollection
                    If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then 'YFC 20130214
                        If mfi.FieldItemDef.TableName = bc.InternalName Then
                            mfi.RefreshParameterList(msg.ParameterList, dgr)
                            ''YFC 20120806
                            'If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then
                            '    mfi.RefreshParameterList(msg.ParameterList, True)
                            'Else
                            '    mfi.RefreshParameterList(msg.ParameterList, dgr)
                            'End If

                        End If
                    End If
                Next

                'For Each mfc As MergeFieldItem In Me.CustomsCollection
                '    If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then 'YFC 20130214
                '        If mfc.FieldItemDef.TableName = bc.InternalName Then
                '            mfc.RefreshParameterList(msg.ParameterList, dgr)
                '            ''YFC 20120806
                '            'If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then
                '            '    mfi.RefreshParameterList(msg.ParameterList, True)
                '            'Else
                '            '    mfi.RefreshParameterList(msg.ParameterList, dgr)
                '            'End If

                '        End If
                '    End If
                'Next


                For Each mt As MergeTable In Me.MergeTableList
                    'If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then 'YFC 20130214
                    If mt.DataTableName = bc.InternalName Then
                        mt.RefreshParameterList(msg.ParameterList, dgr)
                        ''YFC 20120806
                        'If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then
                        '    mt.RefreshParameterList(msg.ParameterList, True)
                        'Else
                        '    mt.RefreshParameterList(msg.ParameterList, dgr)
                        'End If

                    End If
                    'End If
                Next
            Next




        End Sub

        Public Sub UpdateDataParametersForCurrentWell()
            Try
                For Each mfi As MergeFieldItem In FieldsCollection
                    If Not mfi.ParameterList Is Nothing Then
                        refreshLoadedParameters(mfi)
                    End If
                Next

                For Each mfc As MergeFieldItem In CustomsCollection
                    If Not mfc.ParameterList Is Nothing Then
                        refreshLoadedParameters(mfc)
                    End If
                Next

                For Each mt As MergeTable In MergeTableList
                    If mt.ParameterList IsNot Nothing Then
                        refreshLoadedParameters(mt)
                    End If
                Next
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Sub


        Private Sub refreshLoadedParameters(ByVal mt As MergeTable)
            'note:
            'cat adalah report category (merge table)yg ada di template
            'mt adalah report category (merge table) yg ada di document field window

            Dim cat As ReportCategory = MainWindow.Repository.CurrentWell.GetCategory(mt.DataTableName)


            'jika report category ada document field window tetapi tdk ada di template, maka
            'hapus parameter list di document window
            If cat Is Nothing Then
                mt.ParameterList.Clear()
            Else
                If cat.DatasetParameterList Is Nothing OrElse cat.DatasetParameterList.Count = 0 Then
                    'mt.ParameterList.Clear()

                    '//ARS-Task-999c
                    If mt.DataTableName <> "FormationTopsFiltered" And mt.DataTableName <> "GasSummary" Then
                        mt.ParameterList.Clear()
                    End If
                    '//end of ARS-Task-999c

                    '//ARS-20111227 remarked
                    'Else
                    ''mt.RefreshParameterList(cat.DatasetParameterList, Me.TemplateState.MainDocumentState.DGRTemplate)
                Else
                    '//ARS-20120209
                    'copy parameter dari template ke document field window
                    mt.ParameterList.Clear()

                    'copy parameter dari document field window kedalam template
                    For Each dsparam As DatasetParameter In cat.DatasetParameterList
                        mt.ParameterList.Add(dsparam)
                    Next
                End If
            End If

        End Sub

        Private Function GetStateFromField(ByVal mField As MergeField) As TableState


            If Me.TemplateState IsNot Nothing Then
                Return Aggregate ts In Me.TemplateState.DataFieldsList
                       Into FirstOrDefault(ts.ControlIdentifier = mField.ApplicationField.ID)
            Else
                Return Nothing
            End If
        End Function

        Private Function GetStateFromTable(ByVal mergeTbl As MergeTable) As TableState
            If Me.TemplateState IsNot Nothing Then
                Return Aggregate ts In Me.TemplateState.DataTablesList
                       Into FirstOrDefault(ts.ControlIdentifier = mergeTbl.DataTableID)
            Else
                Return Nothing
            End If
        End Function

        Public Sub ForceRechooseParameters(Optional ByVal isMasterDailyTemplate As Boolean = False) ', Optional ByVal typeTemplate As String = "")
            Try
                Dim currentWell = ucBaseEditor.MainWindow.Repository.CurrentWell
                Dim bViewFilteringCategory As Boolean = False
                'ucBaseEditor.MainWindow.Repository.PopulateCategories(currentWell.WellDefn, True)

                'currentWell.BuildCategoryList(ucBaseEditor.MainWindow.Repository)
                ''Coba Jangan di load ulang jika sudah ada
                If currentWell Is Nothing Then
                    currentWell.BuildCategoryList(ucBaseEditor.MainWindow.Repository)
                End If


                'ucBaseEditor.MainWindow.Repository.DataObjectList.Clear()
                'For Each cat As ReportCategory In currentWell.CategoryList
                '    If cat IsNot Nothing Then   'ARS-20121008
                '        For Each bc As BaseClass In cat.DatasetList
                '            ucBaseEditor.MainWindow.Repository.DataObjectList.Add(bc)
                '            For Each prop As BaseProperty In bc.PropertyList
                '                ucBaseEditor.MainWindow.Repository.DataObjectList.Add(prop)
                '            Next
                '        Next
                '    End If
                'Next


                Dim model As ViewModels.SelectParameters.SelectParametersViewModel
                If Me.TemplateState.MainDocumentState.DGRTemplate Then
                    model = ViewModels.SelectParameters.SelectParametersViewModel.CreateDgr(Me.TemplateState, currentWell, isMasterDailyTemplate)
                Else
                    model = ViewModels.SelectParameters.SelectParametersViewModel.Create(Me.TemplateState, currentWell)
                End If

                'If model.CategoryList Then
                If model.CategoryList.Categories.Any() Then
                    For intI As Integer = 0 To model.CategoryList.Categories.Count - 1
                        If model.CategoryList.Categories(intI).Name = "LessonLearned" Then
                            bViewFilteringCategory = True
                            Exit For
                        End If
                    Next

                    Dim window = New SelectParametersView(model) With {.Owner = ucBaseEditor.MainWindow, .WindowStartupLocation = WindowStartupLocation.CenterOwner}
                    If bViewFilteringCategory Then
                        window.gFiltering.Visibility = Visibility.Visible
                    End If

                    Mouse.OverrideCursor = Input.Cursors.Arrow 'YFC Akhir Cursor Wait

                    window.ShowDialog()

                    Mouse.OverrideCursor = Input.Cursors.Wait  'YFC Awal Cursor Wait

                    If Not window.PrimaryCategory.SelectedValue = Nothing And Not window.PrimaryCategory.SelectedValue = "00000000-0000-0000-0000-000000000000" Then
                        currentWell.WellDefn.QueryLessonLearned = "LU_Cat_Primary.""CatID"" = " & BaseClass.SqlGUID(window.PrimaryCategory.SelectedValue) & ""
                    Else
                        currentWell.WellDefn.QueryLessonLearned = Nothing
                    End If

                    If Not window.MainCategory.SelectedValue = Nothing And Not window.MainCategory.SelectedValue = "00000000-0000-0000-0000-000000000000" Then
                        currentWell.WellDefn.QueryLessonLearned += " AND LU_Cat_Main.""CatMainID"" = " & BaseClass.SqlGUID(window.MainCategory.SelectedValue) & ""
                    End If

                    If Not window.MinorCategory.SelectedValue = Nothing And Not window.MinorCategory.SelectedValue = "00000000-0000-0000-0000-000000000000" Then
                        currentWell.WellDefn.QueryLessonLearned += " AND LU_Cat_Minor.""CatMinorID"" = " & BaseClass.SqlGUID(window.MinorCategory.SelectedValue) & ""
                    End If

                    Me.ApplyParameterChoices(currentWell, Me.TemplateState)
                End If

                '//aRS-Task-999c
                'RefreshParameter()
            Catch ex As Exception
                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try

        End Sub

        Private Sub ApplyParameterChoices(ByVal well As WellObject, ByVal templateFileState As TemplateFileState)
            For Each x In From category In well.CategoryList
                          Where category.DatasetParameterList IsNot Nothing AndAlso category.DatasetParameterList.Any()
                          From dataset In category.DatasetList
                          Join tableState In Enumerable.Concat(templateFileState.DataFieldsList, templateFileState.DataTablesList)
                          On tableState.FindTableName() Equals dataset.InternalName
                          Select Category = category, TableState = tableState

                x.TableState.ParameterList = Aggregate datasetParameter In x.Category.DatasetParameterList
                                             Select New ParameterState(datasetParameter)
                                             Into ToList()




            Next
        End Sub

        Private Sub createMergeField(ByVal appField As ApplicationField)
            Dim mField = New MergeField(appField)

            Dim currentFieldItemState As TableState = Me.GetStateFromField(mField)

            If currentFieldItemState IsNot Nothing Then

                If mField.ApplicationField.ID > lastUsedMergeID Then
                    lastUsedMergeID = mField.ApplicationField.ID + 1
                End If

                Me.CreateMergeFieldHelper(mField, currentFieldItemState)

            End If
        End Sub

        Private Sub CreateMergeFieldHelper(ByVal mergeField As MergeField, ByVal currentFieldItemState As TableState)
            Debug.Assert(mergeField IsNot Nothing)
            Debug.Assert(currentFieldItemState IsNot Nothing)

            Dim isDgr = Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate


            Dim mergeFieldItem As New MergeFieldItem(mergeField.ApplicationField.ID, currentFieldItemState, isDgr)
            'at this stage need to refresh the parameters as the well or data may have changed

            'YFC 20121203
            If mergeFieldItem.FieldName = "CustomField" Then
                'YFC 20121203
                '---------------------------------------------------------------------------
                Dim addCustom = Not (Aggregate existingItem In Me.CustomsCollection
                               Into Any(existingItem.FieldId = mergeFieldItem.FieldId))

                If addCustom Then
                    Me.CustomsCollection.Add(mergeFieldItem)

                    'YFC 20121217
                    Me.customFieldList.Add(mergeFieldItem.CustomFieldTableID)

                End If
                '---------------------------------------------------------------------------
            Else
                Dim addItem = Not (Aggregate existingItem In Me.FieldsCollection
                               Into Any(existingItem.FieldId = mergeFieldItem.FieldId))

                If addItem Then
                    Me.FieldsCollection.Add(mergeFieldItem)
                End If
            End If

            'Dim addItem = Not (Aggregate existingItem In Me.FieldsCollection
            '                   Into Any(existingItem.FieldId = mergeFieldItem.FieldId))

            'If addItem Then
            '    Me.FieldsCollection.Add(mergeFieldItem)
            'End If

            mergeField.Name = String.Format("<<{0}>>", mergeFieldItem.FieldItemDef.ColumnName)
        End Sub

        'Update YFC 20120810
        Private Sub CreateDataBindings(Optional ByVal repository As DataRepository = Nothing)
            'load existing template fields
            For Each appField As ApplicationField In Me.txControl.ApplicationFields
                If appField.TypeName = "MERGEFIELD" Then
                    createMergeField(appField)
                End If
            Next

            'load fields in headers and footers
            For Each s As Section In txControl.Sections
                For Each hf As HeaderFooter In s.HeadersAndFooters
                    If Not hf.ApplicationFields Is Nothing Then
                        For Each appField As ApplicationField In hf.ApplicationFields
                            hf.Activate()
                            If appField.TypeName = "MERGEFIELD" Then
                                createMergeField(appField)
                            End If
                            hf.Deactivate()
                        Next
                    End If
                Next
            Next

            'load fields in textFrames
            For Each t As TextFrame In txControl.TextFrames
                If Not t.ApplicationFields Is Nothing Then
                    For Each appField As ApplicationField In t.ApplicationFields
                        If appField.TypeName = "MERGEFIELD" Then
                            createMergeField(appField)
                        End If
                    Next
                End If
            Next

            For Each s As Section In txControl.Sections
                For Each hf As HeaderFooter In s.HeadersAndFooters
                    If Not hf Is Nothing Then
                        hf.Activate()
                        createMergeTables()
                        hf.Deactivate()
                    End If
                Next
            Next

            'load mergeTables for a each document target
            'Update YFC 20120810
            createMergeTables(repository)

            'set the textfieldid
            For Each tf As TextField In txControl.TextFields
                If tf.ID > lastUsedMergeID Then
                    lastUsedMergeID = tf.ID + 1
                End If
            Next


        End Sub

        'Update YFC 20120810
        Private Sub createMergeTables(Optional ByVal repository As DataRepository = Nothing)
            Dim isDgr = Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate



            If Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.DataTablesList IsNot Nothing Then
                For Each tblStateOuter As TableState In Me.TemplateState.DataTablesList
                    Dim tblState = tblStateOuter


                    If Not (Aggregate mtbl In Me.MergeTableList
                            Where mtbl.DataTableID = tblState.ControlIdentifier
                            Into Any()) Then
                        Dim mt As MergeTable = New MergeTable(tblState, isDgr, repository)

                        'Dim cat As ReportCategory = MainWindow.Repository.CurrentWell.GetCategory(mt.DataTableName)
                        'If cat.DatasetParameterList Is Nothing OrElse cat.DatasetParameterList.Count = 0 Then
                        '    If mt.DataTableName <> "FormationTopsFiltered" And mt.DataTableName <> "GasSummary" Then
                        '        mt.ParameterList.Clear()
                        '    End If
                        'End If
                        'refreshLoadedParameters(mt) 'YFC

                        'YFC 20120530
                        RefreshParameterTemplateWithTemplateLoad(mt)
                        MergeTableList.Add(mt)
                        AddHandler mt.PropertyChanged, AddressOf HandleMergeTablePropertyChanged '//ARS-Task-999

                    End If

                    If tblState.ControlIdentifier > lastUsedDocumentID Then
                        lastUsedDocumentID = tblState.ControlIdentifier + 1
                    End If
                Next
            End If

            'apply table state

            For Each mt As MergeTable In Me.MergeTableList
                mt.CurrentTableDefinitionState = MergeTable.TableDefinitionState.Data

                Dim tbl As Table = txControl.Tables.GetItem(mt.DataTableID)
                If tbl IsNot Nothing Then
                    If Not mt.IsRepeatingTable Then
                        mt.SetTableDefinitionState(tbl)
                        'Add YFC 20120913
                        'Type = 3 adalah type chart
                    ElseIf mt.TableType = 3 Then
                        mt.CurrentTableDefinitionState = MergeTable.TableDefinitionState.Definition
                    ElseIf mt.GroupFieldList IsNot Nothing AndAlso Aggregate mfi In mt.GroupFieldList
                                                                   Select tx = txControl.TextFields.GetItem(mfi.FieldId)
                                                                   Where tx IsNot Nothing
                                                                   Select text = tx.Text
                                                                   Into Any(text.StartsWith("<<")) Then

                        mt.CurrentTableDefinitionState = MergeTable.TableDefinitionState.Definition
                    End If
                End If
            Next

        End Sub

        'YFC 20120530
        Public Sub RefreshParameterTemplateWithTemplateLoad(ByVal mergeTable As MergeTable)
            'Add YFC 
            'Merubah internalname dari kalimat 'Crosstab' menjadi 'CrossTab'
            '-----------------------------------------------------------------------------------------------------------------------
            If Microsoft.VisualBasic.Right(mergeTable.DataTableName, 8) = "Crosstab" Then
                mergeTable.DataTableName = Mid(mergeTable.DataTableName, 1, Len(mergeTable.DataTableName) - 8) & "CrossTab"
            End If
            '-----------------------------------------------------------------------------------------------------------------------

            'If currentWell Is Nothing Then
            '    currentWell.BuildCategoryList(ucBaseEditor.MainWindow.Repository)
            'End If

            'Dim wellObject As WellObject = Nothing
            '_WellObjectCache.TryGetValue(Me.MainWindow.Repository.CurrentHoleId, wellObject)


            'ucBaseEditor.MainWindow.Repository.

            Dim cat As ReportCategory = MainWindow.Repository.CurrentWell.GetCategory(mergeTable.DataTableName)
            Dim intIndex As Integer
            Dim intIndexCount As Integer

            If cat Is Nothing Then
                mergeTable.ParameterList.Clear()
            Else
                If cat.DatasetParameterList Is Nothing OrElse cat.DatasetParameterList.Count = 0 Then
                    'YFC 20130316
                    If mergeTable.DataTableName <> "FormationTopsFiltered" And mergeTable.DataTableName <> "GasSummary" Then 'And mergeTable.DataTableName <> "LinkedDocuments" Then
                        '--YFC 20120814
                        If Not mergeTable.ParameterList Is Nothing Then
                            mergeTable.ParameterList.Clear()
                            mergeTable.DisplayParameters = False
                        End If
                        'mergeTable.ParameterList.Clear()
                        'mergeTable.DisplayParameters = False
                    End If
                Else
                    mergeTable.ParameterList.Clear()

                    For Each sTableState In Me.TemplateState.DataTablesList
                        If sTableState.ControlIdentifier = mergeTable.DataTableID Then
                            intIndex = 0
                            'If cat.DatasetParameterList.Count < sTableState.ParameterList.Count Then
                            '    Dim intCountAdd As Integer = 0
                            '    Dim index As Integer = cat.DatasetParameterList.Count
                            '    intCountAdd = sTableState.ParameterList.Count - cat.DatasetParameterList.Count
                            '    For intI As Integer = 0 To intCountAdd - 1
                            '        cat.DatasetParameterList.Add(New DatasetParameter(sTableState.ParameterList(index).ParameterKey, sTableState.ParameterList(index).ParameterDescription, sTableState.ParameterList(index).Include))
                            '        index += 1
                            '    Next
                            'End If

                            intIndexCount = cat.DatasetParameterList.Count - 1
                            For Each sParam1 In sTableState.ParameterList
                                If intIndexCount >= intIndex Then
                                    cat.DatasetParameterList(intIndex).Include = sParam1.Include
                                    mergeTable.ParameterList.Add(New DatasetParameter(cat.DatasetParameterList(intIndex).ParameterKey, cat.DatasetParameterList(intIndex).ParameterDescription, cat.DatasetParameterList(intIndex).Include))
                                End If
                                intIndex += 1
                            Next
                            mergeTable.DisplayParameters = True
                            Exit For
                        End If
                    Next
                End If
            End If
        End Sub

        'YFC 20120530
        Public Sub RefreshParameterGetParameterCurrent(ByVal mergeTable As MergeTable, ByRef mergeTableHasil As MergeTable)
            Dim cat As ReportCategory = MainWindow.Repository.CurrentWell.GetCategory(mergeTable.DataTableName)
            Dim intIndex As Integer

            If cat Is Nothing Then
                mergeTable.ParameterList.Clear()
            Else
                mergeTable.ParameterList.Clear()

                For Each sTableState In Me.TemplateState.DataTablesList
                    If sTableState.ControlIdentifier = mergeTable.DataTableID Then
                        intIndex = 0
                        For Each sParam1 In cat.DatasetList(0).DatasetParameterList
                            mergeTable.ParameterList.Add(New DatasetParameter(cat.DatasetList(0).DatasetParameterList(intIndex).ParameterKey, cat.DatasetList(0).DatasetParameterList(intIndex).ParameterDescription, cat.DatasetList(0).DatasetParameterList(intIndex).Include))
                            intIndex += 1
                        Next
                        mergeTable.DisplayParameters = True
                    End If
                Next
                mergeTableHasil = mergeTable
            End If
        End Sub

        Public Sub RefreshParameter()
            For Each mergeTable In From mt In Me.MergeTableList
                                   Where mt.CurrentTableDefinitionState = TextUtility.MergeTable.TableDefinitionState.Definition


                'YFC 20120530
                RefreshParameterTemplateWithTemplateLoad(mergeTable)

                'diremark oleh yadi 20120530
                useSelectedDatasetForMerge(mergeTable)
            Next
        End Sub

        Public Sub Close()
            'MergeTableList.Clear()
            '//ARS-Task-999b
            MainWindow.FieldExplorer.FieldList.Fields.Clear()
            MainWindow.FieldExplorer.TableList.Tables.Clear()
            MainWindow.FieldExplorer.CustomFieldList.CustomFields.Clear()
        End Sub

        Public Sub ExportToPDF()

            Me.txControl.Save(TXTextControl.StreamType.AdobePDF) '  .AdobePDF)
        End Sub



        Public Sub Locate(ByVal fieldID As Integer)
            'Check if a merge field first, if not then check if its a text field
            Dim field As ApplicationField = GetMergeFieldByID(fieldID)
            If Not field Is Nothing Then
                'field.ScrollTo()
                'Update YFC 20141217
                'Di scroll dan terselected
                txControl.Focus()
                field.ScrollTo()
                txControl.Selection.Start = field.Start - 1
                txControl.Selection.Length = field.Length
                
            Else
                Dim tf As TextField = txControl.TextFields.GetItem(fieldID)
                If Not tf Is Nothing Then
                    tf.ScrollTo()

                End If


            End If
        End Sub


        Private Function GetMergeFieldByID(ByVal id As Integer) As ApplicationField
            Dim appF As ApplicationField = Me.txControl.ApplicationFields.GetItem(id)
            If Not appF Is Nothing Then
                Return appF
            End If


            'check headers
            For Each s As Section In txControl.Sections
                For Each hf As HeaderFooter In s.HeadersAndFooters
                    If Not hf.ApplicationFields Is Nothing Then
                        appF = hf.ApplicationFields.GetItem(id)
                        If Not appF Is Nothing Then
                            hf.Activate()
                            Return appF
                        End If
                    End If
                Next
            Next

            'check text frames
            For Each t As TextFrame In txControl.TextFrames
                If Not t.ApplicationFields Is Nothing Then
                    appF = t.ApplicationFields.GetItem(id)
                    If Not appF Is Nothing Then
                        Return appF
                    End If

                End If
            Next

            Return Nothing


        End Function


        Public Sub DeleteMergeField(ByVal field As MergeFieldItem)

            Dim Removed As Boolean = False
            'check for text fields first
            'if not removed then check for a textfield
            If Not Removed Then
                Dim tf As TextField = txControl.TextFields.GetItem(field.FieldId)
                If Not tf Is Nothing Then
                    Removed = txControl.TextFields.Remove(tf)
                    If Removed Then
                        For Each mt As MergeTable In Me.MergeTableList
                            If Not mt.GroupFieldList Is Nothing Then
                                If mt.GroupFieldList.Contains(field) Then
                                    mt.GroupFieldList.Remove(field)

                                    Exit For
                                End If
                            End If
                        Next

                    End If
                    Exit Sub
                End If

            End If

            Dim appF As ApplicationField
            If Not Removed Then
                appF = Me.txControl.ApplicationFields.GetItem(field.FieldId)
                If Not appF Is Nothing Then
                    Removed = Me.txControl.ApplicationFields.Remove(appF)
                End If
            End If

            If Not Removed Then
                'check headers
                For Each s As Section In txControl.Sections
                    For Each hf As HeaderFooter In s.HeadersAndFooters
                        If Not hf.ApplicationFields Is Nothing Then
                            appF = hf.ApplicationFields.GetItem(field.FieldId)
                            If Not appF Is Nothing Then
                                hf.Activate()
                                Removed = hf.ApplicationFields.Remove(appF)
                                hf.Deactivate()
                                Exit For
                            End If

                        End If
                    Next
                Next
            End If

            If Not Removed Then
                For Each t As TextFrame In txControl.TextFrames
                    If Not t.ApplicationFields Is Nothing Then
                        appF = t.ApplicationFields.GetItem(field.FieldId)

                        For Each appField As ApplicationField In t.ApplicationFields
                            Dim mField = New MergeField(appField)
                            If Not appF Is Nothing Then
                                Removed = t.ApplicationFields.Remove(appF)
                                Exit For
                            End If
                        Next
                    End If
                Next
            End If

            If Removed Then
                TemplateState.RemoveDataField(field.FieldId)
                Me.FieldsCollection.Remove(field)
                If field.FieldName = "CustomField" Then
                    Me.CustomsCollection.Remove(field)
                End If
            End If



        End Sub

        Public Sub DeleteTable(ByVal tbl As MergeTable)
            Dim fieldID As Integer = tbl.DataTableID + 91

            txControl.Tables.Remove(tbl.DataTableID)
            TemplateState.RemoveDataTable(tbl.DataTableID)
            Me.MergeTableList.Remove(tbl)

            'Add YFC 20120717
            If tbl.TableType = MergeTableType.Chart Then
                Dim tf As TextField = txControl.TextFields.GetItem(fieldID)
                If Not tf Is Nothing Then
                    txControl.TextFields.Remove(tf)
                End If
            End If

            RemoveHandler tbl.PropertyChanged, AddressOf HandleMergeTablePropertyChanged '//ARS-Task-999
        End Sub

        Public Sub GroupTable()

            txControl.AllowUndo = False

            'lastUsedDocumentID += 1
            lastUsedDocumentID = Wrapper.FindUnusedTableID(Me.txControl)    '//ARS-20111115

            txControl.Focus()
            'Determine if a Header row is to be created
            Dim tblAdded As Boolean = False
            'add parent table
            tblAdded = Me.txControl.Tables.Add(1, 1, lastUsedDocumentID)

            'Add child table
            Dim parentTable As TXTextControl.Table = txControl.Tables.GetItem(lastUsedDocumentID)
            'lastUsedDocumentID += 1
            lastUsedDocumentID = Wrapper.FindUnusedTableID(Me.txControl)    '//ARS-20111115
            txControl.Selection.Start = parentTable.Cells.GetItem(1, 1).Start - 1
            tblAdded = txControl.Tables.Add(2, 3, lastUsedDocumentID)

            Exit Sub


            ''Dim rowData() As Byte = Nothing

            ''txControl.Selection.Save(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)

            ' ''3.load into the tempControl
            ''txTempControl.Selection.Length = 0
            ''txTempControl.Load(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)

            ''For Each dt As DocumentTarget In txTempControl.DocumentTargets
            ''    dt.Deleteable = True
            ''    Me.txControl.DocumentTargets.Remove(dt)
            ''Next

            ''For Each tbl As Table In txTempControl.Tables
            ''    txControl.Tables.Remove(tbl.ID)
            ''Next

            ' ''insert a parent table
            ' ''lastUsedDocumentID += 1
            ''lastUsedDocumentID = Wrapper.FindUnusedTableID(Me.txControl)    '//ARS-20111115
            ''tblAdded = Me.txControl.Tables.Add(1, 1, lastUsedDocumentID)
            ''parentTable.Cells.GetItem(1, 1).Select()

            ''txTempControl.SelectAll()
            ''txTempControl.Save(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)

            ''txControl.Selection.Start = parentTable.Cells.GetItem(1, 1).Start - 1
            ''txControl.Selection.Length = 0

            ''txControl.Load(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)

            ''txControl.AllowUndo = True


        End Sub

        Private Merging As Boolean = False

        'Private Shared startingInputPositionLocation As System.Drawing.Point         '= txControl.InputPosition.Location

        Private Sub RemoveExtraLine(ByVal firstSelectionStart As Integer, ByVal appField As ApplicationField)
            Dim appF As ApplicationField
            appF = txControl.ApplicationFields.GetItem(appField.ID)
            If Not appF Is Nothing Then
                txControl.ApplicationFields.Remove(appF)
            End If

            txControl.Selection.Start = firstSelectionStart - 1
            Dim objLine As TXTextControl.Line
            objLine = txControl.Lines.GetItem(firstSelectionStart - 1)
            txControl.Selection.Length = objLine.Length

            txControl.Clear()
            txControl.Selection.Text = ""
        End Sub

        '------------------------------------------------------------------------------------------------------------------------------------
        'Add YFC 20130701
        '------------------------------------------------------------------------------------------------------------------------------------
        Dim customFieldList As List(Of Integer) = New List(Of Integer)

        Public Event DropdownErrorMessage(ByVal sender As Object, ByVal message As String)
        Protected Sub NotifyDropdownErrorMessage(ByVal message As String)
            RaiseEvent DropdownErrorMessage(Me, message)
        End Sub

        Private Sub addCustomFieldTableList(ByVal tableId As Integer)
            customFieldList.Add(tableId)
        End Sub

        Public Sub clearCustomFieldTableListPublish(ByVal tableID As Integer)
            Dim tbl As TXTextControl.Table = txControl.Tables.GetItem(tableID)
            If tbl IsNot Nothing Then
                Tables.RemoveTable(txControl, tbl)
                tbl = Nothing
            End If
            customFieldList.Remove(tableID)
        End Sub

        Private Sub clearCustomFieldTableList(ByVal blnIsCheckedCustomField As Boolean, ByVal tableID As Integer)
            Dim tbl As TXTextControl.Table = txControl.Tables.GetItem(tableID)
            If tbl IsNot Nothing Then
                If blnIsCheckedCustomField Then
                    Tables.RemoveTable(txControl, tbl)
                    customFieldList.Remove(tableID)
                    tbl = Nothing
                End If
            End If
        End Sub

        'Add YFC20230905 ==== Company Logo =================================
        Private Sub GetCaptureImage(Optional ByVal bFTIR As Boolean = False, Optional ByVal bStart As Integer = -1, Optional ByVal bCompanyLogo As Boolean = False)
            Dim arrCF As TXTextControl.ClipboardFormat() = Nothing
            Dim txImage As System.Drawing.Image = Nothing
            Dim txImages As TXTextControl.Image = Nothing
            Dim data As System.Windows.Forms.IDataObject = Nothing
            Dim systype As System.Type = Nothing
            Dim bmp As System.Drawing.Bitmap = Nothing

            arrCF = txControl.GetClipboardFormats()

            If arrCF.Length = 1 Then
                data = System.Windows.Forms.Clipboard.GetDataObject()
                txImage = data.GetData(System.Windows.Forms.DataFormats.Bitmap, True)
            End If

            'Dim txImages As TXTextControl.Image = New TXTextControl.Image(txImage)
            ''Dim txImages As TXTextControl.Image = New TXTextControl.Image(bmp)

            If Not bFTIR Then
                txImages = New TXTextControl.Image(txImage)

                txImages.HorizontalScaling = 49
                txImages.VerticalScaling = 49

                'Dim point As System.Drawing.Point = New System.Drawing.Point()
                'If bCompanyLogo = True Then
                '    point.X = txControl.InputPosition.Location.X - 2746
                '    point.Y = txControl.InputPosition.Location.Y - 1712
                '    txImages.Location = point
                'Else
                '    point.X = 0
                '    point.Y = 0
                '    txImages.Location = point
                'End If
            Else
                bmp = New System.Drawing.Bitmap(txImage)
                bmp.SetResolution(96, 96)

                txImages = New TXTextControl.Image(bmp)
                Dim heightImage As Integer = txImage.Height
                Dim height As Integer = 1122.5

                Dim count As Integer = Convert.ToInt32(heightImage / height)
                If (Mid(txControl.Text.Trim, 1, 2) <> "<<") Then
                    count = count + 1
                End If

                If count > 1 Then
                    For intI As Integer = 0 To count - 1
                        txControl.Focus()
                        InsertSectionBreak(SectionBreakType.SectionBreakAtNewPage)
                    Next
                End If

                'txImages.HorizontalScaling = 100
                'txImages.VerticalScaling = 100
            End If

            'Dim heightImage As Integer = txImage.Height

            'For intI As Integer = 0 To 10
            '    txControl.Selection.Text = txControl.Text & vbCrLf
            'Next

            'txControl.Images.Add(txImages, bStart)

            ''txImages.HorizontalScaling = 55
            ''txImages.VerticalScaling = 100

            ''Jika CustomField Company Logo Di Set sesuai dengan posisi sesuai design
            'If (Mid(txControl.Text.Trim, 1, 2) = "<<") Then
            '    txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Center, 0, ImageInsertionMode.DisplaceCompleteLines)
            'Else
            '    txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Center, bStart, ImageInsertionMode.DisplaceCompleteLines)
            'End If



            If bCompanyLogo = True Then
                If (Mid(txControl.Text.Trim, 1, 2) = "<<") Then
                    txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Left, 0, ImageInsertionMode.DisplaceCompleteLines)
                Else
                    txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Left, bStart, ImageInsertionMode.DisplaceCompleteLines)
                End If
            Else
                If (Mid(txControl.Text.Trim, 1, 2) = "<<") Then
                    txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Center, 0, ImageInsertionMode.DisplaceCompleteLines)
                Else
                    txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Center, bStart, ImageInsertionMode.DisplaceCompleteLines)
                End If
            End If

            ''YFC 20150218 -- Default Image Mode Top and Bottom

        End Sub

        Private Sub CopyGrafikToTable(ByVal mField As MergeField, ByRef iTableId As Integer, Optional ByVal bFTIR As Boolean = False, Optional ByVal bCompanyLogo As Boolean = False)
            Dim intLength As Integer = Len(mField.Name)
            Dim firstSelectionStart As Integer = txControl.Selection.Start



            txControl.InputPosition = New TXTextControl.InputPosition(mField.Start + intLength)
            txControl.Selection.Length = 1
            If txControl.Selection.Length = 0 Then
                txControl.Selection.Start -= 1
                txControl.Selection.Length = 1
                If txControl.Selection.Text = ">" Then
                    txControl.Selection.Start += 1

                    txControl.Selection.Length = 0
                    txControl.Selection.Text = vbNewLine
                Else
                    txControl.Selection.Start += 1

                    txControl.Selection.Length = 0
                End If
            Else
                If txControl.Selection.Text <> vbNewLine Then
                    txControl.Selection.Length = 0
                    txControl.Selection.Text = vbNewLine
                Else
                    txControl.Selection.Length = 0
                End If
            End If

            'txControl.Focus()
            'txControl.Paste()





            'Dim txImage As TXTextControl.Image = New TXTextControl.Image(CType(txControl.Paste(), System.Drawing.Image))

            'txControl.GetClipboardFormats()

            'Dim image As System.Drawing.Image
            'image.Clone = txControl.Paste()
            'Dim txImage As TXTextControl.Image = New TXTextControl.Image(txControl.Paste)

            'txImage.


            txControl.Focus()
            GetCaptureImage(bFTIR, txControl.Selection.Start - 1, bCompanyLogo)

            'Dim tblCreated As Boolean = InsertUserTable(1, 1) ', mField.ID)
            'If tblCreated Then
            '    Dim tbl As TXTextControl.Table = txControl.Tables.GetItem(lastUsedDocumentID)

            '    If tbl IsNot Nothing Then
            '        iTableId = lastUsedDocumentID
            '        addCustomFieldTableList(lastUsedDocumentID) ' mField.ID)
            '        txControl.Selection.Start = tbl.Cells.GetItem(1, 1).Start - 1

            '        txControl.Focus()
            '        GetCaptureImage(bFTIR, txControl.Selection.Start)
            '        ''txControl.Paste(ClipboardFormat.Image)

            '    End If
            'End If
        End Sub
        'Add YFC20230905 ==== Company Logo =================================

        'Remark Tanpa Company Logo===================
        'Private Sub GetCaptureImage(Optional ByVal bFTIR As Boolean = False, Optional ByVal bStart As Integer = -1)
        '    Dim arrCF As TXTextControl.ClipboardFormat() = Nothing
        '    Dim txImage As System.Drawing.Image = Nothing
        '    Dim txImages As TXTextControl.Image = Nothing
        '    Dim data As System.Windows.Forms.IDataObject = Nothing
        '    Dim systype As System.Type = Nothing
        '    Dim bmp As System.Drawing.Bitmap = Nothing

        '    arrCF = txControl.GetClipboardFormats()

        '    If arrCF.Length = 1 Then
        '        data = System.Windows.Forms.Clipboard.GetDataObject()
        '        txImage = data.GetData(System.Windows.Forms.DataFormats.Bitmap, True)
        '    End If

        '    'Dim txImages As TXTextControl.Image = New TXTextControl.Image(txImage)
        '    ''Dim txImages As TXTextControl.Image = New TXTextControl.Image(bmp)

        '    If Not bFTIR Then
        '        txImages = New TXTextControl.Image(txImage)

        '        txImages.HorizontalScaling = 49
        '        txImages.VerticalScaling = 49
        '    Else
        '        bmp = New System.Drawing.Bitmap(txImage)
        '        bmp.SetResolution(96, 96)

        '        txImages = New TXTextControl.Image(bmp)
        '        Dim heightImage As Integer = txImage.Height
        '        Dim height As Integer = 1122.5

        '        Dim count As Integer = Convert.ToInt32(heightImage / height)
        '        If (Mid(txControl.Text.Trim, 1, 2) <> "<<") Then
        '            count = count + 1
        '        End If

        '        If count > 1 Then
        '            For intI As Integer = 0 To count - 1
        '                txControl.Focus()
        '                InsertSectionBreak(SectionBreakType.SectionBreakAtNewPage)
        '            Next
        '        End If

        '        'txImages.HorizontalScaling = 100
        '        'txImages.VerticalScaling = 100
        '    End If

        '    'Dim heightImage As Integer = txImage.Height

        '    'For intI As Integer = 0 To 10
        '    '    txControl.Selection.Text = txControl.Text & vbCrLf
        '    'Next

        '    'txControl.Images.Add(txImages, bStart)

        '    ''txImages.HorizontalScaling = 55
        '    ''txImages.VerticalScaling = 100
        '    If (Mid(txControl.Text.Trim, 1, 2) = "<<") Then
        '        txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Center, 0, ImageInsertionMode.DisplaceCompleteLines)
        '    Else
        '        txControl.Images.Add(txImages, TXTextControl.HorizontalAlignment.Center, bStart, ImageInsertionMode.DisplaceCompleteLines)
        '    End If
        '    ''YFC 20150218 -- Default Image Mode Top and Bottom

        'End Sub
        
        'Private Sub CopyGrafikToTable(ByVal mField As MergeField, ByRef iTableId As Integer, Optional ByVal bFTIR As Boolean = False)
        '    Dim intLength As Integer = Len(mField.Name)
        '    Dim firstSelectionStart As Integer = txControl.Selection.Start

        '    txControl.InputPosition = New TXTextControl.InputPosition(mField.Start + intLength)
        '    txControl.Selection.Length = 1
        '    If txControl.Selection.Length = 0 Then
        '        txControl.Selection.Start -= 1
        '        txControl.Selection.Length = 1
        '        If txControl.Selection.Text = ">" Then
        '            txControl.Selection.Start += 1

        '            txControl.Selection.Length = 0
        '            txControl.Selection.Text = vbNewLine
        '        Else
        '            txControl.Selection.Start += 1

        '            txControl.Selection.Length = 0
        '        End If
        '    Else
        '        If txControl.Selection.Text <> vbNewLine Then
        '            txControl.Selection.Length = 0
        '            txControl.Selection.Text = vbNewLine
        '        Else
        '            txControl.Selection.Length = 0
        '        End If
        '    End If

        '    'txControl.Focus()
        '    'txControl.Paste()





        '    'Dim txImage As TXTextControl.Image = New TXTextControl.Image(CType(txControl.Paste(), System.Drawing.Image))

        '    'txControl.GetClipboardFormats()

        '    'Dim image As System.Drawing.Image
        '    'image.Clone = txControl.Paste()
        '    'Dim txImage As TXTextControl.Image = New TXTextControl.Image(txControl.Paste)

        '    'txImage.


        '    txControl.Focus()
        '    GetCaptureImage(bFTIR, txControl.Selection.Start - 1)

        '    'Dim tblCreated As Boolean = InsertUserTable(1, 1) ', mField.ID)
        '    'If tblCreated Then
        '    '    Dim tbl As TXTextControl.Table = txControl.Tables.GetItem(lastUsedDocumentID)

        '    '    If tbl IsNot Nothing Then
        '    '        iTableId = lastUsedDocumentID
        '    '        addCustomFieldTableList(lastUsedDocumentID) ' mField.ID)
        '    '        txControl.Selection.Start = tbl.Cells.GetItem(1, 1).Start - 1

        '    '        txControl.Focus()
        '    '        GetCaptureImage(bFTIR, txControl.Selection.Start)
        '    '        ''txControl.Paste(ClipboardFormat.Image)

        '    '    End If
        '    'End If
        'End Sub
        'Remark Tanpa Company Logo===================

        Private Function GetFtirControlAssembly() As Assembly
            Dim assemblyPath As String
            assemblyPath = AppDomain.CurrentDomain.BaseDirectory
            assemblyPath = System.IO.Path.Combine(assemblyPath, "FtirControl.dll")
            Dim ftirAssembly As Assembly = Assembly.LoadFrom(assemblyPath)
            Return ftirAssembly
        End Function

        Private Function GetFtirControlObject(ByVal objectName As String, ByVal ParamArray parameter As Object()) As Object
            Dim ftirAssembly As Assembly = GetFtirControlAssembly()
            Dim t As Type = ftirAssembly.GetType(String.Format("{0}.{1}", "RWeb.Modules.FTiR.FtirControl", objectName))
            Return Activator.CreateInstance(t, parameter)
        End Function

        Private Function deserializeViewAttributes(ByVal xml As String, ByVal targetType As Type) As IViewAttribute
            Dim xml_serializer As New System.Xml.Serialization.XmlSerializer(targetType)
            Dim string_reader As New StringReader(xml)
            Dim va As IViewAttribute = DirectCast(xml_serializer.Deserialize(string_reader), IViewAttribute)
            string_reader.Close()
            Return va
        End Function

        'Private Function RefreshProperty(ByVal viewID As String, ByVal wellName As String, ByRef plot As CTCOrganicsChartPlot) As CTCOrganicsChartPlot
        '    If viewID IsNot String.Empty Then
        '        Dim objWellObject As WellObject = New WellObject()
        '        'Dim dt As DataTable = objWellObject.getViewAllXML(ucBaseEditor.MainWindow.Repository.dbConnectionString, viewID)

        '        'If dt.Rows.Count > 0 Then
        '        '    Dim m_viewAttributes As IViewAttribute = Nothing
        '        '    Dim strAttribute As String = dt.Rows(0)("XML")
        '        '    'Dim dtTable As DataTable = New DataTable()

        '        '    m_viewAttributes = deserializeViewAttributes(strAttribute, GetType(FtirViewAttribute))

        '        '    Dim ftir As FtirViewAttribute = CType(m_viewAttributes, FtirViewAttribute)
        '        '    With ftir
        '        '        plot.HideAlkane = Not .Organics_Alkane
        '        '        plot.HideAromatics = Not .Organics_Aromatic

        '        '        plot.PlotCutting = .Plot_Cutting
        '        '        plot.PlotRSWC = .Plot_RSWC
        '        '        plot.PlotPSWC = .Plot_PSWC
        '        '        plot.PlotCoring = .Plot_Coring
        '        '        plot.PlotOther = .Plot_Other

        '        '        plot.SourceCutting = .Source_Cutting
        '        '        plot.SourceRSWC = .Source_RSWC
        '        '        plot.SourcePSWC = .Source_PSWC
        '        '        plot.SourceCoring = .Source_Coring
        '        '        plot.SourceOther = .Source_Other

        '        '        plot.ListKey = .RowFilter
        '        '        plot.PlotType = .PlotType
        '        '        plot.Interval = 9.144

        '        '    End With

        '        plot.ViewId = viewID
        '        plot.ConnectionString = ucBaseEditor.MainWindow.Repository.dbConnectionString

        '        'Dim dtView As DataTable = objWellObject.getView(ucBaseEditor.MainWindow.Repository.dbConnectionString, viewID)
        '        'If dtView.Rows.Count > 0 Then
        '        '    plot.ChartLabelCaption = dtView.Rows(0)("Descr")
        '        'End If

        '        Dim dtPlot As DataTable = objWellObject.getViewPlot(ucBaseEditor.MainWindow.Repository.dbConnectionString, viewID)
        '        If dtPlot.Rows.Count > 0 Then
        '            'Dim newValue As Double
        '            plot.ShowInterceptDepth = dtPlot.Rows(0)("ShowInterceptDepth")
        '            plot.ShowInterceptPoint = dtPlot.Rows(0)("ShowInterceptPoints")

        '            plot.ChartBackground = CInt(dtPlot.Rows(0)("ChartBackground"))
        '            plot.ChartAllowConfiguration = True
        '            plot.ShowChartLabel = dtPlot.Rows(0)("ShowChartLabel")
        '            'plot.ChartLabelCaption = dtPlot.Rows(0)("ChartLabel")
        '            Dim dtChartLabelFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("ChartLabelFontID").ToString())
        '            If dtChartLabelFonts.Rows.Count > 0 Then
        '                plot.ChartLabelBold = dtChartLabelFonts.Rows(0)("IsBold")
        '                plot.ChartLabelItalic = dtChartLabelFonts.Rows(0)("IsItalic")
        '                plot.ChartLabelStrikethru = dtChartLabelFonts.Rows(0)("IsStrikethru")
        '                plot.ChartLabelUnderline = dtChartLabelFonts.Rows(0)("IsUnderline")
        '                plot.ChartLabelFontName = dtChartLabelFonts.Rows(0)("FontName")
        '                plot.ChartLabelSize = dtChartLabelFonts.Rows(0)("FontSize")
        '                plot.ChartLabelColor = CInt(dtChartLabelFonts.Rows(0)("FontColor"))
        '            End If



        '            plot.LabelBackColor = CInt(dtPlot.Rows(0)("LabelBackground"))
        '            plot.LabelBorderColor = CInt(dtPlot.Rows(0)("LabelBorder"))
        '            plot.LabelOffsetX = CDbl(dtPlot.Rows(0)("LabelOffsetX"))
        '            plot.LabelOffsetY = CDbl(dtPlot.Rows(0)("LabelOffsetY"))
        '            plot.LabelHAlign = CInt(dtPlot.Rows(0)("LabelHAlign"))
        '            plot.LabelVAlign = CInt(dtPlot.Rows(0)("LabelVAlign"))
        '            plot.ShowLabel = dtPlot.Rows(0)("ShowLabel")



        '            plot.TextCaption = dtPlot.Rows(0)("LabelText")
        '            plot.TextMask = CInt(dtPlot.Rows(0)("LabelTextMask"))
        '            Dim dtTextFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LabelTextFontID").ToString())
        '            If dtTextFonts.Rows.Count > 0 Then
        '                plot.TextBold = dtTextFonts.Rows(0)("IsBold")
        '                plot.TextItalic = dtTextFonts.Rows(0)("IsItalic")
        '                plot.TextStrikethru = dtTextFonts.Rows(0)("IsStrikethru")
        '                plot.TextUnderline = dtTextFonts.Rows(0)("IsUnderline")
        '                plot.TextFontName = dtTextFonts.Rows(0)("FontName")
        '                plot.TextSize = dtTextFonts.Rows(0)("FontSize")
        '                plot.TextColor = CInt(dtTextFonts.Rows(0)("FontColor"))
        '            End If


        '            plot.TitleCaption = dtPlot.Rows(0)("LabelTitle")
        '            plot.TitleMask = CInt(dtPlot.Rows(0)("LabelTitleMask"))
        '            Dim dtTitleFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LabelTitleFontID").ToString())
        '            If dtTitleFonts.Rows.Count > 0 Then
        '                plot.TitleBold = dtTitleFonts.Rows(0)("IsBold")
        '                plot.TitleItalic = dtTitleFonts.Rows(0)("IsItalic")
        '                plot.TitleStrikethru = dtTitleFonts.Rows(0)("IsStrikethru")
        '                plot.TitleUnderline = dtTitleFonts.Rows(0)("IsUnderline")
        '                plot.TitleFontName = dtTitleFonts.Rows(0)("FontName")
        '                plot.TitleSize = dtTitleFonts.Rows(0)("FontSize")
        '                plot.TitleColor = CInt(dtTitleFonts.Rows(0)("FontColor"))
        '            End If


        '            plot.SubTitleCaption = dtPlot.Rows(0)("LabelSubTitle")
        '            plot.SubTitleMask = CInt(dtPlot.Rows(0)("LabelSubTitleMask"))
        '            Dim dtSubTitleFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LabelSubTitleFontID").ToString())
        '            If dtSubTitleFonts.Rows.Count > 0 Then
        '                plot.SubTitleBold = dtSubTitleFonts.Rows(0)("IsBold")
        '                plot.SubTitleItalic = dtSubTitleFonts.Rows(0)("IsItalic")
        '                plot.SubTitleStrikethru = dtSubTitleFonts.Rows(0)("IsStrikethru")
        '                plot.SubTitleUnderline = dtSubTitleFonts.Rows(0)("IsUnderline")
        '                plot.SubTitleFontName = dtSubTitleFonts.Rows(0)("FontName")
        '                plot.SubTitleSize = dtSubTitleFonts.Rows(0)("FontSize")
        '                plot.SubTitleColor = CInt(dtSubTitleFonts.Rows(0)("FontColor"))
        '            End If

        '            plot.LegendBackColor = CInt(dtPlot.Rows(0)("LegendBackground"))
        '            plot.LegendBorderColor = CInt(dtPlot.Rows(0)("LegendBorderColor"))
        '            plot.ShowLegend = dtPlot.Rows(0)("ShowLegend")
        '            plot.LegendOffsetX = CDbl(dtPlot.Rows(0)("LegendOffsetX"))
        '            plot.LegendOffsetY = CDbl(dtPlot.Rows(0)("LegendOffsetY"))
        '            plot.LegendHAlign = CInt(dtPlot.Rows(0)("LegendHAlign"))
        '            plot.LegendVAlign = CInt(dtPlot.Rows(0)("LegendVAlign"))


        '            Dim dtLegendFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LegendFontID").ToString())
        '            If dtLegendFonts.Rows.Count > 0 Then
        '                plot.LegendBold = dtLegendFonts.Rows(0)("IsBold")
        '                plot.LegendItalic = dtLegendFonts.Rows(0)("IsItalic")
        '                plot.LegendStrikethru = dtLegendFonts.Rows(0)("IsStrikethru")
        '                plot.LegendUnderline = dtLegendFonts.Rows(0)("IsUnderline")
        '                plot.LegendFontName = dtLegendFonts.Rows(0)("FontName")
        '                plot.LegendSize = dtLegendFonts.Rows(0)("FontSize")
        '                plot.LegendColor = CInt(dtLegendFonts.Rows(0)("FontColor"))
        '            End If



        '            Dim dtAxisY As DataTable = objWellObject.getViewAxist(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("YAxisID").ToString())
        '            If dtAxisY.Rows.Count > 0 Then
        '                plot.YMin = CDbl(dtAxisY.Rows(0)("AxisMin")) ' newValue
        '                plot.YMax = CDbl(dtAxisY.Rows(0)("AxisMax")) 'newValue
        '                plot.YUnit = CDbl(dtAxisY.Rows(0)("Unit")) 'newValue
        '                plot.YMinorUnit = CDbl(dtAxisY.Rows(0)("MinorUnit")) 'newValue
        '                plot.ShowYGridlines = dtAxisY.Rows(0)("ShowGridlines")
        '                plot.ShowYMinorGridlines = dtAxisY.Rows(0)("ShowMinorGridlines")
        '                plot.ShowYScale = dtAxisY.Rows(0)("ShowScale")

        '                plot.YMinorAxisColor = CInt(dtAxisY.Rows(0)("MinorAxisColor"))
        '                plot.YMinorAxisLineStyle = CInt(dtAxisY.Rows(0)("MinorAxisLineStyle"))
        '                plot.YAxisTickMark = CInt(dtAxisY.Rows(0)("AxisTickMark"))
        '                plot.YAxisColor = CInt(dtAxisY.Rows(0)("AxisColor"))
        '                plot.YAxisLineStyle = CInt(dtAxisY.Rows(0)("AxisLineStyle"))
        '                plot.ReverseYAxis = dtAxisY.Rows(0)("ReverseAxis")
        '                plot.YDecimals = CShort(dtAxisY.Rows(0)("Decimals"))
        '                plot.YLogScale = dtAxisY.Rows(0)("LogScale")
        '                'dtAxisY.Rows(0)("ReverseAxis")
        '            End If

        '            Dim dtAxisX As DataTable = objWellObject.getViewAxist(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("XAxisID").ToString())
        '            If dtAxisX.Rows.Count > 0 Then
        '                plot.XMin = CDbl(dtAxisX.Rows(0)("AxisMin")) 'newValue
        '                plot.XMax = CDbl(dtAxisX.Rows(0)("AxisMax")) 'newValue
        '                plot.XUnit = CDbl(dtAxisX.Rows(0)("Unit")) 'newValue
        '                plot.XMinorUnit = CDbl(dtAxisX.Rows(0)("MinorUnit")) 'newValue
        '                plot.ShowXGridlines = dtAxisX.Rows(0)("ShowGridlines")
        '                plot.ShowXMinorGridlines = dtAxisX.Rows(0)("ShowMinorGridlines")
        '                plot.ShowXScale = dtAxisX.Rows(0)("ShowScale")

        '                plot.XMinorAxisColor = CInt(dtAxisX.Rows(0)("MinorAxisColor"))
        '                plot.XMinorAxisLineStyle = CInt(dtAxisX.Rows(0)("MinorAxisLineStyle"))
        '                plot.XAxisTickMark = CInt(dtAxisX.Rows(0)("AxisTickMark"))
        '                plot.XAxisColor = CInt(dtAxisX.Rows(0)("AxisColor"))
        '                plot.XAxisLineStyle = CInt(dtAxisX.Rows(0)("AxisLineStyle"))
        '                plot.ReverseXAxis = dtAxisX.Rows(0)("ReverseAxis")
        '                plot.XDecimals = CShort(dtAxisX.Rows(0)("Decimals"))
        '                plot.XLogScale = dtAxisX.Rows(0)("LogScale")
        '            End If

        '            plot.DTSeries = objWellObject.getViewSeries(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("XAxisID").ToString())
        '        End If

        '        plot.WellName = wellName
        '        plot.IsFillCurved = False
        '        'End If
        '    End If


        '    Return plot
        'End Function

        'Private Function RefreshProperty(ByVal viewID As String, ByVal wellName As String, ByRef plot As CTCMineralogyChartPlot) As CTCMineralogyChartPlot
        '    If viewID IsNot String.Empty Then
        '        Dim objWellObject As WellObject = New WellObject()
        '        'Dim dt As DataTable = objWellObject.getViewAllXML(ucBaseEditor.MainWindow.Repository.dbConnectionString, viewID)

        '        'If dt.Rows.Count > 0 Then
        '        '    Dim m_viewAttributes As IViewAttribute = Nothing
        '        '    Dim strAttribute As String = dt.Rows(0)("XML")
        '        '    'Dim dtTable As DataTable = New DataTable()

        '        '    m_viewAttributes = deserializeViewAttributes(strAttribute, GetType(FtirViewAttribute))

        '        '    Dim ftir As FtirViewAttribute = CType(m_viewAttributes, FtirViewAttribute)
        '        '    With ftir
        '        '        plot.HideIllite = Not .Mineralogy_Illite
        '        '        plot.HideChlorite = Not .Mineralogy_Chlorite
        '        '        plot.HideKaolin = Not .Mineralogy_Kaolin
        '        '        plot.HideSmectite = Not .Mineralogy_Smectite
        '        '        plot.HideQuartz = Not .Mineralogy_Quartz
        '        '        plot.HidePlagioclase = Not .Mineralogy_Plagioclase
        '        '        plot.HideKfeldspar = Not .Mineralogy_KFeldspar 'YFC 20141204
        '        '        plot.HideApatite = Not .Mineralogy_Apatite 'YFC 20141204
        '        '        plot.HideCalcite = Not .Mineralogy_Calcite
        '        '        plot.HideDolomite = Not .Mineralogy_Dolomite
        '        '        plot.HideSiderite = Not .Mineralogy_Siderite


        '        '        plot.PlotCutting = .Plot_Cutting
        '        '        plot.PlotRSWC = .Plot_RSWC
        '        '        plot.PlotPSWC = .Plot_PSWC
        '        '        plot.PlotCoring = .Plot_Coring
        '        '        plot.PlotOther = .Plot_Other

        '        '        plot.SourceCutting = .Source_Cutting
        '        '        plot.SourceRSWC = .Source_RSWC
        '        '        plot.SourcePSWC = .Source_PSWC
        '        '        plot.SourceCoring = .Source_Coring
        '        '        plot.SourceOther = .Source_Other

        '        '        plot.ListKey = .RowFilter
        '        '        plot.PlotType = .PlotType
        '        '        plot.Interval = 9.144
        '        '    End With


        '        plot.ViewId = viewID
        '        plot.ConnectionString = ucBaseEditor.MainWindow.Repository.dbConnectionString

        '        'Dim dtView As DataTable = objWellObject.getView(ucBaseEditor.MainWindow.Repository.dbConnectionString, viewID)
        '        'If dtView.Rows.Count > 0 Then
        '        '    plot.ChartLabelCaption = dtView.Rows(0)("Descr")
        '        'End If

        '        Dim dtPlot As DataTable = objWellObject.getViewPlot(ucBaseEditor.MainWindow.Repository.dbConnectionString, viewID)
        '        If dtPlot.Rows.Count > 0 Then
        '            'Dim newValue As Double
        '            plot.ShowInterceptDepth = dtPlot.Rows(0)("ShowInterceptDepth")
        '            plot.ShowInterceptPoint = dtPlot.Rows(0)("ShowInterceptPoints")

        '            plot.ChartBackground = CInt(dtPlot.Rows(0)("ChartBackground"))
        '            plot.ChartAllowConfiguration = True
        '            plot.ShowChartLabel = dtPlot.Rows(0)("ShowChartLabel")
        '            'plot.ChartLabelCaption = dtPlot.Rows(0)("ChartLabel")
        '            Dim dtChartLabelFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("ChartLabelFontID").ToString())
        '            If dtChartLabelFonts.Rows.Count > 0 Then
        '                plot.ChartLabelBold = dtChartLabelFonts.Rows(0)("IsBold")
        '                plot.ChartLabelItalic = dtChartLabelFonts.Rows(0)("IsItalic")
        '                plot.ChartLabelStrikethru = dtChartLabelFonts.Rows(0)("IsStrikethru")
        '                plot.ChartLabelUnderline = dtChartLabelFonts.Rows(0)("IsUnderline")
        '                plot.ChartLabelFontName = dtChartLabelFonts.Rows(0)("FontName")
        '                plot.ChartLabelSize = dtChartLabelFonts.Rows(0)("FontSize")
        '                plot.ChartLabelColor = CInt(dtChartLabelFonts.Rows(0)("FontColor"))
        '            End If



        '            plot.LabelBackColor = CInt(dtPlot.Rows(0)("LabelBackground"))
        '            plot.LabelBorderColor = CInt(dtPlot.Rows(0)("LabelBorder"))
        '            plot.LabelOffsetX = CDbl(dtPlot.Rows(0)("LabelOffsetX"))
        '            plot.LabelOffsetY = CDbl(dtPlot.Rows(0)("LabelOffsetY"))
        '            plot.LabelHAlign = CInt(dtPlot.Rows(0)("LabelHAlign"))
        '            plot.LabelVAlign = CInt(dtPlot.Rows(0)("LabelVAlign"))
        '            plot.ShowLabel = dtPlot.Rows(0)("ShowLabel")



        '            plot.TextCaption = dtPlot.Rows(0)("LabelText")
        '            plot.TextMask = CInt(dtPlot.Rows(0)("LabelTextMask"))
        '            Dim dtTextFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LabelTextFontID").ToString())
        '            If dtTextFonts.Rows.Count > 0 Then
        '                plot.TextBold = dtTextFonts.Rows(0)("IsBold")
        '                plot.TextItalic = dtTextFonts.Rows(0)("IsItalic")
        '                plot.TextStrikethru = dtTextFonts.Rows(0)("IsStrikethru")
        '                plot.TextUnderline = dtTextFonts.Rows(0)("IsUnderline")
        '                plot.TextFontName = dtTextFonts.Rows(0)("FontName")
        '                plot.TextSize = dtTextFonts.Rows(0)("FontSize")
        '                plot.TextColor = CInt(dtTextFonts.Rows(0)("FontColor"))
        '            End If


        '            plot.TitleCaption = dtPlot.Rows(0)("LabelTitle")
        '            plot.TitleMask = CInt(dtPlot.Rows(0)("LabelTitleMask"))
        '            Dim dtTitleFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LabelTitleFontID").ToString())
        '            If dtTitleFonts.Rows.Count > 0 Then
        '                plot.TitleBold = dtTitleFonts.Rows(0)("IsBold")
        '                plot.TitleItalic = dtTitleFonts.Rows(0)("IsItalic")
        '                plot.TitleStrikethru = dtTitleFonts.Rows(0)("IsStrikethru")
        '                plot.TitleUnderline = dtTitleFonts.Rows(0)("IsUnderline")
        '                plot.TitleFontName = dtTitleFonts.Rows(0)("FontName")
        '                plot.TitleSize = dtTitleFonts.Rows(0)("FontSize")
        '                plot.TitleColor = CInt(dtTitleFonts.Rows(0)("FontColor"))
        '            End If


        '            plot.SubTitleCaption = dtPlot.Rows(0)("LabelSubTitle")
        '            plot.SubTitleMask = CInt(dtPlot.Rows(0)("LabelSubTitleMask"))
        '            Dim dtSubTitleFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LabelSubTitleFontID").ToString())
        '            If dtSubTitleFonts.Rows.Count > 0 Then
        '                plot.SubTitleBold = dtSubTitleFonts.Rows(0)("IsBold")
        '                plot.SubTitleItalic = dtSubTitleFonts.Rows(0)("IsItalic")
        '                plot.SubTitleStrikethru = dtSubTitleFonts.Rows(0)("IsStrikethru")
        '                plot.SubTitleUnderline = dtSubTitleFonts.Rows(0)("IsUnderline")
        '                plot.SubTitleFontName = dtSubTitleFonts.Rows(0)("FontName")
        '                plot.SubTitleSize = dtSubTitleFonts.Rows(0)("FontSize")
        '                plot.SubTitleColor = CInt(dtSubTitleFonts.Rows(0)("FontColor"))
        '            End If

        '            plot.LegendBackColor = CInt(dtPlot.Rows(0)("LegendBackground"))
        '            plot.LegendBorderColor = CInt(dtPlot.Rows(0)("LegendBorderColor"))
        '            plot.ShowLegend = dtPlot.Rows(0)("ShowLegend")
        '            plot.LegendOffsetX = CDbl(dtPlot.Rows(0)("LegendOffsetX"))
        '            plot.LegendOffsetY = CDbl(dtPlot.Rows(0)("LegendOffsetY"))
        '            plot.LegendHAlign = CInt(dtPlot.Rows(0)("LegendHAlign"))
        '            plot.LegendVAlign = CInt(dtPlot.Rows(0)("LegendVAlign"))


        '            Dim dtLegendFonts As DataTable = objWellObject.getViewFonts(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("LegendFontID").ToString())
        '            If dtLegendFonts.Rows.Count > 0 Then
        '                plot.LegendBold = dtLegendFonts.Rows(0)("IsBold")
        '                plot.LegendItalic = dtLegendFonts.Rows(0)("IsItalic")
        '                plot.LegendStrikethru = dtLegendFonts.Rows(0)("IsStrikethru")
        '                plot.LegendUnderline = dtLegendFonts.Rows(0)("IsUnderline")
        '                plot.LegendFontName = dtLegendFonts.Rows(0)("FontName")
        '                plot.LegendSize = dtLegendFonts.Rows(0)("FontSize")
        '                plot.LegendColor = CInt(dtLegendFonts.Rows(0)("FontColor"))
        '            End If



        '            Dim dtAxisY As DataTable = objWellObject.getViewAxist(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("YAxisID").ToString())
        '            If dtAxisY.Rows.Count > 0 Then
        '                plot.YMin = CDbl(dtAxisY.Rows(0)("AxisMin")) ' newValue
        '                plot.YMax = CDbl(dtAxisY.Rows(0)("AxisMax")) 'newValue
        '                plot.YUnit = CDbl(dtAxisY.Rows(0)("Unit")) 'newValue
        '                plot.YMinorUnit = CDbl(dtAxisY.Rows(0)("MinorUnit")) 'newValue
        '                plot.ShowYGridlines = dtAxisY.Rows(0)("ShowGridlines")
        '                plot.ShowYMinorGridlines = dtAxisY.Rows(0)("ShowMinorGridlines")
        '                plot.ShowYScale = dtAxisY.Rows(0)("ShowScale")

        '                plot.YMinorAxisColor = CInt(dtAxisY.Rows(0)("MinorAxisColor"))
        '                plot.YMinorAxisLineStyle = CInt(dtAxisY.Rows(0)("MinorAxisLineStyle"))
        '                plot.YAxisTickMark = CInt(dtAxisY.Rows(0)("AxisTickMark"))
        '                plot.YAxisColor = CInt(dtAxisY.Rows(0)("AxisColor"))
        '                plot.YAxisLineStyle = CInt(dtAxisY.Rows(0)("AxisLineStyle"))
        '                plot.ReverseYAxis = dtAxisY.Rows(0)("ReverseAxis")
        '                plot.YDecimals = CShort(dtAxisY.Rows(0)("Decimals"))
        '                plot.YLogScale = dtAxisY.Rows(0)("LogScale")
        '                'dtAxisY.Rows(0)("ReverseAxis")
        '            End If

        '            Dim dtAxisX As DataTable = objWellObject.getViewAxist(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("XAxisID").ToString())
        '            If dtAxisX.Rows.Count > 0 Then
        '                plot.XMin = CDbl(dtAxisX.Rows(0)("AxisMin")) 'newValue
        '                plot.XMax = CDbl(dtAxisX.Rows(0)("AxisMax")) 'newValue
        '                plot.XUnit = CDbl(dtAxisX.Rows(0)("Unit")) 'newValue
        '                plot.XMinorUnit = CDbl(dtAxisX.Rows(0)("MinorUnit")) 'newValue
        '                plot.ShowXGridlines = dtAxisX.Rows(0)("ShowGridlines")
        '                plot.ShowXMinorGridlines = dtAxisX.Rows(0)("ShowMinorGridlines")
        '                plot.ShowXScale = dtAxisX.Rows(0)("ShowScale")

        '                plot.XMinorAxisColor = CInt(dtAxisX.Rows(0)("MinorAxisColor"))
        '                plot.XMinorAxisLineStyle = CInt(dtAxisX.Rows(0)("MinorAxisLineStyle"))
        '                plot.XAxisTickMark = CInt(dtAxisX.Rows(0)("AxisTickMark"))
        '                plot.XAxisColor = CInt(dtAxisX.Rows(0)("AxisColor"))
        '                plot.XAxisLineStyle = CInt(dtAxisX.Rows(0)("AxisLineStyle"))
        '                plot.ReverseXAxis = dtAxisX.Rows(0)("ReverseAxis")
        '                plot.XDecimals = CShort(dtAxisX.Rows(0)("Decimals"))
        '                plot.XLogScale = dtAxisX.Rows(0)("LogScale")
        '            End If


        '            plot.DTSeries = objWellObject.getViewSeries(ucBaseEditor.MainWindow.Repository.dbConnectionString, dtPlot.Rows(0)("XAxisID").ToString())
        '        End If

        '        plot.WellName = wellName
        '        plot.IsFillCurved = False
        '        'End If
        '    End If


        '    Return plot
        'End Function

        Private Sub CreateGrafikMineralogyPlot(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim plot As CTCMineralogyChartPlot
            plot = New CTCMineralogyChartPlot()

            Dim Array As List(Of String) = New List(Of String)

            Dim strHoleID As String = String.Empty
            Dim strDisplayUnits As String = String.Empty
            Dim strUserId As String = String.Empty
            Dim strDataset As String = String.Empty
            Dim strWellName As String = String.Empty
            Dim strViewID As String = String.Empty


            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))
            Dim arlCustomParameterValueSamaDengan() As String
            arlCustomParameterValueSamaDengan = arlCustomParameterValueEnter(0).Split("=")
            strViewID = arlCustomParameterValueSamaDengan(1).ToString()


            If (strViewID <> String.Empty) Then
                If MainWindow.CurrentWellDefinition Is Nothing Then
                    strHoleID = Me.TemplateState.MainDocumentState.HoleID
                    strDisplayUnits = String.Empty
                Else
                    strHoleID = MainWindow.CurrentWellDefinition.HoleId
                    strDisplayUnits = MainWindow.CurrentWellDefinition.WellUom
                End If

                strUserId = ucBaseEditor.MainWindow.Repository.CurrentUser.UserId
                strWellName = ucBaseEditor.MainWindow.Repository.CurrentWell.WellName

                Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed)
                Array.Add("UserID={" & strUserId & "}")
                Array.Add("HoleId={" & strHoleID & "}")
                Array.Add("UnitSystem=" & strDisplayUnits & "")
                Array.Add("UserSet=1")
                Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
                Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
                Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")



                'plot = RefreshProperty(strViewID, strWellName, plot)

                plot.ViewId = strViewID
                plot.CopyToClipboard(True, Array)

                CopyGrafikToTable(mField, iTableId, True)

                plot = Nothing
            Else
                'System.Windows.Forms.MessageBox.Show("There is no mineralogy view available", "R-Web Reporting")
            End If

            
        End Sub


        Private Sub CreateGrafikOrganicPlot(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            'Dim plot As CTCOrganicsChartPlot
            'plot = New CTCOrganicsChartPlot()

            'Dim Array As List(Of String) = New List(Of String)

            'Dim strHoleID As String = String.Empty
            'Dim strDisplayUnits As String = String.Empty
            'Dim strUserId As String = String.Empty
            'Dim strDataset As String = String.Empty
            'Dim strWellName As String = String.Empty
            'Dim strViewID As String = String.Empty


            'Dim arlCustomParameterValueEnter() As String
            'arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))
            'Dim arlCustomParameterValueSamaDengan() As String
            'arlCustomParameterValueSamaDengan = arlCustomParameterValueEnter(0).Split("=")
            'strViewID = arlCustomParameterValueSamaDengan(1).ToString()

            'If strViewID <> String.Empty Then
            '    If MainWindow.CurrentWellDefinition Is Nothing Then
            '        strHoleID = Me.TemplateState.MainDocumentState.HoleID
            '        strDisplayUnits = String.Empty
            '    Else
            '        strHoleID = MainWindow.CurrentWellDefinition.HoleId
            '        strDisplayUnits = MainWindow.CurrentWellDefinition.WellUom
            '    End If

            '    strUserId = ucBaseEditor.MainWindow.Repository.CurrentUser.UserId
            '    strWellName = ucBaseEditor.MainWindow.Repository.CurrentWell.WellName

            '    Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed)
            '    Array.Add("UserID={" & strUserId & "}")
            '    Array.Add("HoleId={" & strHoleID & "}")
            '    Array.Add("UnitSystem=" & strDisplayUnits & "")
            '    Array.Add("UserSet=1")
            '    Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
            '    Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
            '    Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")




            '    'If strViewID IsNot String.Empty Then
            '    '    Dim objWellObject As WellObject = New WellObject()
            '    '    Dim dt As DataTable = objWellObject.getViewAllXML(ucBaseEditor.MainWindow.Repository.dbConnectionString, strViewID)

            '    '    If dt.Rows.Count > 0 Then
            '    '        Dim m_viewAttributes As IViewAttribute = Nothing
            '    '        Dim strAttribute As String = dt.Rows(0)("XML")

            '    '        m_viewAttributes = deserializeViewAttributes(strAttribute, GetType(FtirViewAttribute))

            '    '        Dim ftir As FtirViewAttribute = CType(m_viewAttributes, FtirViewAttribute)
            '    '        With ftir
            '    '            plot.HideAlkane = Not .Organics_Alkane
            '    '            plot.HideAromatics = Not .Organics_Aromatic

            '    '            plot.PlotCutting = .Plot_Cutting
            '    '            plot.PlotRSWC = .Plot_RSWC
            '    '            plot.PlotPSWC = .Plot_PSWC
            '    '            plot.PlotCoring = .Plot_Coring
            '    '            plot.PlotOther = .Plot_Other

            '    '            plot.SourceCutting = .Source_Cutting
            '    '            plot.SourceRSWC = .Source_RSWC
            '    '            plot.SourcePSWC = .Source_PSWC
            '    '            plot.SourceCoring = .Source_Coring
            '    '            plot.SourceOther = .Source_Other

            '    '            plot.ListKey = .RowFilter
            '    '        End With


            '    '    End If
            '    'End If

            '    ''plot.HideAlkane = False
            '    ''plot.HideAromatics = False

            '    ''plot.PlotCutting = True
            '    ''plot.PlotRSWC = True
            '    ''plot.PlotPSWC = True
            '    ''plot.PlotCoring = True
            '    ''plot.PlotOther = True

            '    ''plot.SourceCutting = True
            '    ''plot.SourceRSWC = True
            '    ''plot.SourcePSWC = True
            '    ''plot.SourceCoring = True
            '    ''plot.SourceOther = True

            '    'plot.WellName = strWellName
            '    'plot.IsFillCurved = True

            '    'Dim list As IList(Of Guid) = New List(Of Guid)
            '    'list.Add(New Guid("895B1D84-B3B3-4DD3-8CAB-D1D7D05EB5CF"))
            '    'list.Add(New Guid("68401F17-653C-4039-9F54-ADC29EAAF036"))
            '    'list.Add(New Guid("7EDE7699-4247-4F98-A80A-80775EB151FF"))
            '    'list.Add(New Guid("B5F558C2-25C2-40D0-B44A-90AC0B168C35"))
            '    'list.Add(New Guid("9FE12F3E-B720-4D3A-94D4-F5DDF8383CD3"))
            '    'list.Add(New Guid("C7C7D243-E30A-4DC6-85AB-23B43078D7A3"))

            '    'plot.ListKey = list

            '    'plot = RefreshProperty(strViewID, strWellName, plot)

            '    plot.ViewId = strViewID
            '    plot.CopyToClipboard(True, Array)

            '    CopyGrafikToTable(mField, iTableId, True)

            '    plot = Nothing
            'Else
            '    'System.Windows.Forms.MessageBox.Show("There is no organics view available", "R-Web Reporting")
            'End If

        End Sub



        Private Sub CreateGrafikTDC(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim plot As CTCPlot
            plot = New CTCPlot()

            Dim Array As List(Of String) = New List(Of String)

            Dim strHoleID As String = String.Empty
            Dim strDisplayUnits As String = String.Empty
            Dim strUserId As String = String.Empty
            Dim strDataset As String = String.Empty
            Dim strWellName As String = String.Empty
            Dim strViewID As String = String.Empty


            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))
            Dim arlCustomParameterValueSamaDengan() As String
            arlCustomParameterValueSamaDengan = arlCustomParameterValueEnter(0).Split("=")
            strViewID = arlCustomParameterValueSamaDengan(1).ToString()


            If (strViewID <> String.Empty) Then
                If MainWindow.CurrentWellDefinition Is Nothing Then
                    strHoleID = Me.TemplateState.MainDocumentState.HoleID
                    strDisplayUnits = String.Empty
                Else
                    strHoleID = MainWindow.CurrentWellDefinition.HoleId
                    strDisplayUnits = MainWindow.CurrentWellDefinition.WellUom
                End If

                strUserId = ucBaseEditor.MainWindow.Repository.CurrentUser.UserId
                strWellName = ucBaseEditor.MainWindow.Repository.CurrentWell.WellName

                Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed)
                Array.Add("UserID={" & strUserId & "}")
                Array.Add("HoleId={" & strHoleID & "}")
                Array.Add("UnitSystem=" & strDisplayUnits & "")
                Array.Add("UserSet=1")
                Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
                Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
                Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")



                'plot = RefreshProperty(strViewID, strWellName, plot)

                plot.ViewId = strViewID
                plot.CopyToClipboard(True, Array)

                CopyGrafikToTable(mField, iTableId, True)

                plot = Nothing
            Else
                'System.Windows.Forms.MessageBox.Show("There is no mineralogy view available", "R-Web Reporting")
            End If


        End Sub

        Private Sub createPieChart(ByVal viewId As String, ByVal dtCrosstab As DataTable, ByVal mField As MergeField, ByVal sViewDescription As String)
            If (viewId <> String.Empty) Then
                Try


                    Dim DataPoints As String = String.Empty
                    Dim intColoumStart As Integer = 0

                    Dim arlColoum() As String
                    ReDim arlColoum(dtCrosstab.Columns.Count - 1)

                    Dim index As Integer = 0
                    For intI As Integer = 0 To dtCrosstab.Columns.Count - 1
                        arlColoum(index) = Replace(dtCrosstab.Columns(intI).ColumnName, "Count", "")
                        index += 1
                    Next


                    Dim dt As DataTable
                    Dim dc As DataColumn
                    Dim dr As DataRow
                    dt = New DataTable("dtGrafik")

                    dc = New DataColumn("Name")
                    dc.DataType = System.Type.GetType("System.String")
                    dt.Columns.Add(dc)

                    dc = New DataColumn("Value")
                    dc.DataType = System.Type.GetType("System.Double")
                    dt.Columns.Add(dc)

                    intColoumStart = 2

                    Dim total As Double
                    total = 0

                    Dim hasil As Double
                    hasil = 0

                    Dim strColName As String = String.Empty
                    For i As Integer = 0 To dtCrosstab.Rows.Count - 1
                        strColName = dtCrosstab.Rows(i)(1)
                        If strColName.Trim = "Total" Then
                            For j As Integer = intColoumStart To dtCrosstab.Columns.Count - 2
                                total += Convert.ToDouble(dtCrosstab.Rows(i)(j).ToString())
                            Next
                        End If
                    Next

                    For i As Integer = intColoumStart To dtCrosstab.Columns.Count - 2

                        dr = dt.NewRow()
                        dr("Name") = arlColoum(i).ToString()

                        hasil = 0
                        For p As Integer = 0 To dtCrosstab.Rows.Count - 1
                            strColName = dtCrosstab.Rows(p)(1)
                            If strColName.Trim = "Total" Then
                                hasil += Convert.ToDouble(dtCrosstab.Rows(p)(i).ToString())
                            End If
                        Next

                        hasil = (hasil / IIf(total = 0, 1, total)) * 100

                        dr("Value") = hasil.ToString("0.0")
                        dt.Rows.Add(dr)
                    Next


                    Dim bGetDataPoint As Boolean = False
                    For numRows As Integer = 0 To dt.Rows.Count - 1
                        If CDbl(dt.Rows(numRows)(1).ToString()) <> 0 Then
                            For numCells As Integer = 0 To dt.Columns.Count - 1
                                DataPoints += dt.Rows(numRows)(numCells).ToString()
                                If (numCells < dt.Columns.Count - 1) Then DataPoints += "|"
                            Next

                            If (numRows < dt.Rows.Count - 1) Then DataPoints += ","
                            bGetDataPoint = True
                        End If
                    Next


                    If bGetDataPoint Then
                        Dim intLength As Integer = Len(mField.Name)
                        Dim firstSelectionStart As Integer = txControl.Selection.Start

                        txControl.InputPosition = New TXTextControl.InputPosition(mField.Start + intLength)
                        txControl.Selection.Length = 1
                        If txControl.Selection.Length = 0 Then
                            txControl.Selection.Start -= 1
                            txControl.Selection.Length = 1
                            If txControl.Selection.Text = ">" Then
                                txControl.Selection.Start += 1

                                txControl.Selection.Length = 0
                                txControl.Selection.Text = vbNewLine
                            Else
                                txControl.Selection.Start += 1

                                txControl.Selection.Length = 0
                            End If
                        Else
                            If txControl.Selection.Text <> vbNewLine Then
                                txControl.Selection.Length = 0
                                txControl.Selection.Text = vbNewLine
                            Else
                                txControl.Selection.Length = 0
                            End If
                        End If

                        txControl.Focus()


                        If Mid(DataPoints, Len(DataPoints), Len(DataPoints)) = "," Then
                            DataPoints = Mid(DataPoints, 1, Len(DataPoints) - 1)
                        End If

                        Dim chart As TXTextControl.ApplicationField = New TXTextControl.ApplicationField(TXTextControl.ApplicationFieldFormat.MSWord,
                                "MERGEFIELD",
                                 "",
                                New String() {
                                    "chart:" + Name,
                                    "\\w " + Width.ToString(),
                                    "\\h " + Height.ToString(),
                                    "\\l",
                                    "\\p " + DataPoints,
                                    "\\t " + "Doughnut"})

                        chart.DoubledInputPosition = True
                        chart.ShowActivated = True
                        'chart.Text = sViewDescription
                        txControl.ApplicationFields.Add(chart)

                        'Fill table with string (lost string)
                        Dim dtii As DataTable
                        Dim dcii As DataColumn
                        Dim drii As DataRow

                        Dim positionTable As Integer = 0
                        dtii = New DataTable("dtii")

                        dcii = New DataColumn("GrafikChart")
                        dcii.DataType = System.Type.GetType("System.String")
                        dtii.Columns.Add(dcii)

                        drii = dtii.NewRow()
                        drii("GrafikChart") = ""

                        MergeChartFields(positionTable, chart, "CustomField", sViewDescription)
                    End If


                Catch ex As Exception
                    Throw New Exception("Detail Error: " & ex.Message, ex)

                End Try
            Else
                'System.Windows.Forms.MessageBox.Show("There is no mineralogy view available", "R-Web Reporting")
            End If
        End Sub

        Private Sub CreateGrafikLWDPieChart(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String, ByVal rep As DataRepository)
            Dim strViewID As String = String.Empty

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))
            Dim arlCustomParameterValueSamaDengan() As String
            arlCustomParameterValueSamaDengan = arlCustomParameterValueEnter(0).Split("=")
            strViewID = arlCustomParameterValueSamaDengan(1).ToString()

            Dim dtCrossTab As New DataTable
            Dim LWD As LWDCrosstab = New LWDCrosstab(rep, dtCrossTab, strViewID, True)

            Dim objWellObject As WellObject = New WellObject()
            Dim runDescription As String = objWellObject.GetRunDescriptionLWDChart(rep.dbConnectionString, strViewID)

            createPieChart(strViewID, dtCrossTab, mField, runDescription)

            'If (strViewID <> String.Empty) Then
            '    Try
            '        Dim DataPoints As String = String.Empty
            '        Dim intColoumStart As Integer = 0

            '        Dim arlColoum() As String
            '        ReDim arlColoum(dtCrossTab.Columns.Count - 1)

            '        Dim index As Integer = 0
            '        For intI As Integer = 0 To dtCrossTab.Columns.Count - 1
            '            arlColoum(index) = Replace(dtCrossTab.Columns(intI).ColumnName, "Count", "")
            '            index += 1
            '        Next


            '        Dim dt As DataTable
            '        Dim dc As DataColumn
            '        Dim dr As DataRow
            '        dt = New DataTable("dtGrafik")

            '        dc = New DataColumn("Name")
            '        dc.DataType = System.Type.GetType("System.String")
            '        dt.Columns.Add(dc)

            '        dc = New DataColumn("Value")
            '        dc.DataType = System.Type.GetType("System.Double")
            '        dt.Columns.Add(dc)

            '        intColoumStart = 2

            '        Dim total As Double
            '        total = 0

            '        Dim hasil As Double
            '        hasil = 0

            '        Dim strColName As String = String.Empty
            '        For i As Integer = 0 To dtCrossTab.Rows.Count - 1
            '            strColName = dtCrossTab.Rows(i)(1)
            '            If strColName.Trim = "Total" Then
            '                For j As Integer = intColoumStart To dtCrossTab.Columns.Count - 2
            '                    total += Convert.ToDouble(dtCrossTab.Rows(i)(j).ToString())
            '                Next
            '            End If
            '        Next

            '        For i As Integer = intColoumStart To dtCrossTab.Columns.Count - 2

            '            dr = dt.NewRow()
            '            dr("Name") = arlColoum(i).ToString()

            '            hasil = 0
            '            For p As Integer = 0 To dtCrossTab.Rows.Count - 1
            '                strColName = dtCrossTab.Rows(p)(1)
            '                If strColName.Trim = "Total" Then
            '                    hasil += Convert.ToDouble(dtCrossTab.Rows(p)(i).ToString())
            '                End If
            '            Next

            '            hasil = (hasil / IIf(total = 0, 1, total)) * 100

            '            dr("Value") = hasil.ToString("0.0")
            '            dt.Rows.Add(dr)
            '        Next


            '        Dim bGetDataPoint As Boolean = False
            '        For numRows As Integer = 0 To dt.Rows.Count - 1
            '            If CDbl(dt.Rows(numRows)(1).ToString()) <> 0 Then
            '                For numCells As Integer = 0 To dt.Columns.Count - 1
            '                    DataPoints += dt.Rows(numRows)(numCells).ToString()
            '                    If (numCells < dt.Columns.Count - 1) Then DataPoints += "|"
            '                Next

            '                If (numRows < dt.Rows.Count - 1) Then DataPoints += ","
            '                bGetDataPoint = True
            '            End If
            '        Next


            '        If bGetDataPoint Then
            '            Dim intLength As Integer = Len(mField.Name)
            '            Dim firstSelectionStart As Integer = txControl.Selection.Start

            '            txControl.InputPosition = New TXTextControl.InputPosition(mField.Start + intLength)
            '            txControl.Selection.Length = 1
            '            If txControl.Selection.Length = 0 Then
            '                txControl.Selection.Start -= 1
            '                txControl.Selection.Length = 1
            '                If txControl.Selection.Text = ">" Then
            '                    txControl.Selection.Start += 1

            '                    txControl.Selection.Length = 0
            '                    txControl.Selection.Text = vbNewLine
            '                Else
            '                    txControl.Selection.Start += 1

            '                    txControl.Selection.Length = 0
            '                End If
            '            Else
            '                If txControl.Selection.Text <> vbNewLine Then
            '                    txControl.Selection.Length = 0
            '                    txControl.Selection.Text = vbNewLine
            '                Else
            '                    txControl.Selection.Length = 0
            '                End If
            '            End If

            '            txControl.Focus()


            '            If Mid(DataPoints, Len(DataPoints), Len(DataPoints)) = "," Then
            '                DataPoints = Mid(DataPoints, 1, Len(DataPoints) - 1)
            '            End If

            '            Dim chart As TXTextControl.ApplicationField = New TXTextControl.ApplicationField(TXTextControl.ApplicationFieldFormat.MSWord,
            '                    "MERGEFIELD",
            '                     "",
            '                    New String() {
            '                        "chart:" + Name,
            '                        "\\w " + Width.ToString(),
            '                        "\\h " + Height.ToString(),
            '                        "\\l",
            '                        "\\p " + DataPoints,
            '                        "\\t " + "Doughnut"})

            '            chart.DoubledInputPosition = True
            '            txControl.ApplicationFields.Add(chart)

            '            'Fill table with string (lost string)
            '            Dim dtii As DataTable
            '            Dim dcii As DataColumn
            '            Dim drii As DataRow

            '            Dim positionTable As Integer = 0
            '            dtii = New DataTable("dtii")

            '            dcii = New DataColumn("GrafikChart")
            '            dcii.DataType = System.Type.GetType("System.String")
            '            dtii.Columns.Add(dcii)

            '            drii = dtii.NewRow()
            '            drii("GrafikChart") = ""

            '            'Dim rows = Me.GetGroupedAndSortedRows(dtii, mergeTbl)
            '            'Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dtii, rows, positionTable)

            '            MergeChartFields(positionTable, chart)


            '            'If publishing Then
            '            '    If mergeTbl.DataTableName <> "LWDServiceCrossTab" Then
            '            '        Tables.RemoveTable(txControl, targetTable)
            '            '    End If
            '            'End If
            '        End If


            '    Catch ex As Exception
            '        Throw New Exception("Detail Error: " & ex.Message, ex)

            '    End Try



            '    'GetCaptureImage(bFTIR, txControl.Selection.Start - 1)



            '    'CopyGrafikToTable(mField, iTableId, True)
            'Else
            '    'System.Windows.Forms.MessageBox.Show("There is no mineralogy view available", "R-Web Reporting")
            'End If


        End Sub


        Private Sub CreateGrafikWirelinePressurePieChart(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String, ByVal rep As DataRepository)
            Dim strViewID As String = String.Empty

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))
            Dim arlCustomParameterValueSamaDengan() As String
            arlCustomParameterValueSamaDengan = arlCustomParameterValueEnter(0).Split("=")
            strViewID = arlCustomParameterValueSamaDengan(1).ToString()

            Dim dtCrossTab As New DataTable
            Dim WirelinePressure As WirelinePressureCrosstab = New WirelinePressureCrosstab(rep, dtCrossTab, Me.TemplateState.MainDocumentState.HoleID, strViewID, True)

            Dim objWellObject As WellObject = New WellObject()
            Dim suiteRunDescription As String = objWellObject.GetSuiteRunDescriptionWirelinePressureChart(rep.dbConnectionString, strViewID)

            createPieChart(strViewID, dtCrossTab, mField, suiteRunDescription)
        End Sub


        Private Sub CreateGrafikWirelineLoogingPieChart(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String, ByVal rep As DataRepository)
            Dim strViewID As String = String.Empty

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))
            Dim arlCustomParameterValueSamaDengan() As String
            arlCustomParameterValueSamaDengan = arlCustomParameterValueEnter(0).Split("=")
            strViewID = arlCustomParameterValueSamaDengan(1).ToString()

            Dim dtCrossTab As New DataTable
            Dim WirelinePressure As WirelineLogingCrossTab = New WirelineLogingCrossTab(rep, dtCrossTab, Me.TemplateState.MainDocumentState.HoleID, strViewID, True)

            Dim objWellObject As WellObject = New WellObject()
            Dim suiteDescription As String = objWellObject.GetSuiteDescriptionWirelineLoggingChart(rep.dbConnectionString, strViewID)

            createPieChart(strViewID, dtCrossTab, mField, suiteDescription)
        End Sub

        'Add YFC 20230905 === Add Company Logo =============================
        Private Sub CreateGrafikLogoDefault(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String, ByVal rep As DataRepository, Optional ByVal bFooter As Boolean = False)
            Dim picture As New PictureBox()

            Dim objWellObject As WellObject = New WellObject()
            Dim bytBLOBData() As Byte = objWellObject.GetCompanyLogo(rep.dbConnectionString)
            Dim widthLogo As Integer = objWellObject.GetCompanyLogoWidh(rep.dbConnectionString)
            Dim heightLogo As Integer = objWellObject.GetCompanyLogoHeight(rep.dbConnectionString)
            Dim stmBLOBData As New MemoryStream(bytBLOBData)

            Dim bitmap As Bitmap
            If bFooter = True Then
                bitmap = New Bitmap(System.Drawing.Image.FromStream(stmBLOBData), widthLogo, heightLogo)
            Else
                bitmap = New Bitmap(System.Drawing.Image.FromStream(stmBLOBData), widthLogo * 2, heightLogo * 2)
            End If

            picture.Image = bitmap ' System.Drawing.Image.FromStream(stmBLOBData)

            System.Windows.Forms.Clipboard.Clear()
            System.Windows.Forms.Clipboard.SetImage(picture.Image)

            CopyGrafikToTable(mField, iTableId, False, True)

            'If My.Computer.FileSystem.DirectoryExists(pathLogo.Trim) Then
            '    picture.Image = System.Drawing.Image.FromFile(pathLogo.Trim)

            '    System.Windows.Forms.Clipboard.Clear()
            '    System.Windows.Forms.Clipboard.SetImage(picture.Image)

            '    CopyGrafikToTable(mField, iTableId)
            'End If

            picture = Nothing
            objWellObject = Nothing
            bytBLOBData = Nothing
            stmBLOBData = Nothing
            bitmap = Nothing

        End Sub
        'Add YFC 20230905 === Add Company Logo =============================



        Private Sub CreateGrafikMineralogy(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim plot As CTCMineralogyChartBar

            plot = New CTCMineralogyChartBar ' CType(GetFtirControlObject("CTCMineralogyChartPlot"), ICTCChartPlot)
            Dim Array As List(Of String) = New List(Of String)

            'Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=RWEB_Login;Password=power;Initial Catalog=FTIRDB_Sample;Data Provider=SQLOLEDB")
            'Array.Add("UserID={EB7773D3-B17D-11D5-A285-000039DC3080}")
            'Array.Add("HoleId={a58c7ea7-bf1b-4e2d-a666-9703ad841a60}")
            'Array.Add("UnitSystem=ImperialUnits_Id")
            'Array.Add("UserSet=1")
            'Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
            'Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
            'Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")

            Dim strHoleID As String = String.Empty
            Dim strDisplayUnits As String = String.Empty
            Dim strUserId As String = String.Empty
            Dim strDataset As String = String.Empty



            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            Dim arlHasil() As String
            ReDim arlHasil(16)

            '"Cuttings=" & Chr(13) & "R-SWC=" & Chr(13) & "P-SWC=" & Chr(13) & "Coring=" & Chr(13) & "Other=" & Chr(13) & _
            '"Quartz=" & Chr(13) & "Plagioclase=" & Chr(13) & "K-feldspar=" & Chr(13) & "Apatite=" & Chr(13) & "Calcite=" & Chr(13) & "Dolomite=" & Chr(13) & _
            '"Siderite=" & Chr(13) & "Smectite=" & Chr(13) & "Illite=" & Chr(13) & "Chlorite=" & Chr(13) & "Kaolinite="
            Dim intI As Integer = 0
            For Each CustomParameterValue In arlCustomParameterValueEnter
                Dim arlCustomParameterSD() As String
                arlCustomParameterSD = CustomParameterValue.Split("=")

                arlHasil(intI) = arlCustomParameterSD(1)

                intI += 1
            Next



            If MainWindow.CurrentWellDefinition Is Nothing Then
                strHoleID = Me.TemplateState.MainDocumentState.HoleID
                strDisplayUnits = String.Empty
            Else
                strHoleID = MainWindow.CurrentWellDefinition.HoleId
                strDisplayUnits = MainWindow.CurrentWellDefinition.WellUom
            End If

            strUserId = ucBaseEditor.MainWindow.Repository.CurrentUser.UserId


            Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed)
            Array.Add("UserID={" & strUserId & "}")
            Array.Add("HoleId={" & strHoleID & "}")
            Array.Add("UnitSystem=" & strDisplayUnits & "")
            Array.Add("UserSet=1")
            Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
            Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
            Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")

            plot.SourceCutting = Convert.ToBoolean(arlHasil(0))
            plot.SourceRSWC = Convert.ToBoolean(arlHasil(1))
            plot.SourcePSWC = Convert.ToBoolean(arlHasil(2))
            plot.SourceCoring = Convert.ToBoolean(arlHasil(3))
            plot.SourceOther = Convert.ToBoolean(arlHasil(4))

            plot.Quartz = Convert.ToBoolean(arlHasil(5))
            plot.Plagioclase = Convert.ToBoolean(arlHasil(6))
            plot.Kfeldspar = Convert.ToBoolean(arlHasil(7))
            'plot.Apatite = Convert.ToBoolean(arlHasil(8))
            plot.Calcite = Convert.ToBoolean(arlHasil(9))
            plot.Dolomite = Convert.ToBoolean(arlHasil(10))
            plot.Siderite = Convert.ToBoolean(arlHasil(11))
            plot.Smectite = Convert.ToBoolean(arlHasil(12))
            plot.Illite = Convert.ToBoolean(arlHasil(13))
            plot.Chlorite = Convert.ToBoolean(arlHasil(14))
            plot.Kaolinite = Convert.ToBoolean(arlHasil(15))

            'Dim a As String = arlHasil(16)
            If arlHasil(16) <> "" Then
                Dim arlDataKey() As String
                Dim arrayDataKey As List(Of Guid) = New List(Of Guid)
                arlDataKey = arlHasil(16).Split(";")
                For Each Key As String In arlDataKey
                    arrayDataKey.Add(New Guid(Key))
                Next
                plot.GeominId = arrayDataKey
            Else
                plot.GeominId = New List(Of Guid)
            End If


            plot.SetFtirColorConfiguration()
            plot.CopyToClipboard(True, Array)

            CopyGrafikToTable(mField, iTableId, True)

            plot = Nothing
        End Sub

        Private Sub CreateGrafikOrganic(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            'Dim plot As CTCOrganicsChartBar

            'plot = New CTCOrganicsChartBar ' CType(GetFtirControlObject("CTCOrganicChartPlot"), ICTCChartPlot)
            'Dim Array As List(Of String) = New List(Of String)

            ''Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=RWEB_Login;Password=power;Initial Catalog=FTIRDB_Sample;Data Provider=SQLOLEDB")
            ''Array.Add("UserID={EB7773D3-B17D-11D5-A285-000039DC3080}")
            ''Array.Add("HoleId={a58c7ea7-bf1b-4e2d-a666-9703ad841a60}")
            ''Array.Add("UnitSystem=ImperialUnits_Id")
            ''Array.Add("UserSet=1")
            ''Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
            ''Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
            ''Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")

            'Dim strHoleID As String = String.Empty
            'Dim strDisplayUnits As String = String.Empty
            'Dim strUserId As String = String.Empty
            'Dim strDataset As String = String.Empty

            'Dim arlCustomParameterValueEnter() As String
            'arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            'Dim arlHasil() As String
            'ReDim arlHasil(7)

            ''"Cuttings=" & Chr(13) & "R-SWC=" & Chr(13) & "P-SWC=" & Chr(13) & "Coring=" & Chr(13) & "Other=" & Chr(13) & _
            ''"Alkane=" & Chr(13) & "Aromatic="
            'Dim intI As Integer = 0
            'For Each CustomParameterValue In arlCustomParameterValueEnter
            '    Dim arlCustomParameterSD() As String
            '    arlCustomParameterSD = CustomParameterValue.Split("=")

            '    arlHasil(intI) = arlCustomParameterSD(1)

            '    intI += 1
            'Next

            'If MainWindow.CurrentWellDefinition Is Nothing Then
            '    strHoleID = Me.TemplateState.MainDocumentState.HoleID
            '    strDisplayUnits = String.Empty
            'Else
            '    strHoleID = MainWindow.CurrentWellDefinition.HoleId
            '    strDisplayUnits = MainWindow.CurrentWellDefinition.WellUom
            'End If

            'strUserId = ucBaseEditor.MainWindow.Repository.CurrentUser.UserId


            'Array.Add("ConnectionString=Provider=MSDataShape.1;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed)
            'Array.Add("UserID={" & strUserId & "}")
            'Array.Add("HoleId={" & strHoleID & "}")
            'Array.Add("UnitSystem=" & strDisplayUnits & "")
            'Array.Add("UserSet=1")
            'Array.Add("Dataset={EB77739C-B17D-11D5-A285-000039DC3080}")
            'Array.Add("RWEBFolder=C:\Program Files (x86)\RWEB5")
            'Array.Add("LicenseFolder=C:\Program Files (x86)\RWEB5")

            'plot.Cuttings = Convert.ToBoolean(arlHasil(0))
            'plot.RSWC = Convert.ToBoolean(arlHasil(1))
            'plot.PSWC = Convert.ToBoolean(arlHasil(2))
            'plot.Coring = Convert.ToBoolean(arlHasil(3))
            'plot.Other = Convert.ToBoolean(arlHasil(4))

            'plot.Alkane = Convert.ToBoolean(arlHasil(5))
            'plot.Aromatic = Convert.ToBoolean(arlHasil(6))

            'plot.DataKey = arlHasil(7)

            'plot.SetFtirColorConfiguration()
            'plot.CopyToClipboard(True, Array)

            'CopyGrafikToTable(mField, iTableId, True)

            'plot = Nothing
        End Sub

        Private Sub CreatedGrafikWellSketch(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim objWellsketch As IWellsketch
            Dim obj As New WellsketchObject
            objWellsketch = obj.CreateWellsketch("objWellsketch")

            Dim cripto As New TextUtility.Cryptograph
            Dim strKoneksiDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)

            Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & strKoneksiDesc ' My.Settings.LastConnectionStringUsed '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=sa;Password=P@ssw0rd;Initial Catalog=RWEB_MARK;Data Provider=SQLOLEDB"

            'objWell.CurrentWellId = MainWindow.CurrentWellDefinition.WellId  'Guid_Empty
            'objWell.CurrentHoleId = "A58C7EA7-BF1B-4E2D-A666-9703AD841A60"   'Guid_Empty
            'objWell.CurrentUserSet = 1 'CInt(sUserSet)
            'objWell.CurrentDataSource = "EB77739C-B17D-11D5-A285-000039DC3080"
            'objWell.CurrentDisplayUnit = ""
            'objWell.CurrentUserName = "Operations"
            'objWell.GasVisible = True
            'objWell.MLGasVisible = False

            Dim strHoleID As String = String.Empty
            Dim strDisplayUnits As String = String.Empty

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            Dim arlHasil() As String
            ReDim arlHasil(0)

            '"GraphTypeName= " & Chr(13) & "GraphSurveyName= " & Chr(13) & "UserSetName= " & Chr(13) & "Formation= " & Chr(13) & "Point= " & Chr(13) & "LockAspect= "
            Dim intI As Integer = 0
            For Each CustomParameterValue In arlCustomParameterValueEnter
                Dim arlCustomParameterSD() As String
                arlCustomParameterSD = CustomParameterValue.Split("=")

                arlHasil(intI) = arlCustomParameterSD(1)

                intI += 1
            Next

            If MainWindow.CurrentWellDefinition Is Nothing Then
                strHoleID = Me.TemplateState.MainDocumentState.HoleID
                strDisplayUnits = String.Empty
            Else
                strHoleID = MainWindow.CurrentWellDefinition.HoleId
                strDisplayUnits = MainWindow.CurrentWellDefinition.WellUom
            End If

            'objWell.DrawWell("{" & strHoleID & "}", strKoneksi) ' & My.Settings.LastConnectionStringUsed)
            With objWellsketch
                .ConnectionString = strKoneksi
                .HoleId = "{" & strHoleID & "}"
                .DisplayUnit = strDisplayUnits
                .UserSetID = arlHasil(0)
                .ViewWellsketch()
                .CopyToClipboard()
            End With

            'objWell.CopyToClipboard()

            CopyGrafikToTable(mField, iTableId)

            objWellsketch = Nothing
            obj = Nothing
        End Sub

        Private Sub CreatedGrafikPlatform(ByVal mField As MergeField, ByVal iPlatformType As Integer, ByRef iTableId As Integer, ByVal sPlatformName As String)
            Dim cripto As New TextUtility.Cryptograph
            Dim strKoneksiDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)

            Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & strKoneksiDesc
            'Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=sa;Password=P@ssw0rd;Initial Catalog=RWEB_MARK;Data Provider=SQLOLEDB"
            Dim objPlatform As IPlatform
            Dim objPObject As PlatformObject

            If iPlatformType = 1 Then 'Platform Layout
                objPObject = New PlatformObject
                objPlatform = objPObject.CreatePlatformLayout("objPObject")
                objPlatform.ConnectionString = strKoneksi
                objPlatform.PlatformID = "{" & sPlatformName & "}"

                objPlatform.ViewPlatformLayout()
                objPlatform.CopyToClipboard()

            ElseIf iPlatformType = 2 Then 'Platform Spider
                objPObject = New PlatformObject
                objPlatform = objPObject.CreatePlatformSpider("objPObject")
                objPlatform.ConnectionString = strKoneksi
                objPlatform.PlatformID = "{" & sPlatformName & "}"

                objPlatform.ViewPlatformLayout()
                objPlatform.CopyToClipboard()
            End If

            CopyGrafikToTable(mField, iTableId)

            objPlatform = Nothing
            objPObject = Nothing
        End Sub

        Private Sub CreatedGrafikSurvey(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            'Dim obj As New SurveyObject
            Dim WellSketch2 As ISurvey
            Dim obj As New SurveyObject
            WellSketch2 = obj.CreateSurvey("WellSketch2")
            'Dim objSurvey As ISurvey
            'Dim obj As New SurveyObject
            'objSurvey = obj.CreateSurvey("objSurvey")

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            Dim arlHasil() As String
            ReDim arlHasil(5)

            '"GraphTypeName= " & Chr(13) & "GraphSurveyName= " & Chr(13) & "UserSetName= " & Chr(13) & "Formation= " & Chr(13) & "Point= " & Chr(13) & "LockAspect= "
            Dim intI As Integer = 0
            For Each CustomParameterValue In arlCustomParameterValueEnter
                Dim arlCustomParameterSD() As String
                arlCustomParameterSD = CustomParameterValue.Split("=")

                arlHasil(intI) = arlCustomParameterSD(1)

                intI += 1
            Next

            If arlHasil(0).ToString.Trim <> "" Then
                If arlHasil(1).ToString.Trim <> "" Then
                    Dim cripto As New TextUtility.Cryptograph
                    Dim strKoneksiDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)

                    Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & strKoneksiDesc
                    'Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=sa;Password=P@ssw0rd;Initial Catalog=RWEB_MARK;Data Provider=SQLOLEDB"
                    Dim bHasil As Boolean = False
                    With WellSketch2 'objSurvey
                        .ConnectionString = strKoneksi

                        If MainWindow.CurrentWellDefinition Is Nothing Then
                            .WellID = Me.TemplateState.MainDocumentState.WellId
                            .WellName = String.Empty
                            .DisplayUnit = String.Empty
                        Else
                            .WellID = MainWindow.CurrentWellDefinition.WellId
                            .WellName = MainWindow.CurrentWellDefinition.WellName
                            .DisplayUnit = MainWindow.CurrentWellDefinition.WellUom
                        End If

                        'WellSketch2.GraphTypeName = "True Vertical Depth"
                        'WellSketch2.GraphSurveyName = "MWD"
                        'WellSketch2.UserSetName = "Wellsite Geologists"
                        'WellSketch2.Formation = True
                        'WellSketch2.Point = True
                        'WellSketch2.LockAspect = True

                        .GraphTypeName = arlHasil(0).ToString.Trim
                        .GraphSurveyID = arlHasil(1).ToString.Trim
                        .UserSetID = arlHasil(2).ToString.Trim
                        .Formation = IIf(arlHasil(3).ToString.Trim = "True", True, False)
                        .Point = IIf(arlHasil(4).ToString.Trim = "True", True, False)
                        .LockAspect = IIf(arlHasil(5).ToString.Trim = "True", True, False)

                        .ViewSurvey()
                        .CopyToClipboard()
                    End With

                    CopyGrafikToTable(mField, iTableId)
                End If
            End If

            WellSketch2 = Nothing 'objSurvey = Nothing
            obj = Nothing
        End Sub

        Private Sub CreatedGrafikSixAM(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim objSixAM As ISixAM
            Dim obj As New SixAMObject
            objSixAM = obj.CreateSixAM("objSixAM")

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            Dim arlHasil() As String
            ReDim arlHasil(3)

            '"Show6AMSeries= " & Chr(13) & "ShowMidnightSeries= " & Chr(13) & "ShowLessonsSeries= " & Chr(13) & "ShowAllLabels= "
            Dim intI As Integer = 0
            For Each CustomParameterValue In arlCustomParameterValueEnter
                Dim arlCustomParameterSD() As String
                arlCustomParameterSD = CustomParameterValue.Split("=")

                arlHasil(intI) = arlCustomParameterSD(1)

                intI += 1
            Next

            If arlHasil(0).ToString.Trim <> "" Then
                Dim cripto As New TextUtility.Cryptograph
                Dim strKoneksiDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)

                Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & strKoneksiDesc
                'Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=sa;Password=P@ssw0rd;Initial Catalog=RWEB_MARK;Data Provider=SQLOLEDB"
                Dim bHasil As Boolean = False
                With objSixAM
                    .ConnectionString = strKoneksi

                    If MainWindow.CurrentWellDefinition Is Nothing Then
                        .WellId = Me.TemplateState.MainDocumentState.WellId
                        .HoleId = Me.TemplateState.MainDocumentState.HoleID
                    Else
                        .WellId = MainWindow.CurrentWellDefinition.WellId
                        .HoleId = MainWindow.CurrentWellDefinition.HoleId
                    End If

                    .Show6AMSeries = IIf(arlHasil(0).ToString.Trim = "True", True, False)
                    .ShowMidnightSeries = IIf(arlHasil(1).ToString.Trim = "True", True, False)
                    .ShowLessonsSeries = IIf(arlHasil(2).ToString.Trim = "True", True, False)
                    .ShowAllLabels = IIf(arlHasil(3).ToString.Trim = "True", True, False)

                    .ViewSixAMLayout()
                    .CopyToClipboard()

                End With

                CopyGrafikToTable(mField, iTableId)
            End If


            objSixAM = Nothing
            obj = Nothing


        End Sub

        Private Sub CreatedGrafikHorner(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim objHorner As IHorner
            Dim obj As New HornerObject
            objHorner = obj.CreateHorner("objHorner")

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            Dim arlHasil() As String
            ReDim arlHasil(5)

            '"PlotType=" & Chr(13) & "BHT=" & Chr(13) & "PlotTemp=" & Chr(13) & "Normalize="
            Dim intI As Integer = 0
            For Each CustomParameterValue In arlCustomParameterValueEnter
                Dim arlCustomParameterSD() As String
                arlCustomParameterSD = CustomParameterValue.Split("=")

                arlHasil(intI) = arlCustomParameterSD(1)

                intI += 1
            Next

            If arlHasil(0).ToString.Trim <> "" Then
                Dim splitMudDate() As String = Split(arlHasil(0).ToString.Trim, ";")

                If splitMudDate(1).ToString.Trim <> String.Empty Then
                    Dim cripto As New TextUtility.Cryptograph
                    Dim strKoneksiDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)

                    Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & strKoneksiDesc
                    'Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=sa;Password=P@ssw0rd;Initial Catalog=RWEB_MARK;Data Provider=SQLOLEDB"

                    Dim bHasil As Boolean = False
                    With objHorner
                        .ConnectionString = strKoneksi

                        If MainWindow.CurrentWellDefinition Is Nothing Then
                            .WellID = Me.TemplateState.MainDocumentState.WellId
                            .HoleID = Me.TemplateState.MainDocumentState.HoleID
                            .WellName = String.Empty
                            .DisplayUnit = Me.TemplateState.MainDocumentState.UomType
                        Else
                            .WellID = MainWindow.CurrentWellDefinition.WellId
                            .HoleID = MainWindow.CurrentWellDefinition.HoleId
                            .WellName = MainWindow.CurrentWellDefinition.WellName
                            .DisplayUnit = MainWindow.CurrentWellDefinition.WellUom
                        End If


                        '.BHT = "ShellMethod"
                        '.PlotType = "GradientPlot"
                        '.PlotTemp = "Surface"
                        '.Normalize = False

                        .AutoSuiteAndMudDate = arlHasil(0).ToString.Trim
                        .PlotType = arlHasil(1).ToString.Trim
                        .BHT = arlHasil(2).ToString.Trim
                        .PlotTemp = arlHasil(3).ToString.Trim
                        .Normalize = IIf(arlHasil(4).ToString.Trim = "True", True, False)
                        .NormalizeCalculate = arlHasil(5).ToString.Trim

                        .ViewHorner()
                        .CopyToClipboard()
                    End With

                    CopyGrafikToTable(mField, iTableId)
                End If
            End If

            objHorner = Nothing
            obj = Nothing
        End Sub

        Private Sub CreatedGrafikPressure(ByVal mField As MergeField, ByRef iTableId As Integer, ByVal sCustomParameterValue As String)
            Dim objPressure As IPressure
            Dim obj As New PressureObject
            objPressure = obj.CreatePressure("objPressure")

            Dim arlCustomParameterValueEnter() As String
            arlCustomParameterValueEnter = sCustomParameterValue.Split(Chr(13))

            Dim arlHasil() As String
            ReDim arlHasil(3)

            '"Suite=" & Chr(13) & "Run=" & Chr(13) & "View="
            Dim intI As Integer = 0
            For Each CustomParameterValue In arlCustomParameterValueEnter
                Dim arlCustomParameterSD() As String
                arlCustomParameterSD = CustomParameterValue.Split("=")

                arlHasil(intI) = arlCustomParameterSD(1)

                intI += 1
            Next

            If arlHasil(0).ToString.Trim <> "" Then
                Dim cripto As New TextUtility.Cryptograph
                Dim strKoneksiDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)

                Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & strKoneksiDesc
                'Dim strKoneksi As String = "Provider=MSDataShape.1;Data Provider=SQLOLEDB;Persist Security Info=True;" & My.Settings.LastConnectionStringUsed '"Provider=MSDataShape.1;Persist Security Info=True;Data Source=ACER-PC\SQL_2008;User ID=sa;Password=P@ssw0rd;Initial Catalog=RWEB_MARK;Data Provider=SQLOLEDB"
                Dim bHasil As Boolean = False
                With objPressure
                    .ConnectionString = strKoneksi

                    If MainWindow.CurrentWellDefinition Is Nothing Then
                        .HoleId = Me.TemplateState.MainDocumentState.HoleID
                        .DisplayUnit = String.Empty
                    Else
                        .HoleId = MainWindow.CurrentWellDefinition.HoleId
                        .DisplayUnit = MainWindow.CurrentWellDefinition.WellUom
                    End If

                    .SuiteId = UCase(arlHasil(0).ToString.Trim)
                    .RunId = UCase(arlHasil(1).ToString.Trim)
                    .ViewId = UCase(arlHasil(2).ToString.Trim)
                    .ViewPressure()
                    .CopyToClipboard()

                End With

                CopyGrafikToTable(mField, iTableId)
            End If

            objPressure = Nothing
            obj = Nothing

        End Sub

        Private Sub LoadGrafik(ByVal iGrafikType As Integer, ByVal mField As MergeField, ByVal iTableId As Integer, ByVal iCount As Integer, Optional ByVal rep As DataRepository = Nothing)
            If iGrafikType = 1 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreatedGrafikWellSketch(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreatedGrafikWellSketch(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 2 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreatedGrafikSixAM(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreatedGrafikSixAM(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 3 Then
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                Dim sPlatformType As String = String.Empty
                Dim sPlatformName As String = String.Empty
                Dim iPlatformType As Integer = 0

                Dim arlCustomParameterValueEnter() As String
                arlCustomParameterValueEnter = CustomParameterValue.Split(Chr(13))

                Dim arlHasil() As String
                ReDim arlHasil(1)

                '"Suite=" & Chr(13) & "Run=" & Chr(13) & "View="
                Dim intI As Integer = 0
                For Each CustomParameterValue In arlCustomParameterValueEnter
                    Dim arlCustomParameterSD() As String
                    arlCustomParameterSD = CustomParameterValue.Split("=")

                    arlHasil(intI) = arlCustomParameterSD(1)

                    intI += 1
                Next


                'Dim arlCustomParameterValueEnter() As String
                'arlCustomParameterValueEnter = CustomParameterValue.Split("=")
                sPlatformType = arlHasil(0) ' arlCustomParameterValueEnter(1).Trim
                sPlatformName = arlHasil(1)

                If sPlatformType = "" Then
                    iPlatformType = 1
                Else
                    If sPlatformType.Trim = "Slot Layout" Then
                        iPlatformType = 1
                    ElseIf sPlatformType.Trim = "Spider Plot" Then
                        iPlatformType = 2
                    Else
                        iPlatformType = 1
                    End If
                End If


                If mField.Text = "<<CustomField>>" Then
                    CreatedGrafikPlatform(mField, iPlatformType, iTableId, sPlatformName)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreatedGrafikPlatform(mField, iPlatformType, iTableId, sPlatformName)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 4 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreatedGrafikSurvey(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreatedGrafikSurvey(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 5 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreatedGrafikPressure(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreatedGrafikPressure(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 6 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreatedGrafikHorner(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreatedGrafikHorner(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "


            ElseIf iGrafikType = 7 Then
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                If mField.Text = "<<CustomField>>" Then
                    'txControl.Focus()
                    'For intI As Integer = 0 To 2
                    '    InsertSectionBreak(SectionBreakType.SectionBreakAtNewPage)
                    'Next

                    Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList("FTiRMineralogyData")
                    For Each ReportParameter In bc.FirstReportParameterList
                        If ReportParameter.HoleIdKey = Me.TemplateState.MainDocumentState.HoleID Then
                            If ReportParameter.MineralogyChart Then
                                CreateGrafikMineralogy(mField, iTableId, CustomParameterValue)
                                Exit For
                            End If
                        End If
                    Next
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikMineralogy(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 8 Then
                'Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                ''Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                'If mField.Text = "<<CustomField>>" Then
                '    Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList("FTiROrganicData")
                '    For Each ReportParameter In bc.FirstReportParameterList
                '        If ReportParameter.HoleIdKey = Me.TemplateState.MainDocumentState.HoleID Then
                '            If ReportParameter.OrganicChart Then
                '                CreateGrafikOrganic(mField, iTableId, CustomParameterValue)
                '                Exit For
                '            End If
                '        End If
                '    Next

                '    If iTableId > 0 Then
                '        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                '    End If
                'Else
                '    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                '    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                '        CreateGrafikOrganic(mField, iTableId, CustomParameterValue)
                '        If iTableId > 0 Then
                '            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                '        End If
                '        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                '    End If
                'End If
                mField.Text = " "
            ElseIf iGrafikType = 9 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikMineralogyPlot(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikMineralogyPlot(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
            ElseIf iGrafikType = 10 Then
                ''Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                'Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'If mField.Text = "<<CustomField>>" Then
                '    CreateGrafikOrganicPlot(mField, iTableId, CustomParameterValue)
                '    If iTableId > 0 Then
                '        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                '    End If
                'Else
                '    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                '    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                '        CreateGrafikOrganicPlot(mField, iTableId, CustomParameterValue)
                '        If iTableId > 0 Then
                '            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                '        End If
                '        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                '    End If
                'End If
                mField.Text = " "

            ElseIf iGrafikType = 11 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikTDC(mField, iTableId, CustomParameterValue)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikTDC(mField, iTableId, CustomParameterValue)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "

            ElseIf iGrafikType = 12 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikLWDPieChart(mField, iTableId, CustomParameterValue, rep)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikLWDPieChart(mField, iTableId, CustomParameterValue, rep)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "

            ElseIf iGrafikType = 13 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikWirelinePressurePieChart(mField, iTableId, CustomParameterValue, rep)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikWirelinePressurePieChart(mField, iTableId, CustomParameterValue, rep)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "

            ElseIf iGrafikType = 14 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikWirelineLoogingPieChart(mField, iTableId, CustomParameterValue, rep)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikWirelineLoogingPieChart(mField, iTableId, CustomParameterValue, rep)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "

                'Add YFC20230905 === Add Company Logo ===================
            ElseIf iGrafikType = 15 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikLogoDefault(mField, iTableId, CustomParameterValue, rep)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikLogoDefault(mField, iTableId, CustomParameterValue, rep)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "

            ElseIf iGrafikType = 16 Then
                Dim CustomParameterValue As String = Me.CustomsCollection(iCount).CustomFieldCustomParameter
                'Jika mField.Text = "<<CustomField>>" Maka Populate Grafik
                If mField.Text = "<<CustomField>>" Then
                    CreateGrafikLogoDefault(mField, iTableId, CustomParameterValue, rep, True)
                    If iTableId > 0 Then
                        Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                    End If
                Else
                    'Jika DropdownIsCheckedCustom = True Maka Populate Grafik
                    If Me.CustomsCollection(iCount).CustomFieldIsCheckedCustom Then
                        CreateGrafikLogoDefault(mField, iTableId, CustomParameterValue, rep, True)
                        If iTableId > 0 Then
                            Me.CustomsCollection(iCount).CustomFieldTableID = iTableId
                        End If
                        'Jika tidak refresh simpan customfieldlist untuk  hapus tabel    
                    End If
                End If
                mField.Text = " "
                'Add YFC20230905 === Add Company Logo ===================
            End If


        End Sub

        Private Sub CreatedCopytoClipboard(ByVal appField As ApplicationField) ', ByRef isCheckedCustomField As Boolean)
            'ShowWellScketch(appField)
            Dim mField = New MergeField(appField)
            Dim iTableId As Integer = 0


            Dim currentWell = MainWindow.Repository.CurrentWell
            If currentWell IsNot Nothing AndAlso Me.LivePreview Then
                For intC As Integer = 0 To Me.CustomsCollection.Count - 1
                    If Me.CustomsCollection(intC).FieldId = appField.ID Then
                        If Not Me.CustomsCollection(intC).CustomFieldTypeKey Is Nothing And Not Me.CustomsCollection(intC).CustomFieldObjectKey Is Nothing Then
                            Select Case Me.CustomsCollection(intC).CustomFieldTypeKey.Trim
                                Case "1" 'Wellscketch
                                    Select Case Me.CustomsCollection(intC).CustomFieldObjectKey.Trim
                                        Case "1" 'WellSketch
                                            LoadGrafik(1, mField, iTableId, intC)
                                        Case "2" '6 AM
                                            LoadGrafik(2, mField, iTableId, intC)
                                        Case "3" 'Platform
                                            LoadGrafik(3, mField, iTableId, intC)
                                        Case "4" 'Survey
                                            LoadGrafik(4, mField, iTableId, intC)
                                        Case "5" 'Pressure
                                            LoadGrafik(5, mField, iTableId, intC)
                                        Case "6" 'Horner
                                            LoadGrafik(6, mField, iTableId, intC)

                                        Case "7" 'Mineralogy Chart
                                            LoadGrafik(7, mField, iTableId, intC)

                                        Case "8" 'Organic Chart
                                            'LoadGrafik(8, mField, iTableId, intC)

                                        Case "9" 'Mineralogy Plots
                                            LoadGrafik(9, mField, iTableId, intC)
                                        Case "10" 'Mineralogy Plots
                                            'LoadGrafik(10, mField, iTableId, intC)
                                        Case "11"
                                            LoadGrafik(11, mField, iTableId, intC)

                                        Case "12"
                                            LoadGrafik(12, mField, iTableId, intC, MainWindow.Repository)

                                        Case "13"
                                            LoadGrafik(13, mField, iTableId, intC, MainWindow.Repository)

                                        Case "14"
                                            LoadGrafik(14, mField, iTableId, intC, MainWindow.Repository)

                                            'Add YFC20230905 === Add Company Logo ======================
                                        Case "15"
                                            LoadGrafik(15, mField, iTableId, intC, MainWindow.Repository)

                                        Case "16"
                                            LoadGrafik(16, mField, iTableId, intC, MainWindow.Repository)
                                            'Add YFC20230905 === Add Company Logo ======================
                                    End Select
                            End Select
                        Else
                            NotifyDropdownErrorMessage("Please Fill Dropdown Type and Dropdown Object in Parameter CustomField.")
                            mField.Text = " "
                        End If
                    End If
                Next
            Else
                NotifyDropdownErrorMessage("")
                FieldNameIsCheckedCustom(appField, mField)
            End If
        End Sub

        Private Sub FieldNameIsCheckedCustom(ByVal appField As ApplicationField, ByVal mField As MergeField) ', ByRef isCheckedCustomField As Boolean)
            For intC As Integer = 0 To Me.CustomsCollection.Count - 1
                If Me.CustomsCollection(intC).FieldId = appField.ID Then
                    If Me.CustomsCollection(intC).CustomFieldIsCheckedCustom Then
                        mField.Text = mField.Name
                    End If
                    clearCustomFieldTableList(Me.CustomsCollection(intC).CustomFieldIsCheckedCustom, Me.CustomsCollection(intC).CustomFieldTableID) 'appField.ID)
                End If
            Next
        End Sub
        '------------------------------------------------------------------------------------------------------------------------------------

        Public Sub DoMerge(Optional ByVal publishing As Boolean = False, Optional ByVal oldFileName As String = "", Optional ByVal fileName As String = "", Optional ByVal repository As DataRepository = Nothing)
            'Dim errorMessageCollection As ArrayList = New ArrayList


            Me.Merging = True
            ucBaseEditor.MainWindow.Cursor = Input.Cursors.Wait
            Me.txControl.AllowUndo = False

            'YFC 20121211
            Dim blnCustomField As Boolean = False
            Dim blnIsCheckedCustomField As Boolean = False

            Me.FlipDisplay(EditorDisplayMode.MessageMode, "Performing Data Merge...")
            Try

                Dim startingInputPositionLocation = txControl.InputPosition.Location
                ''//ARS-Task-999c
                'If startingInputPositionLocation = Nothing Then
                '    startingInputPositionLocation = txControl.InputPosition.Location
                'End If


                If Me.TemplateState Is Nothing Then
                    Exit Sub
                End If

                Dim wellID As String = String.Empty
                Select Case Me.TemplateState.MainDocumentState.DocType
                    Case DocumentType.MasterTemplate
                        If Not MainWindow.CurrentWellDefinition Is Nothing Then
                            wellID = MainWindow.CurrentWellDefinition.WellId
                        End If

                    Case DocumentType.Template
                        wellID = DocumentWellDefinition.WellId
                End Select

                'merge headers and footers
                For Each s As Section In txControl.Sections
                    s.Select()

                    'YFC 20121030
                    'Merge Application Field diubah process Loopingnya
                    'Karena ketika di publish ada remove application fieldnya
                    Dim intCount As Integer = 0
                    Dim blnIsRTF As Boolean = False
                    'For intJ As Integer = 0 To Me.txControl.ApplicationFields.Count - 1
                    '    Dim appField As TextField
                    '    appField = Me.txControl.TextFields(intJ)
                    '    Dim mField = New MergeField(appField)
                    '    Dim a As String = mField.Name.Trim
                    'Next
                    For intI As Integer = 0 To Me.txControl.ApplicationFields.Count - 1
                        Dim appField As ApplicationField
                        appField = Me.txControl.ApplicationFields(intCount)

                        'If publishing Then
                        '    appField = Me.txControl.ApplicationFields(intCount)
                        'Else
                        '    appField = Me.txControl.ApplicationFields(intI)
                        'End If

                        '---------------------------------------------------------------------------
                        'Update YFC 20130701
                        '---------------------------------------------------------------------------
                        If appField.Name.Trim = "<<CustomField>>" Then
                            Me.CreatedCopytoClipboard(appField)

                            'For intII As Integer = 0 To 2
                            '    txControl.Focus()
                            '    InsertSectionBreak(SectionBreakType.SectionBreakAtNewPage)
                            'Next

                        Else
                            Me.MergeApplicationField(appField, wellID, publishing, blnIsRTF)
                        End If
                        '---------------------------------------------------------------------------

                        'Me.MergeApplicationField(appField, wellID, publishing, blnIsRTF)

                        If publishing Then
                            If Not blnIsRTF Then
                                intCount += 1
                            End If
                            blnIsRTF = False
                        End If

                        'If publishing Then
                        '    If Not blnIsRTF Then
                        '        blnIsRTF = False
                        '        intCount += 1
                        '    End If
                        'End If
                    Next


                    For Each hf In From headerFooter In s.HeadersAndFooters.Cast(Of HeaderFooter)()
                                   Where headerFooter.ApplicationFields IsNot Nothing

                        hf.Activate()

                        For Each appField In hf.ApplicationFields.Cast(Of ApplicationField)()
                            Me.MergeApplicationField(appField, wellID)
                        Next

                        hf.Deactivate()
                    Next
                Next

                'merge text frames
                For Each appField In From t In txControl.TextFrames.Cast(Of TextFrame)()
                                     Where t.ApplicationFields IsNot Nothing
                                     From f In t.ApplicationFields.Cast(Of ApplicationField)()
                                     Select f

                    Me.MergeApplicationField(appField, wellID)
                Next

                If publishing And Me.LivePreview Then
                    'Me.clearRTFTableList()
                    'errorMessageCollection = New ArrayList



                    Me.MergeAllTablesForPublish() 'repository)


                    'ElseIf Me.LivePreview Then
                    '    Me.MergeAllTablesForPreview()

                Else
                    'If Me.TemplateState.MainDocumentState.DocType = DocumentType.MasterTemplate Then
                    '    Me.TemplateState.MainDocumentState.WellId = Nothing
                    '    Me.TemplateState.MainDocumentState.HoleID = Nothing
                    'End If

                    'errorMessageCollection = New ArrayList

                    Me.ReloadTemplate(oldFileName, fileName, repository)

                    'Me.clearRTFTableList()  '//ARS-20111114

                    'Utilities.RemoveAllPreviewTables(txControl)
                    'Me.UnmergeAllTables()

                End If

                Try
                    Me.txControl.InputPosition = New InputPosition(startingInputPositionLocation)
                Catch
                    Me.txControl.InputPosition = New InputPosition(1)
                End Try

                'Dim strMessage As String = ShowMessage(errorMessageCollection)
                'If strMessage <> String.Empty Then
                '    MsgBox(String.Format("Unable to do merge error - {0}", strMessage.ToString))
                'End If

            Catch ex As Exception
                'MsgBox(String.Format("Unable to do merge error - {0}", ex.GetType().Name & " " & ex.ToString))
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            Finally
                Me.txControl.AllowUndo = True
                Me.FlipDisplay(EditorDisplayMode.EditorMode, String.Empty)
                Me.Merging = False
                ucBaseEditor.MainWindow.Cursor = Input.Cursors.Arrow
            End Try
        End Sub

        Private Function ShowMessage(ByVal messageError As Exception) As String
            Dim strMessage As String = String.Empty
            Dim aritmeticExc As ArithmeticException = New ArithmeticException
            Dim argumentExc As ArgumentException = New ArgumentException
            Dim argumentNullExc As ArgumentNullException = New ArgumentNullException
            Dim argumentOutOfRangeExc As ArgumentOutOfRangeException = New ArgumentOutOfRangeException
            Dim formatExc As FormatException = New FormatException
            Dim evaluateExc As EvaluateException = New EvaluateException
            Dim invalidOperationExc As InvalidOperationException = New InvalidOperationException
            Dim invalidCastExc As InvalidCastException = New InvalidCastException
            Dim invalidCommandTreeExc As InvalidCommandTreeException = New InvalidCommandTreeException
            Dim invalidConstraintExc As InvalidConstraintException = New InvalidConstraintException
            Dim invalidEnumArgumentExc As InvalidEnumArgumentException = New InvalidEnumArgumentException
            Dim invalidExpressionExc As InvalidExpressionException = New InvalidExpressionException
            Dim invalidProgramExc As InvalidProgramException = New InvalidProgramException
            Dim invalidWmpVersionExc As InvalidWmpVersionException = New InvalidWmpVersionException



            If messageError.GetType().Name = argumentExc.GetType().Name Then
                strMessage = strMessage & " Argument  Test " & vbCrLf
            ElseIf messageError.GetType().Name = argumentNullExc.GetType().Name Then
                strMessage = strMessage & " Aritmetic Test " & vbCrLf
            ElseIf messageError.GetType().Name = argumentOutOfRangeExc.GetType().Name Then
                strMessage = strMessage & " Aritmetic Test " & vbCrLf
            ElseIf messageError.GetType().Name = aritmeticExc.GetType().Name Then
                strMessage = strMessage & " Aritmetic Test " & vbCrLf
            ElseIf messageError.GetType().Name = formatExc.GetType().Name Then
                strMessage = strMessage & " Format Test " & vbCrLf
            ElseIf messageError.GetType().Name = evaluateExc.GetType().Name Then
                strMessage = strMessage & " Evaluate Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidOperationExc.GetType().Name Then
                strMessage = strMessage & " Invalid Operation Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidCastExc.GetType().Name Then
                strMessage = strMessage & " Invalid Cast Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidCommandTreeExc.GetType().Name Then
                strMessage = strMessage & " Invalid Command Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidConstraintExc.GetType().Name Then
                strMessage = strMessage & " Invalid Constraint Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidEnumArgumentExc.GetType().Name Then
                strMessage = strMessage & " Invalid Enum Argument Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidExpressionExc.GetType().Name Then
                strMessage = strMessage & " Invalid Expression Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidProgramExc.GetType().Name Then
                strMessage = strMessage & " Invalid Program Test " & vbCrLf
            ElseIf messageError.GetType().Name = invalidWmpVersionExc.GetType().Name Then
                strMessage = strMessage & " Invalid Wmp Version Test " & vbCrLf
            Else
                strMessage = strMessage & messageError.Message() & vbCrLf
            End If
            Return strMessage
        End Function

        'Private Function ShowMessage(ByVal arrayMessageCollecton As ArrayList) As String
        '    Dim strMessage As String = String.Empty
        '    For intI As Integer = 0 To arrayMessageCollecton.Count - 1
        '        If arrayMessageCollecton(intI).GetType().Name = "ArgumentException" Then
        '            strMessage = strMessage & " Argument  Test " & vbCrLf
        '        ElseIf arrayMessageCollecton(intI).GetType().Name = "InvalidOperationException" Then
        '            strMessage = strMessage & " Invalid Operation Test " & vbCrLf
        '        End If
        '    Next


        '    Return strMessage
        'End Function

        'Public Sub DoMerge(Optional ByVal publishing As Boolean = False)
        '    Me.Merging = True
        '    ucBaseEditor.MainWindow.Cursor = Input.Cursors.Wait
        '    Me.txControl.AllowUndo = False


        '    Me.FlipDisplay(EditorDisplayMode.MessageMode, "Performing Data Merge...")
        '    Try

        '        Dim startingInputPositionLocation = txControl.InputPosition.Location
        '        ''//ARS-Task-999c
        '        'If startingInputPositionLocation = Nothing Then
        '        '    startingInputPositionLocation = txControl.InputPosition.Location
        '        'End If


        '        If Me.TemplateState Is Nothing Then
        '            Exit Sub
        '        End If

        '        Dim wellID As String = String.Empty
        '        Select Case Me.TemplateState.MainDocumentState.DocType
        '            Case DocumentType.MasterTemplate
        '                If Not MainWindow.CurrentWellDefinition Is Nothing Then
        '                    wellID = MainWindow.CurrentWellDefinition.WellId
        '                End If

        '            Case DocumentType.Template
        '                wellID = DocumentWellDefinition.WellId
        '        End Select

        '        'merge headers and footers
        '        For Each s As Section In txControl.Sections
        '            s.Select()

        '            For Each appField In Me.txControl.ApplicationFields.Cast(Of ApplicationField)()
        '                Me.MergeApplicationField(appField, wellID)
        '            Next

        '            For Each hf In From headerFooter In s.HeadersAndFooters.Cast(Of HeaderFooter)()
        '                           Where headerFooter.ApplicationFields IsNot Nothing

        '                hf.Activate()

        '                For Each appField In hf.ApplicationFields.Cast(Of ApplicationField)()
        '                    Me.MergeApplicationField(appField, wellID, publishing, blnIsRTF)
        '                Next

        '                hf.Deactivate()
        '            Next
        '        Next

        '        'merge text frames
        '        For Each appField In From t In txControl.TextFrames.Cast(Of TextFrame)()
        '                             Where t.ApplicationFields IsNot Nothing
        '                             From f In t.ApplicationFields.Cast(Of ApplicationField)()
        '                             Select f

        '            Me.MergeApplicationField(appField, wellID)
        '        Next

        '        If publishing Then
        '            Me.MergeAllTablesForPublish()
        '        ElseIf Me.LivePreview Then
        '            Me.MergeAllTablesForPreview()
        '        Else
        '            Me.clearRTFTableList()  '//ARS-20111114

        '            Utilities.RemoveAllPreviewTables(txControl)
        '            Me.UnmergeAllTables()



        '        End If

        '        Try
        '            Me.txControl.InputPosition = New InputPosition(startingInputPositionLocation)
        '        Catch
        '            Me.txControl.InputPosition = New InputPosition(1)
        '        End Try

        '    Catch ex As Exception
        '        MsgBox(String.Format("Unable to do merge error - {0}", ex.ToString))
        '    Finally
        '        Me.txControl.AllowUndo = True
        '        Me.FlipDisplay(EditorDisplayMode.EditorMode, String.Empty)
        '        Me.Merging = False
        '        ucBaseEditor.MainWindow.Cursor = Input.Cursors.Arrow
        '    End Try
        'End Sub

        Private Sub useSelectedDatasetForMerge(ByVal mt As MergeTable)
            Try
                '//ARS-Task-999
                'untuk memfilter hanya selected dataset yang akan dipopulate di template.
                'jika mergeTable.Parameterlist.Count = 0 -> populate ParameterList dari TemplateState
                'jika mergeTable.Parameterlist.Count <> -> tidak perlu di sync, krn sudah ter-sync 
                If mt.ParameterList IsNot Nothing Then                              '//tambahan utk menghindari error null
                    If mt.ParameterList.Count = 0 Then
                        If Me.TemplateState.DataTablesList IsNot Nothing Then       '//tambahan utk menghindari error null
                            For Each sTableState In Me.TemplateState.DataTablesList
                                If sTableState.ControlIdentifier = mt.DataTableID Then
                                    mt.ParameterList.Clear()
                                    If sTableState.ParameterList IsNot Nothing Then '//tambahan utk menghindari error null
                                        For Each sParam In sTableState.ParameterList
                                            mt.ParameterList.Add(New DatasetParameter(sParam.ParameterKey, sParam.ParameterDescription, sParam.Include))
                                        Next
                                        Exit For
                                    Else
                                        Debug.Print("catch")
                                    End If
                                End If
                            Next
                        Else
                            Debug.Print("catch")
                        End If
                    End If
                Else
                    Debug.Print("catch")
                End If
                ''//end of ARS-Task-999
            Catch ex As Exception
                Throw New Exception("Detail Error: " & ex.Message, ex)

            End Try




        End Sub

        'Private Sub MergeAllTablesForPreview()
        '    Utilities.EnsureAllTablesHaveIDs(Me.txControl)

        '    For Each mergeTable In From mt In Me.MergeTableList
        '        Where mt.CurrentTableDefinitionState = TextUtility.MergeTable.TableDefinitionState.Definition

        '        'YFC 20120530
        '        'RefreshParameterTemplateWithTemplateLoad(mergeTable)
        '        useSelectedDatasetForMerge(mergeTable)

        '        Me.TableFieldsProgressBar.Maximum = Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize)

        '        Dim dataTbl As DataTable = MainWindow.Repository.CurrentWell.GetTableData(mergeTable.DataTableName, mergeTable.ParameterList)

        '        If dataTbl IsNot Nothing Then
        '            If mergeTable.TableType = MergeTableType.Chart Then
        '                If dataTbl.Rows.Count > 0 Then
        '                    Me.AddChartField(mergeTable, 600, 500, True, "chart1", dataTbl)
        '                End If
        '            Else
        '                If mergeTable.IsRepeatingTable Then
        '                    Me.MergeGroupTableData(dataTbl, mergeTable)
        '                Else
        '                    Me.MergeTableData(dataTbl, mergeTable)
        '                End If
        '            End If


        '            mergeTable.CurrentTableDefinitionState = mergeTable.TableDefinitionState.Data
        '        End If

        '        Me.AddProcessedTable(mergeTable)
        '    Next
        'End Sub

        'Private headerFormat As TableCellFormat
        'Private detailFormat As TableCellFormat

        'Private Sub Test(ByVal obj As TXTextControl.Table)
        '    headerFormat = New TableCellFormat
        '    detailFormat = New TableCellFormat
        '    'headerFormat.BackColor = Color.Red

        '    For Each row As TXTextControl.TableRow In obj.Rows
        '        If row.Row = 1 Then
        '            'row.CellFormat = headerFormat
        '            headerFormat.BackColor = row.CellFormat.BackColor
        '        End If

        '        If row.Row = 2 Then
        '            detailFormat.BackColor = row.CellFormat.BackColor
        '        End If

        '    Next

        '    'For Each coloum As TXTextControl.TableColumn In obj.Columns

        '    'Next

        '    'For Each cell As TXTextControl.TableCell In obj.Cells
        '    '    Dim row As Integer = cell.Row
        '    '    Dim col As Integer = cell.Column

        '    '    Dim cellformat As TableCellFormat = cell.CellFormat
        '    '    'Dim textformat As style  

        '    'Next


        'End Sub

        Public Function UpdateMergeTable(ByVal mergeTable As MergeTable, Optional ByVal blnChart As Boolean = False) As MergeTable
            Try
                Dim targetTable = Tables.GetTableByID(txControl, mergeTable.DataTableID)
                Tables.RemoveTable(txControl, targetTable)

                Dim selectionStart As Integer = txControl.Selection.Start
                If selectionStart = 0 Then
                    txControl.Selection.Start = txControl.Selection.Start
                    txControl.Selection.Length = 0
                    txControl.Selection.Text = " "
                End If

                If mergeTable.TableType = MergeTableType.CrossTab Then
                    txControl.Selection.Start = txControl.Selection.Start
                Else
                    If mergeTable.TableType = MergeTableType.Chart Then
                        txControl.Selection.Start = txControl.Selection.Start
                        txControl.Selection.Length = 0
                        txControl.Selection.Text = " "
                    End If

                    txControl.Selection.Start = txControl.Selection.Start - 1
                End If
                txControl.Selection.Length = 0

                Dim FieldDefinitionCollection As ObservableCollection(Of FieldDefinition)
                Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseClass(mergeTable.DataTableName)
                FieldDefinitionCollection = FieldDefinition.GenerateDefinitions(bc)

                Dim mt As MergeTable = Nothing
                If FieldDefinitionCollection.Count > 0 Then
                    Dim filterID As String = String.Empty
                    For intI As Integer = 0 To bc.DatasetParameterList.Count - 1
                        filterID = bc.DatasetParameterList(intI).ParameterKey

                        For intK As Integer = 0 To mergeTable.ParameterList.Count - 1
                            If filterID.Trim = mergeTable.ParameterList(intK).ParameterKey.Trim Then
                                bc.DatasetParameterList(intI).Include = mergeTable.ParameterList(intK).Include
                                Exit For
                            End If
                        Next
                    Next

                    Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Table, FieldDefinitionCollection, bc.DatasetParameterList)
                    msg.RepeatingTable = True
                    msg.GroupColumnName = "Grouped"
                    msg.FormattedTable = True
                    If blnChart Then
                        msg.TableType = MergeTableType.Chart
                    Else
                        msg.TableType = MergeTableType.CrossTab
                    End If
                    msg.TableDatabaseName = FieldDefinitionCollection(0).TableName

                    mt = updateInsertTable(msg, mergeTable.DataTableID)
                End If

                Return mt
            Catch ex As Exception
                Throw New Exception("Detail Error: " & ex.Message, ex)

            End Try

        End Function

        'Public Function UpdateMergeTable(ByVal mergeTable As MergeTable, Optional ByVal blnChart As Boolean = False) As MergeTable
        '    Dim targetTable = Tables.GetTableByID(txControl, mergeTable.DataTableID)
        '    'Test(targetTable)

        '    Tables.RemoveTable(txControl, targetTable)


        '    ''Dim parentTable As TXTextControl.Table = txControl.Tables.GetItem(mergeTable.DataTableID)
        '    Dim selectionStart As Integer = txControl.Selection.Start
        '    If selectionStart = 0 Then
        '        txControl.Selection.Text = " "
        '    Else
        '        txControl.Selection.Start = txControl.Selection.Start - 1
        '        txControl.Selection.Length = 0
        '        txControl.Selection.Text = " "

        '        txControl.Selection.Start = txControl.Selection.Start + 1
        '    End If

        '    If mergeTable.TableType = MergeTableType.CrossTab Then
        '        txControl.Selection.Start = txControl.Selection.Start
        '    Else
        '        txControl.Selection.Start = txControl.Selection.Start - 1
        '    End If

        '    txControl.Selection.Length = 0

        '    ''Dim parentTable As TXTextControl.Table = txControl.Tables.GetItem(mergeTable.DataTableID)
        '    ''txControl.Selection.Start = parentTable.Cells.GetItem(dataTbl.Rows.Count, dataTbl.Columns.Count).Start - 1

        '    ''Dim blnHapusTable As Boolean = False
        '    ''blnHapusTable = RWebReporting.RWebReportingWindow.DeleteFieldItemCommand

        '    Dim FieldDefinitionCollection As ObservableCollection(Of FieldDefinition)
        '    Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseClass(mergeTable.DataTableName)
        '    FieldDefinitionCollection = FieldDefinition.GenerateDefinitions(bc)

        '    ''Dim intIndex As Integer = 0
        '    ''For Each IncludeTrue In bc.DatasetParameterList

        '    ''    IncludeTrue.Include = mergeTable.ParameterList(intIndex).Include

        '    ''    intIndex += 1
        '    ''Next

        '    Dim mt As MergeTable = Nothing
        '    If FieldDefinitionCollection.Count > 0 Then
        '        Dim filterID As String = String.Empty
        '        For intI As Integer = 0 To bc.DatasetParameterList.Count - 1
        '            filterID = bc.DatasetParameterList(intI).ParameterKey

        '            For intK As Integer = 0 To mergeTable.ParameterList.Count - 1
        '                If filterID.Trim = mergeTable.ParameterList(intK).ParameterKey.Trim Then
        '                    bc.DatasetParameterList(intI).Include = mergeTable.ParameterList(intK).Include
        '                    Exit For
        '                End If
        '            Next
        '        Next


        '        Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Table, FieldDefinitionCollection, bc.DatasetParameterList)
        '        msg.RepeatingTable = True
        '        msg.GroupColumnName = "Grouped"
        '        msg.FormattedTable = True
        '        'Add YFC 20100706
        '        If blnChart Then
        '            msg.TableType = MergeTableType.Chart
        '        Else
        '            msg.TableType = MergeTableType.CrossTab
        '        End If

        '        msg.TableDatabaseName = FieldDefinitionCollection(0).TableName

        '        mt = updateInsertTable(msg, mergeTable.DataTableID)
        '    End If

        '    'Dim mt As MergeTable = Nothing

        '    'Dim table As TXTextControl.Table = Tables.GetTableByID(txControl, mergeTable.DataTableID)
        '    'For Each row As TXTextControl.TableRow In table.Rows
        '    '    If row.Row = 1 Then
        '    '        row.CellFormat = headerFormat
        '    '    Else
        '    '        row.CellFormat = detailFormat
        '    '    End If

        '    'Next

        '    Return mt
        'End Function

        'Private Function updateInsertTable(ByVal msg As InsertItemMessage, ByVal newTableId As Integer) As MergeTable
        '    'Dim newTableId = Wrapper.FindUnusedTableID(Me.txControl)

        '    Dim blnFlagGrandTotal As Boolean

        '    'Determine if a Header row is to be created
        '    Dim tblAdded As Boolean = False

        '    'a grouped table
        '    blnFlagGrandTotal = True

        '    If msg.TableType = MergeTableType.CrossTab And (msg.TableDatabaseName = "LessonByCategoryCrosstab" Or msg.TableDatabaseName = "LessonByFormationCrosstab") Then
        '        tblAdded = Me.txControl.Tables.Add(3, msg.FieldDefCol.Count, newTableId)

        '        'Untuk Chart
        '    ElseIf msg.TableType = MergeTableType.Chart Then
        '        'txControl.Selection.Start += 2
        '        'txControl.Selection.Length = 0
        '        tblAdded = Me.txControl.Tables.Add(1, 1, newTableId)
        '    Else
        '        tblAdded = Me.txControl.Tables.Add(2, msg.FieldDefCol.Count, newTableId)
        '    End If
        '    'tblAdded = Me.txControl.Tables.Add(3, msg.FieldDefCol.Count, newTableId)

        '    If txControl.Tables.GetItem(newTableId) Is Nothing Then
        '        Throw New Exception("Unable to create table")
        '    End If

        '    'check if inside another table
        '    If tblAdded Then
        '        Dim newTable As Table = txControl.Tables.GetItem(newTableId)
        '        Dim parentTable = newTable.OuterTable
        '        If parentTable IsNot Nothing Then
        '            Throw New Exception("Unable to create a table inside a Template Table")
        '        End If
        '    End If

        '    'Create a MergeTable object 
        '    Dim mt = New MergeTable(newTableId, msg, Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate)
        '    mt.IsRepeatingTable = msg.RepeatingTable
        '    'Add YFC 20120703
        '    mt.TableType = msg.TableType


        '    'format preformatted group tables
        '    'Do the formatting of formatted table
        '    If msg.FormattedTable Then

        '        Dim newTable As Table = txControl.Tables.GetItem(newTableId)
        '        Dim colIndex As Integer
        '        Dim rowIndex As Integer

        '        If msg.TableType = MergeTableType.Chart Then
        '            'colIndex = 1
        '            'rowIndex = 1

        '            'txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '            'txControl.Selection.Length = 0


        '            'Dim newField As TextField = New TextField()
        '            'newField.ID = newTableId + 91
        '            'newField.Name = String.Format("<<{0}>>", "GrafikChart")
        '            'newField.Text = String.Format("<<{0}>>", "GrafikChart")

        '            'newField.DoubledInputPosition = True
        '            'newField.ShowActivated = True
        '            'newField.Editable = False

        '            'Me.txControl.Selection.Text = ""
        '            'Me.txControl.Selection.Length = 0
        '            'Me.txControl.TextFields.Add(newField)

        '            'txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '            'txControl.Selection.Length = Len(newField.Text)

        '            'txControl.Selection.FontName = "Arial"
        '            'txControl.Selection.FontSize = 180
        '            'txControl.Selection.Bold = False

        '            ''Dim targetTable = Tables.GetTableByID(txControl, newTableId)
        '            ''Tables.RemoveTable(txControl, targetTable)

        '        Else

        '            CrossTabStyle(msg, newTable)

        '            colIndex = 1
        '            rowIndex = 1

        '            For Each td As FieldDefinition In msg.FieldDefCol
        '                newTable.Cells.GetItem(rowIndex, colIndex).Text = td.DisplayColumnHeader

        '                CrossTabStyle(msg, newTable, False, td, rowIndex, colIndex, False)


        '                ''YFC 20130314
        '                'txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '                'txControl.Selection.Length = Len(td.DisplayColumnHeader)
        '                'txControl.Selection.Italic = True
        '                'txControl.Selection.Bold = True
        '                ''YFC 20130314

        '                colIndex += 1
        '            Next

        '            'add textFields
        '            colIndex = 1
        '            rowIndex = 2
        '            For Each td As FieldDefinition In msg.FieldDefCol
        '                txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '                txControl.Selection.Length = 0
        '                Me.InsertGroupTextField(mt, td, newTableId)


        '                CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)

        '                ''YFC 20130314
        '                'txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '                'txControl.Selection.Length = Len(td.Text)
        '                'txControl.Selection.Italic = False
        '                'txControl.Selection.Bold = False
        '                'txControl.Selection.Underline = True
        '                ''YFC 20130314

        '                colIndex += 1
        '            Next

        '            If msg.TableType = MergeTableType.CrossTab And (msg.TableDatabaseName = "LessonByCategoryCrosstab" Or msg.TableDatabaseName = "LessonByFormationCrosstab") Then
        '                blnFlagGrandTotal = True
        '                colIndex = 1
        '                rowIndex = 3

        '                For Each td As FieldDefinition In msg.FieldDefCol
        '                    If colIndex = 1 Then
        '                        newTable.Cells.GetItem(rowIndex, colIndex).Text = "Grand Total"
        '                        CrossTabStyle(msg, newTable, False, td, rowIndex, colIndex, False)
        '                    Else
        '                        If mt.DataTableName = "LessonByCategoryCrosstab" Then
        '                            If colIndex >= 4 Then
        '                                txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '                                txControl.Selection.Length = 0

        '                                Me.InsertGroupTextField(mt, td, newTableId, blnFlagGrandTotal)

        '                                CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)
        '                            End If
        '                        ElseIf mt.DataTableName = "LessonByFormationCrosstab" Then
        '                            If colIndex >= 5 Then
        '                                txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
        '                                txControl.Selection.Length = 0

        '                                Me.InsertGroupTextField(mt, td, newTableId, blnFlagGrandTotal)

        '                                CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)
        '                            End If


        '                        End If

        '                    End If

        '                    colIndex += 1
        '                Next
        '            End If

        '        End If

        '    End If

        '    'Me.txControl.Selection.Start += 1
        '    'Me.txControl.Selection.Length = 0
        '    'Me.txControl.Selection.Text = "Gelo Siah"

        '    'Me.TemplateState.DataTablesList.Add(mt.XMLTableState)

        '    'mt.FormatTable(Me.txControl, Me.txControl.Tables.GetItem(newTableId))

        '    'Me.txControl.ClearUndo()
        '    'Me.txControl.AllowUndo = True

        '    'Me.lastUsedDocumentID = newTableId

        '    Return mt
        'End Function

        Private Function updateInsertTable(ByVal msg As InsertItemMessage, ByVal newTableId As Integer) As MergeTable
            Try
                Dim blnFlagGrandTotal As Boolean

                'Determine if a Header row is to be created
                Dim tblAdded As Boolean = False

                'a grouped table
                blnFlagGrandTotal = True

                If msg.TableType = MergeTableType.CrossTab And (msg.TableDatabaseName = "LessonByCategoryCrossTab" Or msg.TableDatabaseName = "LessonByFormationCrossTab") Then
                    tblAdded = Me.txControl.Tables.Add(3, msg.FieldDefCol.Count, newTableId)
                    'Untuk Chart
                ElseIf msg.TableType = MergeTableType.Chart Then
                    tblAdded = Me.txControl.Tables.Add(1, 1, newTableId)
                Else
                    tblAdded = Me.txControl.Tables.Add(2, msg.FieldDefCol.Count, newTableId)
                End If

                If txControl.Tables.GetItem(newTableId) Is Nothing Then
                    Throw New Exception("Unable to create table")
                End If

                'check if inside another table
                If tblAdded Then
                    Dim newTable As Table = txControl.Tables.GetItem(newTableId)
                    Dim parentTable = newTable.OuterTable
                    If parentTable IsNot Nothing Then
                        Throw New Exception("Unable to create a table inside a Template Table")
                    End If
                End If

                'Create a MergeTable object 
                Dim mt = New MergeTable(newTableId, msg, Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate)
                mt.IsRepeatingTable = msg.RepeatingTable
                mt.TableType = msg.TableType

                'format preformatted group tables
                'Do the formatting of formatted table
                If msg.FormattedTable Then
                    Dim newTable As Table = txControl.Tables.GetItem(newTableId)
                    Dim colIndex As Integer
                    Dim rowIndex As Integer

                    If msg.TableType = MergeTableType.Chart Then
                    Else
                        CrossTabStyle(msg, newTable)

                        colIndex = 1
                        rowIndex = 1

                        For Each td As FieldDefinition In msg.FieldDefCol
                            newTable.Cells.GetItem(rowIndex, colIndex).Text = td.DisplayColumnHeader

                            CrossTabStyle(msg, newTable, False, td, rowIndex, colIndex, False)

                            colIndex += 1
                        Next

                        'add textFields
                        colIndex = 1
                        rowIndex = 2
                        For Each td As FieldDefinition In msg.FieldDefCol
                            txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                            txControl.Selection.Length = 0
                            Me.InsertGroupTextField(mt, td, newTableId)


                            CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)

                            colIndex += 1
                        Next

                        If msg.TableType = MergeTableType.CrossTab And (msg.TableDatabaseName = "LessonByCategoryCrossTab" Or msg.TableDatabaseName = "LessonByFormationCrossTab") Then
                            blnFlagGrandTotal = True
                            colIndex = 1
                            rowIndex = 3

                            For Each td As FieldDefinition In msg.FieldDefCol
                                If colIndex = 1 Then
                                    newTable.Cells.GetItem(rowIndex, colIndex).Text = "Grand Total"
                                    CrossTabStyle(msg, newTable, False, td, rowIndex, colIndex, False)
                                Else
                                    If mt.DataTableName = "LessonByCategoryCrossTab" Then
                                        If colIndex >= 4 Then
                                            txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                                            txControl.Selection.Length = 0

                                            Me.InsertGroupTextField(mt, td, newTableId, blnFlagGrandTotal)

                                            CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)
                                        End If
                                    ElseIf mt.DataTableName = "LessonByFormationCrossTab" Then
                                        If colIndex >= 5 Then
                                            txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                                            txControl.Selection.Length = 0

                                            Me.InsertGroupTextField(mt, td, newTableId, blnFlagGrandTotal)

                                            CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)
                                        End If


                                    End If

                                End If

                                colIndex += 1
                            Next
                        End If
                    End If

                End If

                'Me.TemplateState.DataTablesList.Add(mt.XMLTableState)

                'mt.FormatTable(Me.txControl, Me.txControl.Tables.GetItem(newTableId))

                'Me.txControl.ClearUndo()
                'Me.txControl.AllowUndo = True

                'Me.lastUsedDocumentID = newTableId

                Return mt
            Catch ex As Exception
                'Throw ex
                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try

        End Function

        Private Function dtChart(ByVal dataTable As DataTable) As DataTable
            Dim dt As DataTable
            Dim dc As DataColumn

            dt = New DataTable("dtResulChart")
            For intI As Integer = 0 To dataTable.Columns.Count - 1
                dc = New DataColumn(dataTable.Columns(intI).ColumnName)
                dc.DataType = dataTable.Columns(intI).DataType
                dt.Columns.Add(dc)
            Next

            Return dt
        End Function

        Private Sub MergeAllTablesForPublish() 'Optional ByVal dataRepository As DataRepository = Nothing)
            Try
                'Dim obj As ViewModels.DataExplorer.DataExplorerViewModel.InsertTableCrossTabFieldCommand
                'Dim colIndex As Integer
                'For Each col In obj.MModel.PreviewList.Columns
                '    Dim boundProperty As String = col.ColumnName

                '    Dim definition = Aggregate def In obj.MModel.WorkingFieldDefinitionCollection
                '                     Where def.Include AndAlso def.ColumnName.Equals(boundProperty)
                '                     Into FirstOrDefault()

                '    If definition IsNot Nothing Then
                '        definition.Position = colIndex
                '    End If

                '    colIndex += 1
                'Next

                If My.Settings.CategoryTemplate = "RWEB5" Then
                    'Jika Source dari RWEB 5 maka ubah setting parameternya berdasarkan yang dipassing (Disini Passing Core ID)
                    If My.Settings.SourceDefaultTemplate = "Coring" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastCoreID, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("Coring") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "FormationTops" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastUserSet, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("FormationTops") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                            
                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "PlatformSlot" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastPlatformNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("PlatformSlotLocationDetail") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "SurveyReport" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastSurveyNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("SurveyDetails") Or item.DataTableName.Contains("SurveyHeader") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "DGRReport" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastDGRNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("DGRHeader") Or item.DataTableName.Contains("DGROperationsSummary") Or item.DataTableName.Contains("DGROperationsSummary") Or item.DataTableName.Contains("DGRLithologyIntervals") Or item.DataTableName.Contains("DGRLithology") Or item.DataTableName.Contains("DGRHydrocarbonFluorescence") Or item.DataTableName.Contains("DGRGasSummary") Or item.DataTableName.Contains("DGRGasSummaryPeakOnly") Or item.DataTableName.Contains("DGRGasSummaryBackgroundOnly") Or item.DataTableName.Contains("DGRGasSummaryOther") Or item.DataTableName.Contains("DGRCalcimetry") Or item.DataTableName.Contains("DGRGeologists") Or item.DataTableName.Contains("DGRFTIRBrittleness") Or item.DataTableName.Contains("DGRFTiRMineralogy") Or item.DataTableName.Contains("DGRFTiROrganic") Or item.DataTableName.Contains("DGRFTIRThermal") Or item.DataTableName.Contains("DGRBiostratigraphy") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            ElseIf item.DataTableName.Contains("WirelineWaterBasedMud") Or item.DataTableName.Contains("WirelineOilBasedMud") Or item.DataTableName.Contains("WirelineRunSummaryData") Then
                                item.ParameterList = MainWindow.Repository.CurrentWell.GetWirelineParametersForRWEB5()
                            ElseIf item.DataTableName.Contains("WirelineHornerSummary") Then
                                item.ParameterList = MainWindow.Repository.CurrentWell.GetGeothermalGradientParametersForRWEB5()
                            Else
                                If item.ParameterList.Count > 0 Then
                                    For Each param As DatasetParameter In item.ParameterList
                                        param.Include = True
                                    Next
                                End If
                            End If

                        Next
                   
                    ElseIf My.Settings.SourceDefaultTemplate = "SWCShots" Or My.Settings.SourceDefaultTemplate = "SWCDescription" Or My.Settings.SourceDefaultTemplate = "RotaryShots" Or My.Settings.SourceDefaultTemplate = "RotaryDescription" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.ParameterList.Count >= 0 Then
                                item.ParameterList = dataSetParameterListRWEB5
                            End If
                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "OperationalDiary" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("Wireline") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "SamplingReportDetail" Or My.Settings.SourceDefaultTemplate = "SamplingReportSummary" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("Wireline") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "MWDFEWD" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                        dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("LWD") Then
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next


                    ElseIf My.Settings.SourceDefaultTemplate = "LessonsLearnedCategory" Or My.Settings.SourceDefaultTemplate = "LessonsLearnedFormation" Then
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)

                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("Lesson") Then
                                dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getProjectForLessonLearnList(MainWindow.Repository.CurrentUser.UserId, MainWindow.Repository.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next

                        'Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                        'For Each item As MergeTable In MergeTableList
                        '    If item.DataTableName.Contains("LWD") Then
                        '        dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                        '        dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getLWDParameters()
                        '        If item.ParameterList.Count >= 0 Then
                        '            item.ParameterList = dataSetParameterListRWEB5
                        '        End If
                        '    End If
                        'Next

                    ElseIf My.Settings.SourceDefaultTemplate = "LoggingReport" Or My.Settings.SourceDefaultTemplate = "WirelineObserverLog" Or My.Settings.SourceDefaultTemplate = "HornerGeothermal" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("WirelineHorner") Or item.DataTableName.Contains("GeothermalGradient") Then
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getGeothermalGradientParameters(My.Settings.LastSuiteNo)
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            ElseIf item.DataTableName.Contains("Wireline") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastSuiteNo, "", True)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next

                    ElseIf My.Settings.SourceDefaultTemplate = "PressureReport" Then
                        Dim dataSetParameterRWEB5 As DatasetParameter
                        Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                        For Each item As MergeTable In MergeTableList
                            If item.DataTableName.Contains("WirelinePressure") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastRunNo, "", True)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If item.ParameterList.Count >= 0 Then
                                    item.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        Next
                    End If
                End If

                Dim mTable As MergeTable
                Dim mTableList As New ObservableCollection(Of MergeTable)
                'Dim maxEstimatedSize() As Integer
                'Dim totalMaxEstimatedSize As Long
                'Dim blnMaxEstimatedSize As Boolean = False
                'ReDim maxEstimatedSize(Me.MergeTableList.Count - 1)

                


                'totalMaxEstimatedSize = 0
                For Each mergeTable In From mt In Me.MergeTableList
                                       Where mt.CurrentTableDefinitionState = TextUtility.MergeTable.TableDefinitionState.Definition


                    ''YFC 20120530
                    If mergeTable.TableType = MergeTableType.CrossTab Then
                        Dim sGetSelectionStart As Integer = 0
                        mTable = UpdateMergeTable(mergeTable)
                        mTableList.Add(mTable)

                        'If mTable IsNot Nothing Then
                        '    totalMaxEstimatedSize = totalMaxEstimatedSize + mTable.EstimatedSize
                        'End If
                    ElseIf mergeTable.TableType = MergeTableType.Chart Then
                        mTable = UpdateMergeTable(mergeTable, True)
                        mTableList.Add(mTable)

                        'If mTable IsNot Nothing Then
                        '    totalMaxEstimatedSize = totalMaxEstimatedSize + mTable.EstimatedSize
                        'End If

                        'Else

                        '    totalMaxEstimatedSize = totalMaxEstimatedSize + Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize)
                    End If

                Next



                Dim intI As Integer = 0
                Dim intO As Integer = 0
                Dim ismTableNothing As Boolean = False
                Dim firstSelectionStart As Integer = 0
                'Dim mergeTableBefore As MergeTable
                For Each mergeTable In From mt In Me.MergeTableList
                                       Where mt.CurrentTableDefinitionState = TextUtility.MergeTable.TableDefinitionState.Definition

                    ''YFC 20120530
                    ''RefreshParameterTemplateWithTemplateLoad(mergeTable)

                    Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList(mergeTable.DataTableName)
                    mergeTable.ReportParameterList = New List(Of ReportParameter)
                    mergeTable.ReportParameterList = bc.FirstReportParameterList

                    'If dataRepository IsNot Nothing Then
                    '    mergeTable.ReportParameterList = New List(Of ReportParameter)
                    '    Dim wellObject As WellObject = dataRepository.CurrentWell
                    '    Dim preportlist As List(Of ReportParameter) = New List(Of ReportParameter)
                    '    Dim preport As ReportParameter = Nothing
                    '    preport = wellObject.GetReportShowHide(wellObject.WellDefn.HoleId)
                    '    preportlist.Add(preport)
                    '    mergeTable.ReportParameterList = preportlist
                    'End If


                    'mergeTableBefore = mergeTable
                    If mergeTable.TableType = MergeTableType.CrossTab Or mergeTable.TableType = MergeTableType.Chart Then
                        mergeTable = mTableList(intI) 'UpdateMergeTable(mergeTable)

                        If mergeTable Is Nothing Then
                            ismTableNothing = True
                        End If
                        intI += 1
                    End If

                    If Not ismTableNothing Then
                        useSelectedDatasetForMerge(mergeTable)

                        'If totalMaxEstimatedSize < Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize) Then
                        '    totalMaxEstimatedSize = Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize)
                        'End If

                        Me.TableFieldsProgressBar.Maximum = Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize) * 2 '+ 10 'totalMaxEstimatedSize

                        Dim dataTbl As DataTable = MainWindow.Repository.CurrentWell.GetTableData(mergeTable.DataTableName, mergeTable.ParameterList)

                        If dataTbl IsNot Nothing Then
                            'If mergeTable.TableType = MergeTableType.Chart Then
                            '    If dataTbl.Rows.Count > 0 Then
                            '        Me.AddChartField(mergeTable, 700, 400, True, "chart1", dataTbl, True)
                            '    End If
                            'Else
                            '    If mergeTable.IsRepeatingTable Then
                            '        Me.MergeGroupTableData(dataTbl, mergeTable, True)
                            '    Else
                            '        Me.MergeTableData(dataTbl, mergeTable)
                            '    End If
                            'End If

                            If mergeTable.TableType = MergeTableType.Chart Then
                                If dataTbl.Rows.Count > 0 Then
                                    If mergeTable.DataTableName = "LWDServiceCrossTab" Then
                                        Dim flagCreateChart As String = String.Empty
                                        Dim dr As DataRow
                                        Dim serviceCoName As String = String.Empty
                                        Dim dtNew As DataTable = dtChart(dataTbl)


                                        For intCount As Integer = 0 To dataTbl.Rows.Count - 1
                                            flagCreateChart = dataTbl.Rows(intCount)(0).ToString.Trim()
                                            If flagCreateChart.Trim = "Total" Then
                                                dr = dtNew.NewRow()
                                                For intCol As Integer = 0 To dtNew.Columns.Count - 1
                                                    dr(dtNew.Columns(intCol).ColumnName) = dataTbl.Rows(intCount)(intCol).ToString()
                                                Next
                                                dtNew.Rows.Add(dr)
                                                dtNew.AcceptChanges()

                                                Me.AddChartField(mergeTable, 600, 500, True, "chart1", dtNew, True, serviceCoName)
                                                dtNew.Clear()

                                                'If intCount < dataTbl.Rows.Count - 1 Then
                                                '    InsertTableForChart(mergeTable.DataTableID)
                                                'End If
                                                serviceCoName = String.Empty
                                            Else
                                                If serviceCoName = String.Empty Then
                                                    serviceCoName = dataTbl.Rows(intCount)(0).ToString()
                                                End If

                                                dr = dtNew.NewRow()
                                                For intCol As Integer = 0 To dtNew.Columns.Count - 1
                                                    dr(dtNew.Columns(intCol).ColumnName) = dataTbl.Rows(intCount)(intCol).ToString()
                                                Next
                                                dtNew.Rows.Add(dr)
                                                dtNew.AcceptChanges()
                                            End If
                                        Next

                                        Dim targetTable = Tables.GetTableByID(txControl, mergeTable.DataTableID)
                                        Tables.RemoveTable(txControl, targetTable)
                                    Else
                                        Me.AddChartField(mergeTable, 600, 500, True, "chart1", dataTbl, True)
                                    End If

                                    'Me.AddChartField(mergeTable, 600, 500, True, "chart1", dataTbl, True)
                                End If
                            Else
                                If mergeTable.IsRepeatingTable Then
                                    Me.MergeGroupTableData(dataTbl, mergeTable, True)
                                Else
                                    Me.MergeTableData(dataTbl, mergeTable)
                                End If
                            End If

                            mergeTable.CurrentTableDefinitionState = mergeTable.TableDefinitionState.Data
                        End If



                    End If



                    'If maxEstimatedSize(intJ) > 0 Then
                    '    If Me.TableFieldsProgressBar.Maximum > maxEstimatedSize(intJ) Then
                    '        maxEstimatedSize(intJ) = Me.TableFieldsProgressBar.Maximum
                    '    End If

                    '    Me.TableFieldsProgressBar.Maximum = maxEstimatedSize(intJ)
                    'Else
                    '    Me.TableFieldsProgressBar.Maximum = Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize)
                    'End If

                    'Me.TableFieldsProgressBar.Maximum = Me.MergeTableList.Sum(Function(mt) mt.EstimatedSize) + 10



                    ismTableNothing = False

                    'Handle mergeTable is Nothing
                    'Add YFC 20150921
                    If mergeTable IsNot Nothing Then
                        Me.AddProcessedTable(mergeTable)
                    End If

                Next
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)

            End Try

        End Sub

        'Private Sub UnmergeAllTables()
        '    For Each mergeTable In From mt In Me.MergeTableList
        '                           Where mt.CurrentTableDefinitionState = TextUtility.MergeTable.TableDefinitionState.Data

        '        Utilities.RevertMergeTable(Me.txControl, mergeTable)

        '        Me.AddProcessedTable(mergeTable)
        '    Next
        'End Sub

        Private Sub AddProcessedTable(ByVal table As MergeTable)
            _TablesProcessed.Add(table)
            Me.updateInfoPanel()
        End Sub

        Private Sub AddProcessedField(ByVal field As MergeFieldItem)
            _FieldsProcessed.Add(field)
            Me.updateInfoPanel()
        End Sub

        Private Sub updateInfoPanel()

            Me.DataFieldsProgressBar.Value = _FieldsProcessed.Count
            If My.Settings.CategoryTemplate <> "RWEB5" Then
                Me.TableFieldsProgressBar.Value = _TablesProcessed.Sum(Function(mt) mt.EstimatedSize)
            End If

            Me.informationPanel.Refresh()
        End Sub

        ''\\YFC 20120501
        Private Function ApplyFilter(ByVal plist As List(Of DatasetParameter), ByVal inKey As String) As Boolean
            If plist Is Nothing OrElse plist.Count = 0 Then
                Return True
            End If

            For Each dp As DatasetParameter In plist
                If dp.Include AndAlso dp.ParameterKey = inKey Then
                    Return True
                End If
            Next
            Return False
        End Function

        ''\\YFC 20120501
        Private Function GetPropertyDataSum(ByVal baseClassName As String, ByVal fieldName As String, ByVal plist As List(Of DatasetParameter), ByVal fd As FieldDefinition) As Double
            Try
                Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList(baseClassName)
                Dim vals As Double
                Dim hasil As Double

                'Dim realFieldName As String = fieldName.Replace("_UOM", "")
                If fieldName.EndsWith("_UOM") Then
                    Return vals
                End If

                vals = 0
                hasil = 0

                If bc IsNot Nothing Then
                    Dim recordCount = bc.PropertyList(0).BaseValues.Count

                    For i As Integer = 0 To recordCount - 1
                        'get the matching property
                        For Each bp In From p In bc.PropertyList
                            If bp.PropertyName = fieldName AndAlso bp.BaseValues.Count > 0 AndAlso ApplyFilter(plist, bp.BaseValues(i).BaseKey) AndAlso Not bp.BaseValues(i).ValueIsNull AndAlso bp.BaseType.FullName = "System.Double" Then
                                MainWindow.Repository.Convertor.GetValue(fd.LookupKey, CDbl(bp.BaseValues(i).BaseValue), MainWindow.CurrentUOMType, vals)
                                hasil = hasil + vals
                            End If
                        Next
                    Next
                End If
                Return Format(hasil, "0.00")
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Function



        'YFC 20121029
        Private Sub MergeApplicationField(ByVal appField As ApplicationField, ByVal wellID As String, Optional ByVal publishing As Boolean = False, Optional ByRef isRTF As Boolean = False)
            Try
                Dim isUseNewRTFLogic As Boolean = True  '//ARS-20111114
                'rtfTableList.Clear()

                Dim isRtfField As Boolean = False
                Dim isDeleteLabel As Boolean = False 'Add YFC 20131023


                If appField.TypeName <> "MERGEFIELD" Then
                    Exit Sub
                End If

                Dim currentMFI = Me.FieldsCollection.FirstOrDefault(Function(mf) mf.FieldId = appField.ID)

                If currentMFI Is Nothing Then
                    Exit Sub
                End If

                Dim mField = New MergeField(appField)


                Dim currentWell = MainWindow.Repository.CurrentWell
                If currentWell IsNot Nothing AndAlso Me.LivePreview Then
                    If My.Settings.CategoryTemplate = "RWEB5" Then
                        'Jika Source dari RWEB 5 maka ubah setting parameternya berdasarkan yang dipassing (Disini Passing Core ID)
                        If My.Settings.SourceDefaultTemplate = "Coring" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastCoreID, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                            If currentMFI.FieldItemDef.TableName.Contains("Coring") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                            

                        ElseIf My.Settings.SourceDefaultTemplate = "FormationTops" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastUserSet, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                            If currentMFI.FieldItemDef.TableName.Contains("FormationTops") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "PlatformSlot" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastPlatformNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                            If currentMFI.FieldItemDef.TableName.Contains("PlatformSlotLocationDetail") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "SurveyReport" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastSurveyNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                            If currentMFI.FieldItemDef.TableName.Contains("SurveyDetails") Or currentMFI.FieldItemDef.TableName.Contains("SurveyHeader") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "DGRReport" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastDGRNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                            
                            If currentMFI.FieldItemDef.TableName.Contains("DGRHeader") Or currentMFI.FieldItemDef.TableName.Contains("DGROperationsSummary") Or currentMFI.FieldItemDef.TableName.Contains("DGROperationsSummary") Or currentMFI.FieldItemDef.TableName.Contains("DGRLithologyIntervals") Or currentMFI.FieldItemDef.TableName.Contains("DGRLithology") Or currentMFI.FieldItemDef.TableName.Contains("DGRFluorescence") Or currentMFI.FieldItemDef.TableName.Contains("DGRGasSummary") Or currentMFI.FieldItemDef.TableName.Contains("DGRGasSummaryPeakOnly") Or currentMFI.FieldItemDef.TableName.Contains("DGRGasSummaryBackgroundOnly") Or currentMFI.FieldItemDef.TableName.Contains("DGRGasSummaryOther") Or currentMFI.FieldItemDef.TableName.Contains("DGRCalcimetry") Or currentMFI.FieldItemDef.TableName.Contains("DGRGeologists") Or currentMFI.FieldItemDef.TableName.Contains("DGRFTIRBrittleness") Or currentMFI.FieldItemDef.TableName.Contains("DGRFTiRMineralogy") Or currentMFI.FieldItemDef.TableName.Contains("DGRFTiROrganic") Or currentMFI.FieldItemDef.TableName.Contains("DGRFTIRThermal") Or currentMFI.FieldItemDef.TableName.Contains("DGRBiostratigraphy") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        
                        ElseIf My.Settings.SourceDefaultTemplate = "SWCShots" Or My.Settings.SourceDefaultTemplate = "SWCDescription" Or My.Settings.SourceDefaultTemplate = "RotaryShots" Or My.Settings.SourceDefaultTemplate = "RotaryDescription" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                            If currentMFI.ParameterList.Count >= 0 Then
                                currentMFI.ParameterList = dataSetParameterListRWEB5
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "OperationalDiary" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                            If currentMFI.FieldItemDef.TableName.Contains("Wireline") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                            
                        ElseIf My.Settings.SourceDefaultTemplate = "SamplingReportDetail" Or My.Settings.SourceDefaultTemplate = "SamplingReportSummary" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                            If currentMFI.FieldItemDef.TableName.Contains("Wireline") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                            

                        ElseIf My.Settings.SourceDefaultTemplate = "MWDFEWD" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter = New DatasetParameter(My.Settings.LastRunNo, "", True)
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)

                            If currentMFI.FieldItemDef.TableName.Contains("LWD") Then
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                            
                            'Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                            'If currentMFI.FieldItemDef.TableName.Contains("LWD") Then
                            '    dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                            'dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getLWDParameters()
                            '    If currentMFI.ParameterList.Count >= 0 Then
                            '        currentMFI.ParameterList = dataSetParameterListRWEB5
                            '    End If
                            'End If

                        ElseIf My.Settings.SourceDefaultTemplate = "LessonsLearnedCategory" Or My.Settings.SourceDefaultTemplate = "LessonsLearnedFormation" Then
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter) = New List(Of DatasetParameter)
                            If currentMFI.FieldItemDef.TableName.Contains("Lesson") Then
                                dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getProjectForLessonLearnList(MainWindow.Repository.CurrentUser.UserId, MainWindow.Repository.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "LoggingReport" Or My.Settings.SourceDefaultTemplate = "WirelineObserverLog" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                            If currentMFI.FieldItemDef.TableName.Contains("WirelineHornerHeader") Then
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getGeothermalGradientParameters(My.Settings.LastSuiteNo)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            ElseIf currentMFI.FieldItemDef.TableName.Contains("Wireline") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastSuiteNo, "", True)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "HornerGeothermal" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                            If currentMFI.FieldItemDef.TableName.Contains("WirelineHorner") Or currentMFI.FieldItemDef.TableName.Contains("GeothermalGradient") Then
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5 = MainWindow.Repository.CurrentWell.getGeothermalGradientParameters(My.Settings.LastSuiteNo)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            ElseIf currentMFI.FieldItemDef.TableName.Contains("Wireline") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastSuiteNo, "", True)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If

                        ElseIf My.Settings.SourceDefaultTemplate = "PressureReport" Then
                            Dim dataSetParameterRWEB5 As DatasetParameter
                            Dim dataSetParameterListRWEB5 As List(Of DatasetParameter)
                            If currentMFI.FieldItemDef.TableName.Contains("WirelinePressure") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastRunNo, "", True) 'Suite/Run (Run)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            ElseIf currentMFI.FieldItemDef.TableName.Contains("WirelineRunTable") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastRunNo, "", True) 'Suite/Run (Run)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            ElseIf currentMFI.FieldItemDef.TableName.Contains("WirelineToolTable") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastRunNo, "", True) 'Suite/Run (Run)
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If

                            ElseIf currentMFI.FieldItemDef.TableName.Contains("Wireline") Then
                                dataSetParameterRWEB5 = New DatasetParameter(My.Settings.LastSuiteNo, "", True) 'Suite
                                dataSetParameterListRWEB5 = New List(Of DatasetParameter)
                                dataSetParameterListRWEB5.Add(dataSetParameterRWEB5)
                                If currentMFI.ParameterList.Count >= 0 Then
                                    currentMFI.ParameterList = dataSetParameterListRWEB5
                                End If
                            End If
                        End If
                    End If
                    
                    Dim fd = currentMFI.FieldItemDef

                    'If fd.TableName = "GeothermalGradient" Then
                    '    MsgBox(fd.TableName)
                    'End If

                    Dim storeName = fd.TableName
                    Dim fieldName = fd.ColumnName

                    Dim dataStringValue As StringBuilder = New StringBuilder()

                    If fieldName.EndsWith("_Count") Then

                        dataStringValue.Append(currentWell.GetPropertyData(storeName, fieldName.Substring(0, fieldName.LastIndexOf("_Count")), currentMFI.ParameterList).Count)

                        ''\\YFC 20120501
                    ElseIf fieldName.EndsWith("_Sum") Then

                        dataStringValue.Append(GetPropertyDataSum(storeName, fieldName.Substring(0, fieldName.LastIndexOf("_Sum")), currentMFI.ParameterList, fd).ToString())

                        'ElseIf fieldName = "LWDCrosstab" Then
                        '    Me.txControl.Tables.Add(1, 1)
                        '    Exit Sub


                        'YFC 20131028
                    ElseIf fieldName.EndsWith("_DataLine") Then
                        Dim textDataLine As String = String.Empty
                        'Dim fieldNameDataLine As String = Replace(fieldName, "_DataLine", "")
                        For Each textData In From o In currentWell.GetPropertyData(storeName, fieldName.Substring(0, fieldName.LastIndexOf("_DataLine")), currentMFI.ParameterList)
                                             Where o IsNot Nothing AndAlso Not IsDBNull(o)
                                             Select fd.GetFormattedValue(o)

                            textDataLine = textDataLine + textData + ", "
                        Next

                        If textDataLine IsNot String.Empty Then
                            textDataLine = Mid(textDataLine, 1, Len(textDataLine) - 2)
                        End If

                        dataStringValue.Append(textDataLine)

                    ElseIf Not String.IsNullOrEmpty(fd.LookupKey) Then
                        Dim newValue As Double
                        Dim statusNull As String
                        Dim targetType As UnitConvertor.UnitMeasurmentType = MainWindow.CurrentUOMType

                        If (storeName = "GeothermalGradient" Or storeName = "GeothermalGradientCorrection" Or storeName = "GeothermalGradientNormalize") And Not fieldName.EndsWith("_UOM") Then
                            For Each lst As DatasetParameter In currentMFI.ParameterList
                                If lst.Include Then
                                    Dim strCurrentKey As String = lst.ParameterKey
                                    Dim lParam As IList(Of DatasetParameter) = New List(Of DatasetParameter)
                                    lParam.Add(lst)
                                    Dim o As List(Of Object) = currentWell.GetPropertyData(storeName, fieldName, lParam)
                                    statusNull = ""

                                    If o.Count = 0 Then
                                        statusNull = "Y"
                                        newValue = 0
                                    Else
                                        newValue = Utilities.geothermalGradientCalculation(fd, storeName, CDbl(o(0)), targetType, strCurrentKey, statusNull)
                                    End If

                                    If dataStringValue.Length > 0 Then
                                        dataStringValue.Append(vbCrLf)
                                    End If
                                    If fd.AppendSuffix AndAlso Not String.IsNullOrEmpty(fd.LookupKey) Then
                                        Dim lbl As String = MainWindow.Repository.Convertor.GetLabel(fd.LookupKey, MainWindow.CurrentUOMType)
                                        fd.Suffix = "(" + lbl + ")"
                                    End If

                                    If statusNull = "Y" Then
                                        dataStringValue.Append("N/A")
                                    Else
                                        dataStringValue.Append(Utilities.GetFormattedDoubleValue(fd, newValue))
                                    End If

                                End If
                            Next
                        Else
                            For Each o As Object In currentWell.GetPropertyData(storeName, fieldName, currentMFI.ParameterList).Where(Function(obj) obj IsNot Nothing AndAlso Not IsDBNull(obj))
                                If Not fieldName.EndsWith("_UOM") Then
                                    MainWindow.Repository.Convertor.GetValue(fd.LookupKey, o, targetType, newValue)
                                End If

                                If dataStringValue.Length > 0 Then
                                    dataStringValue.Append(vbCrLf)
                                End If
                                If fd.AppendSuffix AndAlso Not String.IsNullOrEmpty(fd.LookupKey) Then
                                    Dim lbl As String = MainWindow.Repository.Convertor.GetLabel(fd.LookupKey, MainWindow.CurrentUOMType)
                                    fd.Suffix = "(" + lbl + ")"
                                End If

                                dataStringValue.Append(Utilities.GetFormattedDoubleValue(fd, newValue))
                            Next
                        End If
                    Else

                        For Each textData In From o In currentWell.GetPropertyData(storeName, fieldName, currentMFI.ParameterList)
                                             Where o IsNot Nothing AndAlso Not IsDBNull(o)
                                             Select fd.GetFormattedValue(o)

                            'For Each textData In From o In currentWell.GetPropertyData(storeName, fieldName, b)
                            '                     Where o IsNot Nothing AndAlso Not IsDBNull(o)
                            '                     Select fd.GetFormattedValue(o)

                            If dataStringValue.Length > 0 Then
                                dataStringValue.Append(vbCrLf)
                            End If

                            If textData.StartsWith("{\rtf") OrElse textData.Contains("{\f") Then
                                If Not isUseNewRTFLogic Then
                                    textData = Utilities.GetFormattedText(textData)    '//ARS-Task-999f
                                End If

                                isRtfField = True
                            ElseIf String.IsNullOrEmpty(textData) Then
                                textData = " "
                            End If

                            If textData <> " " Then
                                Dim a As String = textData
                            End If

                            dataStringValue.Append(textData)
                        Next

                    End If

                    Try
                        If Not isUseNewRTFLogic Then
                            mField.Text = dataStringValue.ToString

                        Else

                            If isRtfField Then
                                showRTFInApplicationField(mField, dataStringValue.ToString(), publishing)

                                Debug.Print(mField.ID)
                            Else

                                'YFC 20120914
                                If dataStringValue.ToString() = "" Then
                                    mField.Text = " " & dataStringValue.ToString()

                                    'Add YFC 20131023
                                    '---------------------------------------------
                                    If storeName = "LocationDetail" Then
                                        ClearLabel(fieldName, isDeleteLabel)
                                        If isDeleteLabel Then
                                            isRtfField = True
                                            isDeleteLabel = False
                                        End If
                                    End If
                                    '---------------------------------------------
                                Else
                                    mField.Text = dataStringValue.ToString()


                                    'mField.Text.Replace(mField.Text, "<b>" + mField.Text + "</b>")
                                End If
                                'mField.Text = dataStringValue.ToString()
                            End If

                            isRTF = isRtfField

                        End If
                    Catch ex As Exception
                        mField.Text = mField.Name
                        'Logger.Log(ex)

                        Throw New Exception("Too much data to put into a table cell. Try putting the field outside a table", ex)
                        'MessageBox.Show("Too much data to put into a table cell. Try putting the field outside a table", "R-Web Reporting")
                        'mField.Text = mField.Name
                    End Try

                Else

                    mField.Text = mField.Name

                End If

                Me.AddProcessedField(currentMFI)
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try

        End Sub

        Public Sub LocateTable(ByVal tbl As MergeTable)
            txControl.Focus()

            Dim docTable As Table = txControl.Tables.GetItem(tbl.DataTableID)
            If Not docTable Is Nothing Then
                docTable.Rows.GetItem(1).Select()
            End If
        End Sub

#Region "RTF field"
        'Dim rtfTableList As List(Of Integer) = New List(Of Integer)

        'Dim rtfDocTargetStart As DocumentTarget
        'Dim rtfDocTargetEnd As DocumentTarget

        ''//ARS-20111114
        'Private Sub showRTFInApplicationField(ByVal mfield As MergeField, ByVal rtfString As String, Optional ByVal publishing As Boolean = False)

        '    Try
        '        Dim rtfBaca As RichTextBox = New RichTextBox()
        '        Dim oldSelectionStart As Integer = 0
        '        Dim firstSelectionStart As Integer = 0
        '        Dim blnIsNoTable As Boolean = True
        '        rtfBaca.Rtf = rtfString

        '        If mfield.Text.Trim = "" Then Exit Sub



        '        Dim fieldStyle As String = txControl.Selection.FormattingStyle

        '        'YFC 20121030
        '        'Create Document Target
        '        If rtfBaca.Text <> String.Empty Then
        '            'Get Length dari field name example <<DiscussTxt>>, length nya 14
        '            Dim intLength As Integer = Len(mfield.Name)

        '            'RTF Start
        '            rtfDocTargetStart = New DocumentTarget("RTFStart" + mfield.ID.ToString())
        '            txControl.InputPosition = New TXTextControl.InputPosition(mfield.Start + intLength)

        '            'oldSelectionStart adalah Get Selection Start End, Example <<DiscussTxt>>|, | = Letak Cursor
        '            oldSelectionStart = txControl.Selection.Start

        '            'firstSelectionStart adalah Get Selection Start Begin, Example |<<DiscussTxt>>, | = Letak Cursor
        '            firstSelectionStart = oldSelectionStart - intLength

        '            'Cek apakah length terakhirnya adalah vbNewLine? Jika bukan maka create vbNewLine
        '            'Dan ditambahkan juga flag untuk save document template karena ada perubahan
        '            txControl.Selection.Length = 1
        '            If txControl.Selection.Length = 0 Then
        '                txControl.Selection.Start -= 1
        '                txControl.Selection.Length = 1
        '                If txControl.Selection.Text = ">" Then
        '                    txControl.Selection.Start += 1

        '                    txControl.Selection.Length = 0
        '                    txControl.Selection.Text = vbNewLine

        '                    Me.FileManager.DocumentDirty = True

        '                End If
        '            Else
        '                If txControl.Selection.Text <> vbNewLine Then
        '                    txControl.Selection.Length = 0
        '                    txControl.Selection.Text = vbNewLine

        '                    Me.FileManager.DocumentDirty = True

        '                    txControl.Selection.Start -= 1
        '                Else
        '                    txControl.Selection.Start -= 1
        '                End If
        '            End If

        '            'Add Document Target  Start in TXControl
        '            txControl.DocumentTargets.Add(rtfDocTargetStart)

        '            'Load RTF
        '            txControl.Selection.Load(rtfString, StringStreamType.RichTextFormat)


        '            'RTF End
        '            rtfDocTargetEnd = New DocumentTarget("RTFEnd" + mfield.ID.ToString())

        '            'Add Document Target  End in TXControl
        '            txControl.DocumentTargets.Add(rtfDocTargetEnd)
        '        End If


        '        'Jika publish maka hapus application field in tx control dan hapus juga extra line nya
        '        If publishing Then
        '            Dim appF As ApplicationField
        '            appF = txControl.ApplicationFields.GetItem(mfield.ID)
        '            If Not appF Is Nothing Then
        '                txControl.ApplicationFields.Remove(appF)
        '            End If

        '            txControl.Selection.Start = firstSelectionStart - 1
        '            Dim objLine As TXTextControl.Line
        '            objLine = txControl.Lines.GetItem(firstSelectionStart - 1)
        '            txControl.Selection.Length = objLine.Length
        '            txControl.Clear()
        '         End If

        '        mfield.Text = " "

        '    Catch ex As Exception
        '        txControl.Selection.Text = "Error when showing RTF: " & ex.Message
        '    End Try
        'End Sub

        Dim rtfTableList As List(Of Integer) = New List(Of Integer)

        Dim rtfDocTargetStart As DocumentTarget
        Dim rtfDocTargetEnd As DocumentTarget

        '//ARS-20111114
        Private Sub showRTFInApplicationField(ByVal mfield As MergeField, ByVal rtfString As String, Optional ByVal publishing As Boolean = False)
            Try
                Dim rtfBaca As System.Windows.Forms.RichTextBox = New System.Windows.Forms.RichTextBox()
                Dim oldSelectionStart As Integer = 0
                Dim firstSelectionStart As Integer = 0
                Dim blnIsNoTable As Boolean = True
                rtfBaca.Rtf = rtfString

                If mfield.Text.Trim = "" Then Exit Sub


                Dim fieldStyle As String = txControl.Selection.FormattingStyle
                'txControl.Selection.FormattingStyle = fieldStyle

                'YFC 20121030
                'Create Document Target
                If rtfBaca.Text <> String.Empty Then
                    'txControl.Selection.Text = " "

                    ''Get Length dari field name example <<DiscussTxt>>, length nya 14
                    Dim intLength As Integer = Len(mfield.Name)

                    'RTF Start
                    rtfDocTargetStart = New DocumentTarget("RTFStart" + mfield.ID.ToString())
                    txControl.InputPosition = New TXTextControl.InputPosition(mfield.Start + intLength)

                    'oldSelectionStart adalah Get Selection Start End, Example <<DiscussTxt>>|, | = Letak Cursor
                    oldSelectionStart = txControl.InputPosition.TextPosition ' txControl.Selection.Start

                    'firstSelectionStart adalah Get Selection Start Begin, Example |<<DiscussTxt>>, | = Letak Cursor
                    firstSelectionStart = oldSelectionStart - intLength

                    ''Cek apakah length terakhirnya adalah vbNewLine? Jika bukan maka create vbNewLine
                    ''Dan ditambahkan juga flag untuk save document template karena ada perubahan
                    'txControl.Selection.Length = 1
                    'If txControl.Selection.Length = 0 Then
                    '    txControl.Selection.Start -= 1
                    '    txControl.Selection.Length = 1
                    '    If txControl.Selection.Text = ">" Then
                    '        txControl.Selection.Start += 1

                    '        txControl.Selection.Length = 0
                    '        txControl.Selection.Text = vbNewLine


                    '        Me.FileManager.DocumentDirty = True

                    '        'txControl.Selection.Start -= 1
                    '    End If
                    'Else
                    '    If txControl.Selection.Text <> vbNewLine Then
                    '        txControl.Selection.Length = 0
                    '        txControl.Selection.Text = vbNewLine

                    '        Me.FileManager.DocumentDirty = True

                    '        txControl.Selection.Start -= 1
                    '    Else
                    '        txControl.Selection.Start -= 1
                    '    End If
                    'End If

                    'Add Document Target  Start in TXControl
                    txControl.DocumentTargets.Add(rtfDocTargetStart)

                    'Load RTF
                    txControl.Selection.Load(rtfString, StringStreamType.RichTextFormat)


                    'RTF End
                    rtfDocTargetEnd = New DocumentTarget("RTFEnd" + mfield.ID.ToString())

                    'Add Document Target  End in TXControl
                    txControl.DocumentTargets.Add(rtfDocTargetEnd)
                End If

                'Jika publish maka hapus application field in tx control dan hapus juga extra line nya
                If publishing Then
                    'txControl.Selection.Start = firstSelectionStart - 1
                    'txControl.Selection.Length = 0
                    'txControl.Selection.Text = "Y"

                    Dim appF As ApplicationField
                    appF = txControl.ApplicationFields.GetItem(mfield.ID)
                    If Not appF Is Nothing Then
                        txControl.ApplicationFields.Remove(appF)
                    End If

                    'If rtfBaca.Text <> String.Empty Then
                    txControl.Selection.Start = firstSelectionStart - 1
                    txControl.Selection.Length = 1
                    txControl.Selection.Text = ""
                    'End If

                    'txControl.Selection.Start = firstSelectionStart - 1
                    'Dim objLine As TXTextControl.Line
                    'objLine = txControl.Lines.GetItem(firstSelectionStart - 1)
                    'txControl.Selection.Length = objLine.Length

                    'txControl.Clear()
                    'txControl.Selection.Text = ""
                End If


                'mfield.Text = "  "

            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Error when showing RTF: " & ex.Message, ex)
                'txControl.Selection.Text = "Error when showing RTF: " & ex.Message
            End Try
        End Sub

        ''//ARS-20111114
        'Private Sub showRTFInApplicationField(ByVal mfield As MergeField, ByVal rtfString As String)

        '    Try
        '        Dim rtfBaca As RichTextBox = New RichTextBox()
        '        rtfBaca.Rtf = rtfString


        '        If mfield.Text.Trim = "" Then Exit Sub
        '        Dim fieldStyle As String = txControl.Selection.FormattingStyle

        '        If rtfBaca.Text <> String.Empty Then
        '            Dim intLength As Integer = Len(mfield.Name)
        '            txControl.InputPosition = New TXTextControl.InputPosition(mfield.Start + intLength)
        '            rtfDocTargetStart = New DocumentTarget("RTFStart" + mfield.ID.ToString())
        '            txControl.DocumentTargets.Add(rtfDocTargetStart)
        '            'txControl.DocumentTargets.Add(New DocumentTarget("RTFStart" + mfield.ID.ToString()))
        '            txControl.Selection.Load(rtfString, StringStreamType.RichTextFormat)
        '            'txControl.InputPosition = New TXTextControl.InputPosition(txControl.Selection.Start - 1)
        '            'txControl.DocumentTargets.Add(New DocumentTarget("RTFEnd" + mfield.ID.ToString()))
        '            rtfDocTargetEnd = New DocumentTarget("RTFEnd" + mfield.ID.ToString())
        '            txControl.DocumentTargets.Add(rtfDocTargetEnd)
        '            'txControl.Focus()
        '            'txControl.Selection.Start = -1
        '            'txControl.Selection.Start -= 1
        '            'txControl.Clear()

        '        End If


        '        mfield.Text = ""


        '        'Dim intStart As Integer = txControl.InputPosition.TextPosition
        '        'Dim startTarget As DocumentTarget = New DocumentTarget("startTarget")
        '        'txControl.DocumentTargets.Add(startTarget)
        '        'txControl.InputPosition = New TXTextControl.InputPosition(intStart)


        '    Catch ex As Exception
        '        txControl.Selection.Text = "Error when showing RTF: " & ex.Message
        '    End Try
        'End Sub
        ''//ARS-20111114
        'Private Sub showRTFInApplicationField(ByVal mfield As MergeField, ByVal rtfString As String)
        '    'Dim dt As TXTextControl.DocumentTarget = New TXTextControl.DocumentTarget("StartRTF_" & mField.ID.ToString)

        '    If mfield.Text = "" Then Exit Sub

        '    mfield.Text = ""
        '    txControl.Selection.Start = mfield.Start + mfield.Length
        '    txControl.Selection.Length = 0

        '    Dim fieldStyle As String = txControl.Selection.FormattingStyle

        '    'Dim fileStream As New IO.FileStream("C:\emptytable.tpl", IO.FileMode.Open)
        '    'Dim rowData(fileStream.Length - 1) As Byte
        '    'fileStream.Read(rowData, 0, fileStream.Length)
        '    'fileStream.Close()
        '    'txControl.Selection.Load(rowData, TXTextControl.BinaryStreamType.WordprocessingML)

        '    'create a temporary table below mergeField that will be used for showing RTF text
        '    'this table always 1x1 table
        '    Dim tblCreated As Boolean = InsertUserTable(1, 1)
        '    If tblCreated Then
        '        Dim tbl As TXTextControl.Table = txControl.Tables.GetItem(lastUsedDocumentID)
        '        If tbl IsNot Nothing Then
        '            addRTFTableList(tbl.ID)

        '            'select area in the new table
        '            txControl.Selection.Start = tbl.Cells.GetItem(1, 1).Start - 1

        '            Try
        '                'txControl.Selection.Text = "test" + vbNewLine
        '                txControl.Selection.Load(rtfString, StringStreamType.RichTextFormat)
        '            Catch ex As Exception
        '                txControl.Selection.Text = "Error when showing RTF: " & ex.Message
        '            End Try


        '        End If
        '    End If
        'End Sub

        '//ARS-20111114
        Private Sub addRTFTableList(ByVal tableId As Integer)
            rtfTableList.Add(tableId)
        End Sub

        Dim RTFNameMaster As String = String.Empty
        Dim RTFNameDetail As String = String.Empty
        Dim RTFNameMasterReplace As String = String.Empty
        Dim RTFNameDetailReplace As String = String.Empty
        Dim PostStart As Integer
        Dim PostEnd As Integer

        'Private Sub clearRTFTableList()
        '    'YFC 20121030
        '    'Remove Document Target 
        '    For Count As Integer = 0 To txControl.DocumentTargets.Count - 1
        '        For Each docTarget1 In txControl.DocumentTargets
        '            RTFNameMaster = docTarget1.TargetName
        '            RTFNameMasterReplace = RTFNameMaster.Replace("Start", "")

        '            PostStart = docTarget1.Start
        '            txControl.DocumentTargets.Remove(docTarget1)

        '            For Each docTarget2 In txControl.DocumentTargets
        '                RTFNameDetail = docTarget2.TargetName
        '                If (RTFNameMaster.Trim() <> RTFNameDetail.Trim()) Then
        '                    RTFNameDetailReplace = RTFNameDetail.Replace("End", "")
        '                    If (RTFNameMasterReplace = RTFNameDetailReplace) Then
        '                        PostEnd = docTarget2.Start
        '                        txControl.DocumentTargets.Remove(docTarget2)

        '                        Exit For
        '                    End If
        '                End If
        '            Next

        '            'YFC 20121030
        '            'Clear RTF Text
        '            txControl.Select(PostStart - 1, PostEnd - PostStart)
        '            txControl.Selection.Text = ""
        '        Next
        '    Next

        '    rtfTableList.Clear()
        'End Sub

        'Private Sub clearRTFTableList()
        '    For Count As Integer = 0 To txControl.DocumentTargets.Count - 1
        '        For Each docTarget1 In txControl.DocumentTargets
        '            RTFNameMaster = docTarget1.TargetName
        '            RTFNameMasterReplace = RTFNameMaster.Replace("Start", "")

        '            PostStart = docTarget1.Start
        '            txControl.DocumentTargets.Remove(docTarget1)

        '            For Each docTarget2 In txControl.DocumentTargets
        '                RTFNameDetail = docTarget2.TargetName
        '                If (RTFNameMaster.Trim() <> RTFNameDetail.Trim()) Then
        '                    RTFNameDetailReplace = RTFNameDetail.Replace("End", "")
        '                    If (RTFNameMasterReplace = RTFNameDetailReplace) Then
        '                        PostEnd = docTarget2.Start
        '                        txControl.DocumentTargets.Remove(docTarget2)
        '                        Exit For
        '                    End If
        '                End If
        '            Next

        '            txControl.Select(PostStart - 1, PostEnd - PostStart)
        '            txControl.Selection.Text = ""
        '        Next
        '    Next

        'End Sub
        ''//ARS-20111114
        'Private Sub clearRTFTableList()
        '    For Each i As Integer In rtfTableList
        '        Dim tbl As TXTextControl.Table = txControl.Tables.GetItem(i)
        '        If tbl IsNot Nothing Then
        '            'txControl.Tables.Remove(tbl.ID)
        '            Tables.RemoveTable(txControl, tbl)
        '            'tbl = Nothing
        '        End If
        '    Next
        '    rtfTableList.Clear()
        'End Sub

#End Region


#Region "Merge Logic"
        'Add YFC 20120717
        'REMARK CODE AWAL TANPA ADA LWDSERVICECROSSTAB
        'Private Sub AddChartField(ByVal mergeTbl As MergeTable, ByVal Width As Integer, ByVal Height As Integer, ByVal ShowLegend As Boolean, ByVal Name As String, ByVal dtGrafik As DataTable, Optional ByVal publishing As Boolean = False)
        '    Try
        '        Dim DataPoints As String = String.Empty
        '        Dim intColoumStart As Integer = 0

        '        Dim targetTable = Tables.GetTableByID(txControl, mergeTbl.DataTableID)
        '        If targetTable Is Nothing Then
        '            Exit Sub
        '        End If

        '        Dim arlColoum() As String
        '        ReDim arlColoum(mergeTbl.TableDefCol.Count - 1)

        '        Dim index As Integer = 0
        '        For intI As Integer = 0 To mergeTbl.TableDefCol.Count - 1
        '            arlColoum(index) = Replace(mergeTbl.TableDefCol(intI).ColumnName, "Count", "")
        '            index += 1
        '        Next


        '        Dim dt As DataTable
        '        Dim dc As DataColumn
        '        Dim dr As DataRow
        '        dt = New DataTable("dtGrafik")

        '        dc = New DataColumn("Name")
        '        dc.DataType = System.Type.GetType("System.String")
        '        dt.Columns.Add(dc)

        '        dc = New DataColumn("Value")
        '        dc.DataType = System.Type.GetType("System.Double")
        '        dt.Columns.Add(dc)

        '        If mergeTbl.DataTableName = "WirelineLoggingDetailCrossTab" Then
        '            intColoumStart = 2
        '        ElseIf mergeTbl.DataTableName = "LessonByCategoryCrossTab" Then
        '            intColoumStart = 3
        '        ElseIf mergeTbl.DataTableName = "LessonByFormationCrossTab" Then
        '            intColoumStart = 4
        '        Else
        '            intColoumStart = 1
        '        End If

        '        Dim total As Double
        '        total = 0

        '        Dim hasil As Double
        '        hasil = 0

        '        If mergeTbl.DataTableName = "LessonByCategoryCrossTab" Or mergeTbl.DataTableName = "LessonByFormationCrossTab" Then
        '            For intK As Integer = 0 To dtGrafik.Rows.Count - 1
        '                For intL As Integer = intColoumStart To dtGrafik.Columns.Count - 1
        '                    total += Convert.ToDouble(dtGrafik.Rows(intK)(intL).ToString())
        '                Next
        '            Next

        '            For o As Integer = intColoumStart To dtGrafik.Columns.Count - 1
        '                dr = dt.NewRow()
        '                dr("Name") = arlColoum(o).ToString() ' "Col " + i.ToString()

        '                hasil = 0
        '                For p As Integer = 0 To dtGrafik.Rows.Count - 1
        '                    hasil += Convert.ToDouble(dtGrafik.Rows(p)(o).ToString())
        '                Next
        '                hasil = (hasil / IIf(total = 0, 1, total)) * 100

        '                dr("Value") = hasil.ToString("0.0")
        '                dt.Rows.Add(dr)
        '            Next
        '        Else
        '            Dim strColName As String = String.Empty
        '            For i As Integer = 0 To dtGrafik.Rows.Count - 1
        '                strColName = dtGrafik.Rows(i)(0)
        '                If strColName.Trim = "Total" Then
        '                    For j As Integer = intColoumStart To dtGrafik.Columns.Count - 2
        '                        total += Convert.ToDouble(dtGrafik.Rows(i)(j).ToString())
        '                    Next
        '                End If
        '            Next

        '            'For j As Integer = intColoumStart To dtGrafik.Columns.Count - 2
        '            '    total += Convert.ToDouble(dtGrafik.Rows(dtGrafik.Rows.Count - 1)(j).ToString())
        '            'Next

        '            For i As Integer = intColoumStart To dtGrafik.Columns.Count - 2

        '                dr = dt.NewRow()
        '                dr("Name") = arlColoum(i).ToString() ' "Col " + i.ToString()

        '                hasil = 0
        '                For p As Integer = 0 To dtGrafik.Rows.Count - 1
        '                    strColName = dtGrafik.Rows(p)(0)
        '                    If strColName.Trim = "Total" Then
        '                        hasil += Convert.ToDouble(dtGrafik.Rows(p)(i).ToString())
        '                    End If
        '                Next
        '                hasil = (hasil / IIf(total = 0, 1, total)) * 100

        '                'hasil = (Convert.ToDouble(dtGrafik.Rows(dtGrafik.Rows.Count - 1)(i).ToString()) / IIf(total = 0, 1, total)) * 100
        '                dr("Value") = hasil.ToString("0.0")
        '                dt.Rows.Add(dr)
        '            Next
        '        End If

        '        Dim bGetDataPoint As Boolean = False
        '        For numRows As Integer = 0 To dt.Rows.Count - 1
        '            If CDbl(dt.Rows(numRows)(1).ToString()) <> 0 Then
        '                For numCells As Integer = 0 To dt.Columns.Count - 1
        '                    DataPoints += dt.Rows(numRows)(numCells).ToString()
        '                    If (numCells < dt.Columns.Count - 1) Then DataPoints += "|"
        '                Next

        '                If (numRows < dt.Rows.Count - 1) Then DataPoints += ","
        '                bGetDataPoint = True
        '            End If
        '        Next


        '        If bGetDataPoint Then
        '            If Mid(DataPoints, Len(DataPoints), Len(DataPoints)) = "," Then
        '                DataPoints = Mid(DataPoints, 1, Len(DataPoints) - 1)
        '            End If


        '            Dim chart As TXTextControl.ApplicationField = New TXTextControl.ApplicationField(TXTextControl.ApplicationFieldFormat.MSWord,
        '                    "MERGEFIELD",
        '                     "",
        '                    New String() {
        '                        "chart:" + Name,
        '                        "\\w " + Width.ToString(),
        '                        "\\h " + Height.ToString(),
        '                        "\\l",
        '                        "\\p " + DataPoints,
        '                        "\\t " + "Doughnut"})

        '            'Dim chart As TXTextControl.ApplicationField = New TXTextControl.ApplicationField(TXTextControl.ApplicationFieldFormat.MSWord,
        '            '        "MERGEFIELD",
        '            '         "",
        '            '        New String() {
        '            '            "chart:" + Name,
        '            '            "\\w " + Width.ToString(),
        '            '            "\\h " + Height.ToString(),
        '            '            "\\l",
        '            '            "\\p " + DataPoints,
        '            '            "\\t " + "Pie"})

        '            chart.DoubledInputPosition = True
        '            txControl.ApplicationFields.Add(chart)

        '            'Fill table with string (lost string)
        '            Dim dtii As DataTable
        '            Dim dcii As DataColumn
        '            Dim drii As DataRow

        '            Dim positionTable As Integer = 0
        '            dtii = New DataTable("dtii")

        '            dcii = New DataColumn("GrafikChart")
        '            dcii.DataType = System.Type.GetType("System.String")
        '            dtii.Columns.Add(dcii)

        '            drii = dtii.NewRow()
        '            drii("GrafikChart") = ""

        '            Dim rows = Me.GetGroupedAndSortedRows(dtii, mergeTbl)
        '            Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dtii, rows, positionTable)

        '            MergeChartFields(positionTable, chart)

        '            If publishing Then
        '                Tables.RemoveTable(txControl, targetTable)

        '                'Dim objLine As TXTextControl.Line
        '                'objLine = txControl.Lines.GetItem(txControl.Selection.Start - 10)
        '                'txControl.Selection.Length = objLine.Length

        '                'txControl.Clear()
        '                'txControl.Selection.Text = ""
        '            End If
        '        End If


        '    Catch ex As Exception
        '        Throw New Exception("Detail Error: " & ex.Message, ex)

        '    End Try


        'End Sub
        'REMARK CODE AWAL TANPA ADA LWDSERVICECROSSTAB


        Private Sub AddChartField(ByVal mergeTbl As MergeTable, ByVal Width As Integer, ByVal Height As Integer, ByVal ShowLegend As Boolean, ByVal Name As String, ByVal dtGrafik As DataTable, Optional ByVal publishing As Boolean = False, Optional ByVal Catatan As String = "")
            Try
                Dim DataPoints As String = String.Empty
                Dim intColoumStart As Integer = 0

                Dim targetTable = Tables.GetTableByID(txControl, mergeTbl.DataTableID)
                If targetTable Is Nothing Then
                    Exit Sub
                End If

                Dim arlColoum() As String
                ReDim arlColoum(mergeTbl.TableDefCol.Count - 1)

                Dim index As Integer = 0
                For intI As Integer = 0 To mergeTbl.TableDefCol.Count - 1
                    arlColoum(index) = Replace(mergeTbl.TableDefCol(intI).ColumnName, "Count", "")
                    index += 1
                Next


                Dim dt As DataTable
                Dim dc As DataColumn
                Dim dr As DataRow
                dt = New DataTable("dtGrafik")

                dc = New DataColumn("Name")
                dc.DataType = System.Type.GetType("System.String")
                dt.Columns.Add(dc)

                dc = New DataColumn("Value")
                dc.DataType = System.Type.GetType("System.Double")
                dt.Columns.Add(dc)

                If mergeTbl.DataTableName = "WirelineLoggingDetailCrossTab" Or mergeTbl.DataTableName = "LWDServiceCrossTab" Then
                    intColoumStart = 2
                ElseIf mergeTbl.DataTableName = "LessonByCategoryCrossTab" Then
                    intColoumStart = 3
                ElseIf mergeTbl.DataTableName = "LessonByFormationCrossTab" Then
                    intColoumStart = 4
                Else
                    intColoumStart = 1
                End If

                Dim total As Double
                total = 0

                Dim hasil As Double
                hasil = 0

                If mergeTbl.DataTableName = "LessonByCategoryCrossTab" Or mergeTbl.DataTableName = "LessonByFormationCrossTab" Then
                    For intK As Integer = 0 To dtGrafik.Rows.Count - 1
                        For intL As Integer = intColoumStart To dtGrafik.Columns.Count - 1
                            total += Convert.ToDouble(dtGrafik.Rows(intK)(intL).ToString())
                        Next
                    Next

                    For o As Integer = intColoumStart To dtGrafik.Columns.Count - 1
                        dr = dt.NewRow()
                        dr("Name") = arlColoum(o).ToString() ' "Col " + i.ToString()

                        hasil = 0
                        For p As Integer = 0 To dtGrafik.Rows.Count - 1
                            hasil += Convert.ToDouble(dtGrafik.Rows(p)(o).ToString())
                        Next
                        hasil = (hasil / IIf(total = 0, 1, total)) * 100

                        dr("Value") = hasil.ToString("0.0")
                        dt.Rows.Add(dr)
                    Next
                Else
                    Dim strColName As String = String.Empty
                    For i As Integer = 0 To dtGrafik.Rows.Count - 1
                        strColName = dtGrafik.Rows(i)(0)
                        If strColName.Trim = "Total" Then
                            For j As Integer = intColoumStart To dtGrafik.Columns.Count - 2
                                total += Convert.ToDouble(dtGrafik.Rows(i)(j).ToString())
                            Next
                        End If
                    Next

                    'If mergeTbl.DataTableName = "LWDServiceCrossTab" Then
                    '    For i As Integer = 0 To dtGrafik.Rows.Count - 1
                    '        strColName = dtGrafik.Rows(i)(1)
                    '        If strColName.Trim = "Total" Then
                    '            For j As Integer = intColoumStart To dtGrafik.Columns.Count - 2
                    '                total += Convert.ToDouble(dtGrafik.Rows(i)(j).ToString())
                    '            Next
                    '        End If
                    '    Next
                    'Else
                    '    For i As Integer = 0 To dtGrafik.Rows.Count - 1
                    '        strColName = dtGrafik.Rows(i)(0)
                    '        If strColName.Trim = "Total" Then
                    '            For j As Integer = intColoumStart To dtGrafik.Columns.Count - 2
                    '                total += Convert.ToDouble(dtGrafik.Rows(i)(j).ToString())
                    '            Next
                    '        End If
                    '    Next
                    'End If



                    'For j As Integer = intColoumStart To dtGrafik.Columns.Count - 2
                    '    total += Convert.ToDouble(dtGrafik.Rows(dtGrafik.Rows.Count - 1)(j).ToString())
                    'Next

                    For i As Integer = intColoumStart To dtGrafik.Columns.Count - 2

                        dr = dt.NewRow()
                        dr("Name") = String.Format("{0,-30}", arlColoum(i).ToString()) 'arlColoum(i).ToString() ' "Col " + i.ToString()

                        hasil = 0
                        For p As Integer = 0 To dtGrafik.Rows.Count - 1
                            strColName = dtGrafik.Rows(p)(0)
                            If strColName.Trim = "Total" Then
                                hasil += Convert.ToDouble(dtGrafik.Rows(p)(i).ToString())
                            End If
                        Next

                        'If mergeTbl.DataTableName = "LWDServiceCrossTab" Then
                        '    For p As Integer = 0 To dtGrafik.Rows.Count - 1
                        '        strColName = dtGrafik.Rows(p)(1)
                        '        If strColName.Trim = "Total" Then
                        '            hasil += Convert.ToDouble(dtGrafik.Rows(p)(i).ToString())
                        '        End If
                        '    Next
                        'Else
                        '    For p As Integer = 0 To dtGrafik.Rows.Count - 1
                        '        strColName = dtGrafik.Rows(p)(0)
                        '        If strColName.Trim = "Total" Then
                        '            hasil += Convert.ToDouble(dtGrafik.Rows(p)(i).ToString())
                        '        End If
                        '    Next
                        'End If

                        hasil = (hasil / IIf(total = 0, 1, total)) * 100

                        'hasil = (Convert.ToDouble(dtGrafik.Rows(dtGrafik.Rows.Count - 1)(i).ToString()) / IIf(total = 0, 1, total)) * 100
                        dr("Value") = hasil.ToString("0.0")
                        dt.Rows.Add(dr)
                    Next
                End If

                Dim bGetDataPoint As Boolean = False
                For numRows As Integer = 0 To dt.Rows.Count - 1
                    If CDbl(dt.Rows(numRows)(1).ToString()) <> 0 Then
                        For numCells As Integer = 0 To dt.Columns.Count - 1
                            DataPoints += dt.Rows(numRows)(numCells).ToString()
                            If (numCells < dt.Columns.Count - 1) Then DataPoints += "|"
                        Next

                        If (numRows < dt.Rows.Count - 1) Then DataPoints += ","
                        bGetDataPoint = True
                    End If
                Next


                If bGetDataPoint Then
                    If Mid(DataPoints, Len(DataPoints), Len(DataPoints)) = "," Then
                        DataPoints = Mid(DataPoints, 1, Len(DataPoints) - 1)
                    End If

                    'txControl.Selection.Start = -1
                    'txControl.Selection.Text = "Keren 1"
                    'txControl.Selection.Length = 0

                    Dim chart As TXTextControl.ApplicationField = New TXTextControl.ApplicationField(TXTextControl.ApplicationFieldFormat.MSWord,
                            "MERGEFIELD",
                             "",
                            New String() {
                                "chart:" + Name,
                                "\\w " + Width.ToString(),
                                "\\h " + Height.ToString(),
                                "\\l ",
                                "\\p " + DataPoints,
                                "\\t " + "Doughnut"})

                    chart.DoubledInputPosition = True
                    txControl.ApplicationFields.Add(chart)

                    'Fill table with string (lost string)
                    Dim dtii As DataTable
                    Dim dcii As DataColumn
                    Dim drii As DataRow

                    Dim positionTable As Integer = 0
                    dtii = New DataTable("dtii")

                    dcii = New DataColumn("GrafikChart")
                    dcii.DataType = System.Type.GetType("System.String")
                    dtii.Columns.Add(dcii)

                    drii = dtii.NewRow()
                    drii("GrafikChart") = ""

                    Dim rows = Me.GetGroupedAndSortedRows(dtii, mergeTbl)
                    Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dtii, rows, positionTable)

                    MergeChartFields(positionTable, chart)
                    'txControl.Selection.Text = vbCrLf
                    'txControl.Selection.Length = 0

                    If mergeTbl.DataTableName = "LWDServiceCrossTab" Then
                        Dim int As Integer = 65
                        Dim space As String = ""
                        For intI As Integer = 0 To int
                            space += " "
                        Next
                        Dim str As String = space + "Service Co Run# :" + Catatan
                        txControl.Selection.Start = positionTable
                        txControl.Selection.Text = str
                        txControl.Selection.Text = vbCrLf
                        txControl.Selection.Length = 0
                    End If


                    If publishing Then
                        If mergeTbl.DataTableName <> "LWDServiceCrossTab" Then
                            Tables.RemoveTable(txControl, targetTable)
                        End If


                        'Dim objLine As TXTextControl.Line
                        'objLine = txControl.Lines.GetItem(txControl.Selection.Start - 10)
                        'txControl.Selection.Length = objLine.Length

                        'txControl.Clear()
                        'txControl.Selection.Text = ""
                    End If
                End If


            Catch ex As Exception
                Throw New Exception("Detail Error: " & ex.Message, ex)

            End Try


        End Sub

        'Add YFC 20120717
        Private Sub MergeChartFields(ByVal intPosition As Integer, ByVal appField As TXTextControl.ApplicationField, Optional ByVal fromPie As String = "CrossTab", Optional ByVal sViewDescription As String = "")
            'For Each appField As TXTextControl.ApplicationField In txControl.ApplicationFields
            'If (appField.TypeName <> "MERGEFIELD") Or (appField.Parameters(0).StartsWith("chart:") = False) Then
            '    Exit Sub
            'End If

            Dim newField As TextUtility.ChardField = New TextUtility.ChardField(appField)
            Dim newChart As Chart = New Chart()
            If fromPie = "CrossTab" Then
                newChart.Width = newField.Width '* 0.4
                newChart.Height = newField.Height '* 0.4
            ElseIf fromPie = "CustomField" Then
                newChart.Width = newField.Width * 0.4
                newChart.Height = newField.Height * 0.4
            End If


            'newChart.Text = appField.Text

            newChart.Series.Add(New Series())

            If (newField.Legend) Then
                Dim leg As Legend = New Legend()
                Dim font As System.Drawing.Font = New System.Drawing.Font("Arial", 10, System.Drawing.FontStyle.Bold)
                leg.Alignment = StringAlignment.Center
                leg.Font = font

                If fromPie = "CustomField" Then
                    Dim fontJudul As System.Drawing.Font = New System.Drawing.Font("Arial", 12, System.Drawing.FontStyle.Bold)
                    leg.Title = sViewDescription
                    leg.TitleAlignment = StringAlignment.Center
                    leg.TitleFont = fontJudul
                    leg.TitleForeColor = Color.Gray
                End If

                newChart.Legends.Add(leg)
            End If

            newChart.Series(0).ChartType = newField.ChartType
            newChart.ChartAreas.Add(New ChartArea())
            newChart.ChartAreas(0).Area3DStyle.Enable3D = True
            newChart.Top = 0
            newChart.AlignDataPointsByAxisLabel()

            For Each dp As DataPoint In newField.DataPoints
                newChart.Series(0).Points.Add(dp)
            Next




            Dim rec As Rectangle = newChart.DisplayRectangle
            Dim bmp As Bitmap = New Bitmap(rec.Width, rec.Height)
            newChart.DrawToBitmap(bmp, rec)

            Dim img As TXTextControl.Image = New TXTextControl.Image(bmp)
            'img.Sizeable = False
            img.Sizeable = True

            txControl.InputPosition = New TXTextControl.InputPosition(intPosition, TXTextControl.TextFieldPosition.OutsideTextField) '  appField.Start - 1, TXTextControl.TextFieldPosition.OutsideTextField)
            txControl.Images.Add(img, -1)


            'Next

            'txControl.ApplicationFields.Clear(False)
        End Sub

        Private Sub MergeTableData(ByVal dataTbl As DataTable, ByVal mergeTbl As MergeTable)
            Try
                Dim targetTable As TXTextControl.Table = Tables.GetTableByID(txControl, mergeTbl.DataTableID)
                If targetTable Is Nothing Then
                    Exit Sub
                End If

                Dim dataRowCount = dataTbl.Rows.Count
                Dim tableColumnCount = targetTable.Columns.Count

                'little fix for preview of rows
                txControl.Selection.Start = -1
                txControl.Selection.Length = 0
                'select the table so rows can be inserted
                txControl.Selection.Start = targetTable.Cells.GetItem(mergeTbl.LastRow, 1).Start - 1

                'add the necessary number of rows
                Dim rowsAdded As Boolean = False
                If dataRowCount > 0 Then
                    rowsAdded = targetTable.Rows.Add(TableAddPosition.After, dataRowCount - 1)
                End If

                Dim startRow As Integer = mergeTbl.LastRow
                'need to copy the base cell values to each of the new rows

                For rowPos As Integer = startRow + 1 To targetTable.Rows.Count
                    For cellPos As Integer = 1 To tableColumnCount
                        targetTable.Cells.GetItem(rowPos, cellPos).Text = targetTable.Cells.GetItem(startRow, cellPos).Text
                    Next
                Next

                'get the fieldNames, prior to replacement
                Dim mergeFieldList As New List(Of String)
                For cellPos As Integer = 1 To tableColumnCount
                    Dim mergeFieldName As String = targetTable.Cells.GetItem(startRow, cellPos).Text.Replace("<<", "").Replace(">>", "").Trim
                    mergeFieldList.Add(mergeFieldName)
                Next

                'now loop thru datarow and merge column values
                Dim targetCellRow As Integer = startRow

                If dataTbl.Rows.Count > 0 Then
                    For r As Integer = 0 To dataRowCount - 1
                        For cellPos As Integer = 1 To tableColumnCount
                            Dim fd As FieldDefinition = mergeTbl.TableDefCol(cellPos - 1)
                            If dataTbl.Columns.Contains(fd.ColumnName) Then
                                If Not IsDBNull(dataTbl.Rows(r).Item(fd.ColumnName)) Then
                                    'do the conversion and possible formatting

                                    If Not String.IsNullOrEmpty(fd.LookupKey) Then
                                        Dim newValue As Double
                                        Dim targetType As UnitConvertor.UnitMeasurmentType = MainWindow.CurrentUOMType
                                        MainWindow.Repository.Convertor.GetValue(fd.LookupKey, dataTbl.Rows(r).Item(fd.ColumnName), targetType, newValue)
                                        targetTable.Cells.GetItem(targetCellRow, cellPos).Text = Utilities.GetFormattedDoubleValue(fd, newValue)
                                    Else

                                        Dim textData As String = fd.GetFormattedValue(dataTbl.Rows(r).Item(fd.ColumnName))
                                        If textData.StartsWith("{\rtf") OrElse textData.Contains("{\f") Then
                                            ''Dim theCEll As TableCell = targetTable.Cells.GetItem(targetCellRow, cellPos)

                                            ' ''//ARS-Task-999e (ori)
                                            '' ''txControl.Selection.Start = theCEll.Start - 1
                                            '' ''txControl.Selection.Length = theCEll.Length
                                            '' ''txControl.Selection.Load(textData, TXTextControl.StringStreamType.RichTextFormat)

                                            ' ''//ARS-Task-999e (modified)
                                            ''Dim s As String
                                            ''s = Encoding.ASCII.GetString(Encoding.Unicode.GetBytes(textData))
                                            ' '' Display RTF data in TX Text Control 1 
                                            ''txControl.Selection.Start = theCEll.Start - 1
                                            ''txControl.Selection.Length = theCEll.Length
                                            ''txControl.Selection.Load(s, TXTextControl.StringStreamType.RichTextFormat)

                                            textData = dataTbl.Rows(r).Item(fd.ColumnName)
                                            Dim _cell As TableCell = targetTable.Cells.GetItem(targetCellRow, cellPos)
                                            txControl.Selection.Start = _cell.Start - 1
                                            txControl.Selection.Load(textData, TXTextControl.StringStreamType.RichTextFormat)

                                        Else
                                            targetTable.Cells.GetItem(targetCellRow, cellPos).Text = textData
                                        End If

                                    End If
                                Else
                                    targetTable.Cells.GetItem(targetCellRow, cellPos).Text = ""
                                End If
                            End If


                        Next
                        targetCellRow += 1
                    Next

                Else
                    'no data just put blanks in
                    For cellPos As Integer = 1 To tableColumnCount
                        targetTable.Cells.GetItem(targetCellRow, cellPos).Text = ""
                    Next
                End If
            Catch ex As Exception
                Throw New Exception("Detail Error: " & ex.Message, ex)

            End Try


        End Sub



        Private Function CloneTableRow() As Boolean
            txControl.Selection.Length = 0
            Dim curTable As TXTextControl.Table = txControl.Tables.GetItem()
            If curTable Is Nothing Then
                Return False
            End If
            curTable.Rows.GetItem().Select()
            Dim rowData As Byte() = Nothing
            txControl.Selection.Save(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)
            txControl.Selection.Length = 0
            txControl.Selection.Load(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)
            Return True
        End Function

        Private Function myCopyTableRow(ByVal curTable As Table) As Byte()
            txControl.Selection.Length = 0
            If curTable Is Nothing Then
                Return Nothing
            End If
            curTable.Select()
            Dim rowData As Byte() = Nothing
            txControl.Selection.Save(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)

            txControl.Selection.Length = 0
            Return rowData
        End Function


        Private Sub copyTableRows(ByVal rowData As Byte(), ByVal copyCount As Integer)
            For i As Integer = 1 To copyCount
                txControl.Selection.Length = 0
                txControl.Selection.Load(rowData, TXTextControl.BinaryStreamType.InternalUnicodeFormat)
            Next
        End Sub

        ''------- For Advanced Table ------------------------------------------------
        'Private Sub MergeAdvancedTableData(ByVal dataTbl As DataTable, ByVal mergeTbl As MergeTable)
        '    Dim targetTable = Tables.GetTableByID(txControl, mergeTbl.DataTableID)
        '    If targetTable Is Nothing Then
        '        Exit Sub
        '    End If

        '    Dim rows = Me.GetGroupedAndSortedRows(dataTbl, mergeTbl)
        '    Utilities.GetHeaderDetailDocWord(txControl, dataTbl, mergeTbl, rows)

        'End Sub
        ''------- For Advanced Table ------------------------------------------------

        Private Sub MergeCell(ByRef txControl As CustomTextControl, ByVal tableId As Integer, ByVal rawDataRows As IEnumerable(Of DataRow))
            Dim table As TXTextControl.Table
            Dim strColNameValue As String = String.Empty
            Dim blnFirst As Boolean = True
            Dim selectionStart As Integer = 0

            table = txControl.Tables.GetItem(tableId)
            For intI As Integer = 2 To table.Rows.Count
                strColNameValue = table.Cells.GetItem(intI, 1).Text


                If blnFirst Then
                    selectionStart = table.Cells.GetItem(intI, 1).Start - 1
                    blnFirst = False
                Else
                    If strColNameValue <> String.Empty And strColNameValue <> "Total" Then
                        'strColNameValue = table.Cells.GetItem(intI, 1).Text

                        txControl.Selection.Start = selectionStart
                        txControl.Selection.Length = table.Cells.GetItem(intI, 1).Start
                        table.MergeCells()

                        selectionStart = table.Cells.GetItem(intI, 1).Start - 1
                    End If
                End If
            Next


        End Sub

        '------------------------------------------------------------------------------------------------------------------------------------------------
        'Add YFC 20130704
        '------------------------------------------------------------------------------------------------------------------------------------------------
        Private Function StringKosongDataTable(ByVal dtCrossTab As DataTable, Optional ByVal blnLessonByFormation As Boolean = False) As DataTable
            Dim strColName1 As String
            Dim strColName2 As String
            Dim strColName3 As String

            Dim strColName4 As String


            Dim dvCrossTab As DataView = dtCrossTab.DefaultView()
            If blnLessonByFormation Then
                dvCrossTab.Sort = " FormationName ASC, SecondaryCategory ASC, TertiaryCategory ASC, Well ASC "
            Else
                dvCrossTab.Sort = " SecondaryCategory ASC, TertiaryCategory ASC, Well ASC "
            End If

            dtCrossTab = New DataTable
            dtCrossTab = dvCrossTab.ToTable()

            strColName1 = String.Empty
            strColName2 = String.Empty
            strColName3 = String.Empty
            strColName4 = String.Empty

            If blnLessonByFormation Then
                For i As Integer = 0 To dtCrossTab.Rows.Count - 1
                    If strColName1 = String.Empty Then
                        strColName1 = dtCrossTab.Rows(i)(0).ToString
                        strColName2 = dtCrossTab.Rows(i)(1).ToString
                        strColName3 = dtCrossTab.Rows(i)(2).ToString
                        strColName4 = dtCrossTab.Rows(i)(3).ToString
                    Else
                        If strColName1 = dtCrossTab.Rows(i)(0).ToString Then
                            dtCrossTab.Rows(i)(0) = String.Empty
                            If strColName2 = dtCrossTab.Rows(i)(1).ToString Then
                                dtCrossTab.Rows(i)(1) = String.Empty
                                If strColName3 = dtCrossTab.Rows(i)(2).ToString Then
                                    dtCrossTab.Rows(i)(2) = String.Empty
                                    If strColName4 = dtCrossTab.Rows(i)(3).ToString Then
                                        dtCrossTab.Rows(i)(3) = String.Empty
                                    Else
                                        strColName4 = dtCrossTab.Rows(i)(3).ToString
                                    End If
                                Else
                                    strColName3 = dtCrossTab.Rows(i)(2).ToString
                                    strColName4 = dtCrossTab.Rows(i)(3).ToString
                                End If
                            Else
                                strColName2 = dtCrossTab.Rows(i)(1).ToString
                                strColName3 = dtCrossTab.Rows(i)(2).ToString
                                strColName4 = dtCrossTab.Rows(i)(3).ToString
                            End If
                        Else
                            strColName1 = dtCrossTab.Rows(i)(0).ToString
                            strColName2 = dtCrossTab.Rows(i)(1).ToString
                            strColName3 = dtCrossTab.Rows(i)(2).ToString
                            strColName4 = dtCrossTab.Rows(i)(3).ToString
                        End If
                    End If

                    dtCrossTab.AcceptChanges()
                Next
            Else
                For i As Integer = 0 To dtCrossTab.Rows.Count - 1
                    If strColName1 = String.Empty Then
                        strColName1 = dtCrossTab.Rows(i)(0).ToString
                        strColName2 = dtCrossTab.Rows(i)(1).ToString
                        strColName3 = dtCrossTab.Rows(i)(2).ToString
                    Else
                        If strColName1 = dtCrossTab.Rows(i)(0).ToString Then
                            dtCrossTab.Rows(i)(0) = String.Empty
                            If strColName2 = dtCrossTab.Rows(i)(1).ToString Then
                                dtCrossTab.Rows(i)(1) = String.Empty
                                If strColName3 = dtCrossTab.Rows(i)(2).ToString Then
                                    dtCrossTab.Rows(i)(2) = String.Empty
                                Else
                                    strColName3 = dtCrossTab.Rows(i)(2).ToString
                                End If
                            Else
                                strColName2 = dtCrossTab.Rows(i)(1).ToString
                                strColName3 = dtCrossTab.Rows(i)(2).ToString
                            End If
                        Else
                            strColName1 = dtCrossTab.Rows(i)(0).ToString
                            strColName2 = dtCrossTab.Rows(i)(1).ToString
                            strColName3 = dtCrossTab.Rows(i)(2).ToString
                        End If
                    End If

                    dtCrossTab.AcceptChanges()
                Next
            End If


            Return dtCrossTab
        End Function
        '------------------------------------------------------------------------------------------------------------------------------------------------

        '--------------------------------------------------------------------------------------
        'Add YFC 20130829
        '--------------------------------------------------------------------------------------
        Private Sub ClearLabel(ByVal pstrTableName As String, Optional ByRef isDeleteLabel As Boolean = False)
            Dim strTextLabel As String = String.Empty
            Select Case pstrTableName
                Case "DGRHydrocarbonFluorescence"
                    strTextLabel = "Fluorescence_Label"
                Case "DGRGasSummary"
                    strTextLabel = "Gas_Label"
                Case "DGRLithologyIntervals"
                    strTextLabel = "Lithology_Label"
                Case "WirelineWaterBasedMud"
                    strTextLabel = "WaterBasedMudData_Label"
                Case "WirelineOilBasedMud"
                    strTextLabel = "OilBasedMudData_Label"
                Case "WirelineRunSummaryData"
                    strTextLabel = "RunSummary_Label"
                Case "WirelineHornerSummary", "WirelineHornerDetail"
                    strTextLabel = "TemperatureSummary_Label"
                Case "FormationTops", "FormationTopsDefined", "FormationTopsFiltered"
                    strTextLabel = "Formation_Tops_Label"
                Case "DGRCalcimetry"
                    strTextLabel = "Calcimetry_Label"
                Case "DGRLast5Survey"
                    strTextLabel = "Survey_Label"

                Case "DGRLesson"
                    strTextLabel = "LessonLearned_Label"

                    'Add YFC 20131121
                    '-----------------------------------
                Case "LWDMudDataOilBased"
                    strTextLabel = "LWD_Oil_Based_Label"
                Case "LWDMudDataWaterBased"
                    strTextLabel = "LWD_Water_Based_Label"

                    'Add YFC 20131023
                    '-----------------------------------
                Case "GL_Elevation"
                    strTextLabel = "GL_Elevation_Label"
                Case "Water_Depth"
                    strTextLabel = "Water_Depth_Label"
                    '-----------------------------------
            End Select


            'Add YFC 20131023
            '-----------------------------------
            Dim isDeleteLabel_ As Boolean = False
            If strTextLabel <> String.Empty Then
                ClearTextLabel(strTextLabel, isDeleteLabel_)
                isDeleteLabel = isDeleteLabel_
            End If
            '-----------------------------------


            'ClearTextLabel(strTextLabel)
        End Sub


        'Add YFC 20131023
        '-----------------------------------
        Private Sub ClearTextLabel(ByVal pstrTextLabel As String, Optional ByRef isDeleteLabel As Boolean = False)
            For Each mt As MergeFieldItem In FieldsCollection
                If mt.FieldName = pstrTextLabel Then
                    Locate(mt.FieldId)
                    DeleteMergeField(mt)

                    txControl.Selection.Start = txControl.Selection.Start
                    txControl.Selection.Length = 1
                    txControl.Focus()
                    txControl.Clear()

                    isDeleteLabel = True
                    Exit For
                End If
            Next
        End Sub
        '-----------------------------------
        '--------------------------------------------------------------------------------------


        Private Sub MergeGroupTableData(ByVal dataTbl As DataTable, ByVal mergeTbl As MergeTable, Optional ByVal publishing As Boolean = False)
            Try
                Dim dataTblHasil As DataTable

                Dim targetTable = Tables.GetTableByID(txControl, mergeTbl.DataTableID)
                If targetTable Is Nothing Then
                    Exit Sub
                End If

                If mergeTbl.DataTableName.Contains("CrossTab") Or mergeTbl.DataTableName.Contains("Crosstab") Then
                    resizeTable(mergeTbl.DataTableID, txControl, mergeTbl)
                End If


                'headerFormat.BackColor = Color.Chocolate

                'For Each row As TXTextControl.TableRow In targetTable.Rows
                '    If row.Row = 1 Then
                '        row.CellFormat = headerFormat
                '    Else
                '        row.CellFormat = detailFormat
                '    End If

                'Next

                '-----------------------------------------------------------
                'Update YFC 20130704
                '-----------------------------------------------------------
                dataTblHasil = New DataTable
                If dataTbl.TableName = "LessonByCategoryCrossTab" Then
                    dataTblHasil = StringKosongDataTable(dataTbl)
                ElseIf dataTbl.TableName = "LessonByFormationCrossTab" Then
                    dataTblHasil = StringKosongDataTable(dataTbl, True)
                Else
                    dataTblHasil = dataTbl
                End If
                '-----------------------------------------------------------

                Dim rows = Me.GetGroupedAndSortedRows(dataTblHasil, mergeTbl)

                If Not rows.Any() And rows.Count = 0 Then
                    'Add YFC 20130829
                    'Clear "Label" From dataset DGR Header
                    '--------------------------------------------------
                    Me.ClearLabel(mergeTbl.DataTableName.Trim)
                    '--------------------------------------------------

                    Me.ClearGroupFields(mergeTbl)
                    Tables.RemoveTable(txControl, targetTable)
                Else
                    Dim bShow As Boolean = False
                    If mergeTbl.DataTableName.Contains("FTiRMineralogy") Then
                        For Each ReportParameter In mergeTbl.ReportParameterList
                            If ReportParameter.HoleIdKey = Me.TemplateState.MainDocumentState.HoleID Then
                                bShow = ReportParameter.MineralogyTable
                                Exit For
                            End If
                        Next

                        If bShow Then
                            Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dataTblHasil, rows)
                        End If


                    ElseIf mergeTbl.DataTableName.Contains("FTiROrganic") Then
                        For Each ReportParameter In mergeTbl.ReportParameterList
                            If ReportParameter.HoleIdKey = Me.TemplateState.MainDocumentState.HoleID Then
                                bShow = ReportParameter.OrganicTable
                                Exit For
                            End If
                        Next

                        If bShow Then
                            Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dataTblHasil, rows)
                        End If


                    ElseIf mergeTbl.DataTableName.Contains("FTiRBrittleness") Then
                        For Each ReportParameter In mergeTbl.ReportParameterList
                            If ReportParameter.HoleIdKey = Me.TemplateState.MainDocumentState.HoleID Then
                                bShow = ReportParameter.BrittlenessTable
                                Exit For
                            End If
                        Next

                        If bShow Then
                            Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dataTblHasil, rows)
                        End If


                    Else
                        Utilities.AppendPreviewTable(Me.txControl, targetTable, mergeTbl, dataTblHasil, rows)
                    End If



                    'If publishing Then
                    '    Tables.RemoveTable(txControl, targetTable)
                    'End If

                    'Utilities.PreviewTable(Me.txControl, targetTable, mergeTbl, dataTblHasil, rows)


                    'MergeCell(Me.txControl, 0, rows)

                    If publishing Then
                        Tables.RemoveTable(txControl, targetTable)

                        'Dim firstSelectionStart As Integer = txControl.Selection.Start + 1

                        'txControl.Select(getSelectionStart, 2)
                        'txControl.Clear()

                        'txControl.Selection.Start = getSelectionStart - 1
                        ''txControl.Selection.Length = 2
                        ''txControl.Selection.Text = ""

                        ''txControl.Selection.Start = getSelectionStart
                        ''txControl.Selection.Length = 5
                        ''txControl.Clear()
                        ''txControl.Selection.Text = ""


                        ''txControl.Clear()
                        ''txControl.Selection.Text = ""
                        ''txControl.Selection.Length = 0
                        'Dim objLine As TXTextControl.Line
                        'objLine = txControl.Lines.GetItem(getSelectionStart - 1)
                        'txControl.Selection.Length = objLine.Length

                        'txControl.Clear()
                        'txControl.Selection.Text = ""
                    Else
                        'Me.MergeGroupFields(mergeTbl, dataTbl, rows.First())
                    End If

                End If
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try

        End Sub

        Private Function GetGroupedAndSortedRows(ByVal dataTbl As DataTable, ByVal mergeTbl As MergeTable) As IEnumerable(Of DataRow)
            If dataTbl.Rows.Cast(Of DataRow).Any() Then
                If Not String.IsNullOrEmpty(mergeTbl.SortColumn) Then
                    Dim sortString As String = String.Format("{0} ", mergeTbl.SortColumn)
                    Return dataTbl.Select("", sortString)
                Else
                    Return dataTbl.Select("")
                End If
            Else
                Return Enumerable.Empty(Of DataRow)()
            End If
        End Function

        Private Sub ClearGroupFields(ByVal mergeTbl As MergeTable)
            If mergeTbl.GroupFieldList IsNot Nothing Then
                For Each x In Aggregate groupField In mergeTbl.GroupFieldList
                              Select groupField, textField = txControl.TextFields.GetItem(groupField.FieldId)
                              Where textField IsNot Nothing
                              Into ToList()
                    x.textField.Text = ""
                Next
            End If
        End Sub

        Private Sub MergeGroupFields(ByVal mergeTbl As MergeTable, ByVal dataTbl As DataTable, ByVal topRow As DataRow)
            If mergeTbl.GroupFieldList IsNot Nothing Then
                For Each x In Aggregate groupField In mergeTbl.GroupFieldList
                              Select groupField, textField = txControl.TextFields.GetItem(groupField.FieldId)
                              Where textField IsNot Nothing
                              Into ToList()
                    x.textField.Text = Utilities.GetFormattedTableValue(x.groupField.FieldItemDef, dataTbl, topRow)
                Next
            End If
        End Sub

#End Region

        Private Function CheckIfInsideRepeatingTable() As Integer
            'Determine if a field is being added to a repeating group
            Dim tableAtInputPosition As TXTextControl.Table = Me.txControl.Tables.GetItem()
            If tableAtInputPosition IsNot Nothing Then
                If Me.IsRepeatingTable(tableAtInputPosition) Then
                    Return tableAtInputPosition.ID
                End If
                If tableAtInputPosition.OuterMostTable IsNot Nothing AndAlso Me.IsRepeatingTable(tableAtInputPosition.OuterMostTable) Then
                    Return tableAtInputPosition.OuterMostTable.ID

                End If
            End If
            Return -1
        End Function


        Public Function InsertGroupTextField(ByVal msg As InsertItemMessage, ByVal tblID As Integer) As Boolean
            lastUsedMergeID += 1
            Dim textFieldID As Integer = lastUsedMergeID

            txControl.AllowUndo = False

            Dim newField As TextField = New TextField()
            newField.ID = textFieldID

            Dim FieldItemDef As FieldDefinition = msg.FieldDefCol(0)

            'lastUsedMergeID += 1
            'Dim newField As MergeField = New MergeField()
            'newField.ApplicationField.ID = lastUsedMergeID

            'Dim dgr = Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate

            'Dim newMergeFieldItem As New MergeFieldItem(lastUsedMergeID, msg, dgr)

            newField.Name = FieldItemDef.ColumnName
            newField.Text = FieldItemDef.Text

            Dim groupTable = Aggregate mt In Me.MergeTableList
                             Where mt.DataTableID = tblID AndAlso mt.IsRepeatingTable
                             Into FirstOrDefault()

            'at this point add the mergefield item into the mergeTableCollection
            Dim newMergeFieldItem As New MergeFieldItem(textFieldID, FieldItemDef, False)
            'If msg.IsUOMLabelField Then
            '    newMergeFieldItem.FieldItemDef.ColumnName = FieldItemDef.ColumnName + "_UOM"
            'End If

            '//YFC 20120502 
            If msg.IsUOMLabelField Then
                newMergeFieldItem.FieldItemDef.ColumnName = FieldItemDef.ColumnName + "_UOM"
            ElseIf msg.IsCountField Then
                newMergeFieldItem.FieldItemDef.ColumnName = FieldItemDef.ColumnName + "_Count"
            ElseIf msg.IsSumField Then
                newMergeFieldItem.FieldItemDef.ColumnName = FieldItemDef.ColumnName + "_Sum"
            End If

            Dim errMsg As String = Nothing

            If groupTable.AddGroupField(newMergeFieldItem, errMsg) Then

                'and update the tableState to reflect this

                newField.Name = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)
                newField.Text = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)

                newField.DoubledInputPosition = True
                newField.ShowActivated = True
                newField.Editable = False


                Me.txControl.Selection.Text = " "
                Me.txControl.Selection.Length = 0
                If Me.txControl.TextFields.Add(newField) Then
                    'add to state
                    'update the tablestate
                    Dim targetTabState As TableState
                    For Each ts As TableState In TemplateState.DataTablesList
                        If ts.ControlIdentifier = groupTable.DataTableID Then
                            targetTabState = groupTable.XMLTableState
                            Exit For
                        End If
                    Next
                Else
                    'tx control unable to add field
                    groupTable.GroupFieldList.Remove(newMergeFieldItem)

                End If
            Else
                ''YFC 1
                'System.Windows.Forms.MessageBox.Show(errMsg, "R-Web Reporting")
            End If
            txControl.AllowUndo = True
            Return True
        End Function

        'YFC 20130306
        Public Function InsertGroupTextField(ByVal groupTable As MergeTable, ByVal fd As FieldDefinition, ByVal tblID As Integer, Optional ByVal blnFlagGrandTotal As Boolean = False) As Boolean

            lastUsedMergeID += 1
            Dim textFieldID As Integer = lastUsedMergeID

            txControl.AllowUndo = False



            Dim newField As TextField = New TextField()
            newField.ID = textFieldID

            Dim FieldItemDef As FieldDefinition = fd

            If blnFlagGrandTotal Then
                FieldItemDef.ColumnName = "Count" + FieldItemDef.ColumnName
                FieldItemDef.Text = "<<" + FieldItemDef.ColumnName + ">>"
            End If


            newField.Name = FieldItemDef.ColumnName
            newField.Text = FieldItemDef.Text

            'at this point add the mergefield item into the mergeTableCollection
            Dim newMergeFieldItem As New MergeFieldItem(textFieldID, FieldItemDef, False)
            Dim errmsg As String = Nothing
            If groupTable.AddGroupField(newMergeFieldItem, errmsg) Then

                'update the tablestate
                Dim targetTabState As TableState
                For Each ts As TableState In TemplateState.DataTablesList
                    If ts.ControlIdentifier = groupTable.DataTableID Then
                        targetTabState = groupTable.XMLTableState
                    End If
                Next

                newField.Name = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)
                newField.Text = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)

                newField.DoubledInputPosition = True
                newField.ShowActivated = True
                newField.Editable = False

                Me.txControl.Selection.Text = ""
                Me.txControl.Selection.Length = 0
                If Me.txControl.TextFields.Add(newField) Then
                    Dim okay As Boolean = True
                Else
                    'tx control unable to add field
                    groupTable.GroupFieldList.Remove(newMergeFieldItem)

                End If
            Else
                'YFC 2
                'System.Windows.Forms.MessageBox.Show(errmsg, "R-Web Reporting")
            End If
            txControl.AllowUndo = True
            Return True
        End Function

        'Public Function InsertGroupTextField(ByVal groupTable As MergeTable, ByVal fd As FieldDefinition, ByVal tblID As Integer) As Boolean

        '    lastUsedMergeID += 1
        '    Dim textFieldID As Integer = lastUsedMergeID

        '    txControl.AllowUndo = False



        '    Dim newField As TextField = New TextField()
        '    newField.ID = textFieldID

        '    Dim FieldItemDef As FieldDefinition = fd


        '    newField.Name = FieldItemDef.ColumnName
        '    newField.Text = FieldItemDef.Text

        '    'at this point add the mergefield item into the mergeTableCollection
        '    Dim newMergeFieldItem As New MergeFieldItem(textFieldID, FieldItemDef, False)
        '    Dim errmsg As String = Nothing
        '    If groupTable.AddGroupField(newMergeFieldItem, errmsg) Then

        '        'update the tablestate
        '        Dim targetTabState As TableState
        '        For Each ts As TableState In TemplateState.DataTablesList
        '            If ts.ControlIdentifier = groupTable.DataTableID Then
        '                targetTabState = groupTable.XMLTableState
        '            End If
        '        Next

        '        newField.Name = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)
        '        newField.Text = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)

        '        newField.DoubledInputPosition = True
        '        newField.ShowActivated = True
        '        newField.Editable = False

        '        Me.txControl.Selection.Text = ""
        '        Me.txControl.Selection.Length = 0
        '        If Me.txControl.TextFields.Add(newField) Then
        '            Dim okay As Boolean = True
        '        Else
        '            'tx control unable to add field
        '            groupTable.GroupFieldList.Remove(newMergeFieldItem)

        '        End If
        '    Else
        '        MessageBox.Show(errmsg, "R-Web Reporting")
        '    End If
        '    txControl.AllowUndo = True
        '    Return True
        'End Function

        Public Sub SuspendUndoBuffer(ByVal suspend As Boolean)
            txControl.AllowUndo = Not suspend
        End Sub

        Public Function InsertMergeField(ByVal msg As InsertItemMessage) As Boolean

            Dim repeatingTableID As Integer = CheckIfInsideRepeatingTable()

            If repeatingTableID > 0 Then
                If Me.LivePreview Then
                    System.Windows.Forms.MessageBox.Show("Cannot insert into a group/repeating table in preview mode, switch off preview mode")
                    Return False
                Else
                    Return Me.InsertGroupTextField(msg, repeatingTableID)
                End If
            End If

            'check if inside a table
            Dim tableAtInputPosition As TXTextControl.Table = txControl.Tables.GetItem
            If tableAtInputPosition IsNot Nothing AndAlso Me.IsTemplateTable(tableAtInputPosition) Then
                System.Windows.Forms.MessageBox.Show("Cannot insert field into a Data Table")
                Return False
            End If

            txControl.AllowUndo = False

            lastUsedMergeID += 1
            Dim newField As MergeField = New MergeField()
            newField.ApplicationField.ID = lastUsedMergeID

            Dim dgr = Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate


            Dim newMergeFieldItem As New MergeFieldItem(lastUsedMergeID, msg, dgr)
            '------------------------------------------------------------------------------
            'YFC 20131028
            '------------------------------------------------------------------------------
            Dim colName As String = newMergeFieldItem.FieldItemDef.ColumnName
            If msg.IsDataLine Then
                newMergeFieldItem.FieldItemDef.ColumnName = colName + "_DataLine"
            End If
            '------------------------------------------------------------------------------

            TemplateState.DataFieldsList.Add(newMergeFieldItem.XMLTableState)

            newField.Name = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)
            newField.Text = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)

            newField.ApplicationField.DoubledInputPosition = True
            newField.ApplicationField.ShowActivated = True
            newField.ApplicationField.Editable = False


            If Me.txControl.ApplicationFields.Add(newField.ApplicationField) Then
                Me.FieldsCollection.Add(newMergeFieldItem)
            Else


            End If

            txControl.AllowUndo = True

            Return True
        End Function

        '-------------------------------------------------------------------------------------------------------------------------
        'Add YFC 20130701
        '-------------------------------------------------------------------------------------------------------------------------
        Public Function InsertMergeCustomField(ByVal msg As InsertItemMessage) As Boolean

            Dim repeatingTableID As Integer = CheckIfInsideRepeatingTable()

            If repeatingTableID > 0 Then
                If Me.LivePreview Then
                    System.Windows.Forms.MessageBox.Show("Cannot insert into a group/repeating table in preview mode, switch off preview mode")
                    Return False
                Else
                    Return Me.InsertGroupTextField(msg, repeatingTableID)
                End If
            End If

            'check if inside a table
            Dim tableAtInputPosition As TXTextControl.Table = txControl.Tables.GetItem
            If tableAtInputPosition IsNot Nothing AndAlso Me.IsTemplateTable(tableAtInputPosition) Then
                System.Windows.Forms.MessageBox.Show("Cannot insert field into a Data Table")
                Return False
            End If

            txControl.AllowUndo = False

            lastUsedMergeID += 1
            Dim newField As MergeField = New MergeField()
            newField.ApplicationField.ID = lastUsedMergeID



            'Dim newMergeFieldItem As New MergeFieldItem(lastUsedMergeID, msg, dgr)

            Dim newMergeFieldItem As New MergeFieldItem(lastUsedMergeID, msg, False, True)
            newMergeFieldItem.FieldId = lastUsedMergeID

            Dim fieldDef = msg.FieldDefCol.FirstOrDefault()
            If fieldDef IsNot Nothing Then
                newMergeFieldItem.FieldItemDef = fieldDef.ReturnCopy()
                newMergeFieldItem.FieldItemDef.TextFieldID = lastUsedMergeID
            End If

            TemplateState.DataFieldsList.Add(newMergeFieldItem.XMLTableState)

            newField.Name = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)
            newField.Text = String.Format("<<{0}>>", newMergeFieldItem.FieldItemDef.ColumnName)

            newField.ApplicationField.DoubledInputPosition = True
            newField.ApplicationField.ShowActivated = True
            newField.ApplicationField.Editable = False


            If Me.txControl.ApplicationFields.Add(newField.ApplicationField) Then
                Me.CustomsCollection.Add(newMergeFieldItem)
            Else

            End If

            txControl.AllowUndo = True

            Return True
        End Function
        '-------------------------------------------------------------------------------------------------------------------------


        Dim tableCount As Integer = 99

        Public Function IsTemplateTable(ByVal tbl As Table) As Boolean
            For Each mt As MergeTable In Me.MergeTableList
                If mt.DataTableID = tbl.ID Then
                    If mt.IsCrossTable Then
                        Return False
                    Else
                        Return True
                    End If
                End If
            Next
            Return False
        End Function

        Public Function IsRepeatingTable(ByVal tbl As Table) As Integer
            For Each mt As MergeTable In Me.MergeTableList
                If mt.DataTableID = tbl.ID AndAlso mt.IsRepeatingTable Then
                    Return True
                End If
            Next
            Return False
        End Function

        Public Function IsCrossTable(ByVal tbl As Table) As Integer
            For Each mt As MergeTable In Me.MergeTableList
                If mt.DataTableID = tbl.ID AndAlso mt.IsCrossTable Then
                    Return True
                End If
            Next
            Return False
        End Function


        Public Function InsertUserTable(ByVal defaultRows As Integer, ByVal defaultcolumns As Integer) As Boolean
            'lastUsedDocumentID += 1

            lastUsedDocumentID = Wrapper.FindUnusedTableID(Me.txControl)    '//ARS-20111115

            Dim currentTable As TXTextControl.Table = Me.txControl.Tables.GetItem()

            Dim tblAdded As Boolean = False
            tblAdded = Me.txControl.Tables.Add(defaultRows, defaultcolumns, lastUsedDocumentID)
            If tblAdded Then

                Dim newTable As Table = txControl.Tables.GetItem(lastUsedDocumentID)


                ''//ARS-TASK20111110a
                'If currentTable IsNot Nothing AndAlso newTable.OuterTable Is Nothing Then
                '    If newTable.OuterTable Is Nothing Or currentTable.ID <> newTable.OuterTable.ID Then
                '        MessageBox.Show("Invalid table, please recreate table")
                '        Return False
                '    End If
                'End If

                '//ARS-TASK20111110a
                Debug.Print("New table Id: " & newTable.ID)
                If newTable.OuterTable IsNot Nothing Then
                    Debug.Print("Outer Table Id: " & newTable.OuterTable.ID)
                Else
                    Debug.Print("Outer Table Id: - ")
                End If

                If newTable.OuterTable IsNot Nothing Then
                    Dim parentTable As Table = newTable.OuterTable
                    For Each mt As MergeTable In Me.MergeTableList
                        If mt.DataTableID = parentTable.ID AndAlso mt.IsRepeatingTable = False Then
                            tblAdded = False
                            Exit For
                        End If
                    Next

                    If Not tblAdded Then
                        txControl.Undo()
                        Windows.MessageBox.Show("Unable to create a table inside a Template Table")
                    End If

                End If

            Else
                Return False
            End If


            Return True
        End Function

        Public Sub CrossTabStyle(ByVal msg As InsertItemMessage, ByVal newTable As Table, Optional ByVal TextForDetail As Boolean = False, Optional ByVal td As FieldDefinition = Nothing, Optional ByVal rowIndex As Integer = 0, Optional ByVal colIndex As Integer = 0, Optional ByVal styleHeader As Boolean = True)
            Dim objWirelineLoggingDetailStyle As New CrossTabStyles.WirelineLoggingDetailStyle
            Dim objWirelineLoggingStyle As New CrossTabStyles.WirelineLoggingSyle
            Dim objWirelinePressureStyle As New CrossTabStyles.WirelinePressureStyle
            Dim objLWDStyle As New CrossTabStyles.LWDStyle
            Dim objLWDServiceStyle As New CrossTabStyles.LWDServiceStyle
            Dim objLessonByCategoryStyle As New CrossTabStyles.LessonByCategoryStyle
            Dim objLessonByFormationStyle As New CrossTabStyles.LessonByFormationStyle

            If styleHeader Then
                If msg.TableDatabaseName = "WirelineLoggingDetailCrossTab" Then
                    objWirelineLoggingDetailStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "WirelineLoggingCrossTab" Then
                    objWirelineLoggingStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "WirelinePressureCrossTab" Then
                    objWirelinePressureStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "LWDPressureCrossTab" Then
                    objWirelinePressureStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "LWDCrossTab" Then
                    objLWDStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "LWDServiceCrossTab" Then
                    objLWDServiceStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "LessonByCategoryCrossTab" Then
                    objLessonByCategoryStyle.SetTableCellStyle(newTable, True)
                ElseIf msg.TableDatabaseName = "LessonByFormationCrossTab" Then
                    objLessonByFormationStyle.SetTableCellStyle(newTable, True)
                End If
            Else
                If TextForDetail Then
                    If msg.TableDatabaseName = "WirelineLoggingDetailCrossTab" Then
                        objWirelineLoggingDetailStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "WirelineLoggingCrossTab" Then
                        objWirelineLoggingStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "WirelinePressureCrossTab" Then
                        objWirelinePressureStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LWDPressureCrossTab" Then
                        objWirelinePressureStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LWDCrossTab" Then
                        objLWDStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LWDServiceCrossTab" Then
                        objLWDServiceStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LessonByCategoryCrossTab" Then
                        objLessonByCategoryStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LessonByFormationCrossTab" Then
                        objLessonByFormationStyle.SetTableCellStyle(newTable, txControl, td.Text, rowIndex, colIndex, True)
                    End If
                Else
                    If msg.TableDatabaseName = "WirelineLoggingDetailCrossTab" Then
                        objWirelineLoggingDetailStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "WirelineLoggingCrossTab" Then
                        objWirelineLoggingStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "WirelinePressureCrossTab" Then
                        objWirelinePressureStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LWDPressureCrossTab" Then
                        objWirelinePressureStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LWDCrossTab" Then
                        objLWDStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LWDServiceCrossTab" Then
                        objLWDServiceStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LessonByCategoryCrossTab" Then
                        objLessonByCategoryStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    ElseIf msg.TableDatabaseName = "LessonByFormationCrossTab" Then
                        objLessonByFormationStyle.SetTableCellStyle(newTable, txControl, td.DisplayColumnHeader, rowIndex, colIndex, True)
                    End If
                End If

            End If

        End Sub


        Public Function insertTable(ByVal msg As InsertItemMessage) As Boolean
            Try
                Me.TryInsertTable(msg)
            Catch ex As Exception
                Windows.MessageBox.Show(ex.Message)
                txControl.Undo()
                Return False
            End Try
        End Function

        Public Shared count As Integer
        Public Shared page As Integer

        Private Sub TryInsertTable(ByVal msg As InsertItemMessage)
            Dim newTableId = Wrapper.FindUnusedTableID(Me.txControl)


            'Determine if a Header row is to be created
            Dim tblAdded As Boolean = False
            Dim blnGrafik As Boolean = False




            If msg.RepeatingTable Then

                If String.IsNullOrEmpty(msg.GroupColumnName) Then

                    tblAdded = Me.txControl.Tables.Add(1, 1, newTableId)
                    If tblAdded Then
                        Dim createdTable As Table = txControl.Tables.GetItem(newTableId)
                        createdTable.Cells.GetItem(1, 1).Text = "insert detail fields here"
                    End If

                ElseIf msg.TableType = MergeTableType.FormattedTable Or msg.TableType = MergeTableType.CrossTab Then ' msg.FormattedTable Then
                    'a grouped table
                    'YFC 20130409 ---------------
                    If msg.TableType = MergeTableType.CrossTab And (msg.TableDatabaseName = "LessonByCategoryCrossTab" Or msg.TableDatabaseName = "LessonByFormationCrossTab") Then
                        tblAdded = Me.txControl.Tables.Add(3, msg.FieldDefCol.Count, newTableId)
                    Else
                        tblAdded = Me.txControl.Tables.Add(2, msg.FieldDefCol.Count, newTableId)

                        'tblAdded = Me.txControl.Tables.Add(1, 1, newTableId)
                        'Dim selectionStart As Integer
                        'For i As Integer = 1 To 200
                        '    Dim table As TXTextControl.Table = Me.txControl.Tables.GetItem(newTableId)
                        '    If i = 1 Then
                        '        table.Cells.GetItem(i, 1).Text = "Page header From Design"
                        '    End If
                        '    Me.txControl.Selection.Start = table.Cells.GetItem(i, 1).Start - 1

                        '    If selectionStart <> txControl.Pages Then
                        '        selectionStart = txControl.Pages
                        '        count = i
                        '        page = txControl.Pages
                        '    End If


                        '    Me.txControl.Tables.GetItem().Rows.Add(TXTextControl.TableAddPosition.After, 1)
                        '    'Me.txControl.Selection.Start = table.Cells.GetItem(1, 1).Start
                        '    'Me.txControl.Selection.Start = selectionStart + 1
                        '    'Me.txControl.Selection.Length = 1
                        'Next

                    End If
                    'YFC 20130409 ---------------

                    'Exit Sub



                    'tblAdded = Me.txControl.Tables.Add(2, msg.FieldDefCol.Count, newTableId)

                    'Remark YFC 20120703
                    'Dim hastable As New Hashtable()
                    'Dim objDictionary As New Dictionary(Of Integer, Boolean)
                    'objDictionary.Add(3, True)
                    'If objDictionary(3) = True Then

                    'End If


                    '//YFC 20120502
                ElseIf Not String.IsNullOrEmpty(msg.FooterColumnName) AndAlso msg.FooterColumnName = "Footer" Then
                    tblAdded = Me.txControl.Tables.Add(3, 1, newTableId)
                    If tblAdded Then
                        Dim createdTable As Table = txControl.Tables.GetItem(newTableId)
                        createdTable.Cells.GetItem(1, 1).Text = "insert group fields here"
                        createdTable.Cells.GetItem(2, 1).Text = "insert details fields here"
                        createdTable.Cells.GetItem(3, 1).Text = "insert footer fields here"
                    End If

                Else
                    'Add YFC 20120705
                    If msg.TableType = MergeTableType.Chart Then
                        tblAdded = Me.txControl.Tables.Add(1, 1, newTableId)

                        blnGrafik = True
                    Else
                        tblAdded = Me.txControl.Tables.Add(2, 1, newTableId)
                        If tblAdded Then
                            Dim createdTable As Table = txControl.Tables.GetItem(newTableId)
                            createdTable.Cells.GetItem(1, 1).Text = "insert group fields here"
                            createdTable.Cells.GetItem(2, 1).Text = "insert details fields here"
                        End If
                    End If
                End If

            Else

                tblAdded = Me.txControl.Tables.Add(2, msg.FieldDefCol.Count, newTableId)

                'tblAdded = Me.txControl.Tables.Add(2, msg.FieldDefCol.Count, newTableId)

            End If


            'If msg.TableType <> MergeTableType.Chart Then
            If txControl.Tables.GetItem(newTableId) Is Nothing Then

                Throw New Exception("Unable to create table")
            End If


            'check if inside another table
            If tblAdded Then
                Dim newTable As Table = txControl.Tables.GetItem(newTableId)
                Dim parentTable = newTable.OuterTable
                If parentTable IsNot Nothing Then
                    Throw New Exception("Unable to create a table inside a Template Table")
                End If
            End If

            'Create a MergeTable object 
            Dim mt = New MergeTable(newTableId, msg, Me.TemplateState IsNot Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate)
            mt.IsRepeatingTable = msg.RepeatingTable
            'Add YFC 20120703
            mt.TableType = msg.TableType



            MergeTableList.Add(mt)
            'End If


            'format preformatted group tables
            'Do the formatting of formatted table
            If msg.FormattedTable Then
                Dim newTable As Table = txControl.Tables.GetItem(newTableId)
                Dim colIndex As Integer
                Dim rowIndex As Integer
                Dim blnFlagGrandTotal As Boolean

                'If MergeTableType.CrossTab Then
                '    resizeTable(newTableId, txControl, mt)
                'End If

                If mt.DataTableName.Contains("CrossTab") Or mt.DataTableName.Contains("Crosstab") Then
                    If Not blnGrafik Then
                        resizeTable(newTableId, txControl, mt)
                        blnGrafik = False
                    End If
                End If


                If msg.TableType = MergeTableType.Chart Then
                    colIndex = 1
                    rowIndex = 1

                    txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                    txControl.Selection.Length = 0

                    Dim newField As TextField = New TextField()
                    newField.ID = newTableId + 91
                    newField.Name = String.Format("<<{0}>>", "GrafikChart")
                    newField.Text = String.Format("<<{0}>>", "GrafikChart")

                    newField.DoubledInputPosition = True
                    newField.ShowActivated = True
                    newField.Editable = False

                    Me.txControl.Selection.Text = ""
                    Me.txControl.Selection.Length = 0
                    Me.txControl.TextFields.Add(newField)

                    'Dim td As FieldDefinition = msg.FieldDefCol(0)
                    'Me.InsertGroupTextField(mt, td, newTableId)
                Else
                    CrossTabStyle(msg, newTable)

                    blnFlagGrandTotal = False

                    colIndex = 1
                    rowIndex = 1

                    For Each td As FieldDefinition In msg.FieldDefCol
                        newTable.Cells.GetItem(rowIndex, colIndex).Text = td.DisplayColumnHeader

                        CrossTabStyle(msg, newTable, False, td, rowIndex, colIndex, False)

                        colIndex += 1
                    Next

                    'add textFields
                    colIndex = 1
                    rowIndex = 2
                    For Each td As FieldDefinition In msg.FieldDefCol
                        txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                        txControl.Selection.Length = 0
                        Me.InsertGroupTextField(mt, td, newTableId)

                        CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)

                        colIndex += 1
                    Next

                    'YFC 20130208
                    If msg.TableType = MergeTableType.CrossTab And (msg.TableDatabaseName = "LessonByCategoryCrossTab" Or msg.TableDatabaseName = "LessonByFormationCrossTab") Then
                        blnFlagGrandTotal = True
                        colIndex = 1
                        rowIndex = 3

                        For Each td As FieldDefinition In msg.FieldDefCol
                            If colIndex = 1 Then
                                newTable.Cells.GetItem(rowIndex, colIndex).Text = "Grand Total"
                                CrossTabStyle(msg, newTable, False, td, rowIndex, colIndex, False)
                            Else
                                If mt.DataTableName = "LessonByCategoryCrossTab" Then
                                    If colIndex >= 4 Then
                                        txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                                        txControl.Selection.Length = 0

                                        Me.InsertGroupTextField(mt, td, newTableId, blnFlagGrandTotal)

                                        CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)
                                    End If
                                ElseIf mt.DataTableName = "LessonByFormationCrossTab" Then
                                    If colIndex >= 5 Then
                                        txControl.Selection.Start = newTable.Cells.GetItem(rowIndex, colIndex).Start - 1
                                        txControl.Selection.Length = 0

                                        Me.InsertGroupTextField(mt, td, newTableId, blnFlagGrandTotal)

                                        CrossTabStyle(msg, newTable, True, td, rowIndex, colIndex, False)
                                    End If

                                End If

                            End If

                            colIndex += 1
                        Next
                    End If

                End If

                Tables.MoveSelectionOutOfTable(txControl, newTable)
                txControl.Selection.Text = " "


            End If

            Me.TemplateState.DataTablesList.Add(mt.XMLTableState)

            mt.FormatTable(Me.txControl, Me.txControl.Tables.GetItem(newTableId))

            Me.txControl.ClearUndo()
            Me.txControl.AllowUndo = True

            Me.lastUsedDocumentID = newTableId
        End Sub

        Private Sub resizeTable(ByVal tableID As Integer, ByVal txControl As RWebReporting.CustomTextControl, ByVal mt As RWebReporting.TextUtility.MergeTable)
            Dim columns As Integer = txControl.Tables.GetItem(tableID).Columns.Count
            Dim rows As Integer = txControl.Tables.GetItem(tableID).Rows.Count

            For i As Integer = 1 To rows
                Dim curWidth As Integer = 0

                For e As Integer = 1 To columns
                    curWidth += txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width()
                Next


                Dim tx1Percentage As Integer = 0
                Dim tx2Percentage As Integer = 0
                Dim tx3Percentage As Integer = 0
                Dim tx4Percentage As Integer = 0
                Dim txSisaPercentage As Integer = 0
                Dim txAveragePerncentage As Integer = 0

                If mt.DataTableName = "LessonByFormationCrossTab" Then
                    tx1Percentage = 0.2 * curWidth
                    tx2Percentage = 0.2 * curWidth
                    tx3Percentage = 0.2 * curWidth
                    tx4Percentage = 0.2 * curWidth
                    txSisaPercentage = 0.2 * curWidth
                    txAveragePerncentage = txSisaPercentage / ((txControl.Tables.GetItem(tableID).Columns.Count) - 4)
                ElseIf mt.DataTableName = "LessonByCategoryCrossTab" Then
                    tx1Percentage = 0.2 * curWidth
                    tx2Percentage = 0.2 * curWidth
                    tx3Percentage = 0.2 * curWidth
                    txSisaPercentage = 0.4 * curWidth
                    txAveragePerncentage = txSisaPercentage / ((txControl.Tables.GetItem(tableID).Columns.Count) - 3)
                ElseIf mt.DataTableName = "WirelineLoggingDetailCrossTab" Then
                    tx1Percentage = 0.15 * curWidth
                    tx2Percentage = 0.25 * curWidth
                    txSisaPercentage = 0.6 * curWidth
                    txAveragePerncentage = txSisaPercentage / ((txControl.Tables.GetItem(tableID).Columns.Count) - 2)
                ElseIf mt.DataTableName = "LWDServiceCrossTab" Then
                    tx1Percentage = 0.1 * curWidth
                    tx2Percentage = 0.3 * curWidth
                    txSisaPercentage = 0.6 * curWidth
                    txAveragePerncentage = txSisaPercentage / ((txControl.Tables.GetItem(tableID).Columns.Count) - 2)
                Else
                    tx1Percentage = 0.3 * curWidth
                    txSisaPercentage = 0.7 * curWidth
                    txAveragePerncentage = txSisaPercentage / ((txControl.Tables.GetItem(tableID).Columns.Count) - 1)
                End If

                'Dim txWidth As Integer = txControl.Width '* 15
                'Dim percentageDelta As Double = (txWidth / curWidth)

                For e As Integer = 1 To columns
                    If mt.DataTableName = "LessonByFormationCrossTab" Then
                        If e = 1 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx1Percentage
                        ElseIf e = 2 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx2Percentage
                        ElseIf e = 3 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx3Percentage
                        ElseIf e = 4 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx4Percentage
                        Else
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = txAveragePerncentage
                        End If
                    ElseIf mt.DataTableName = "LessonByCategoryCrossTab" Then
                        If e = 1 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx1Percentage
                        ElseIf e = 2 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx2Percentage
                        ElseIf e = 3 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx3Percentage
                        Else
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = txAveragePerncentage
                        End If
                    ElseIf mt.DataTableName = "WirelineLoggingDetailCrossTab" Then
                        If e = 1 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx1Percentage
                        ElseIf e = 2 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx2Percentage
                        Else
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = txAveragePerncentage
                        End If
                    ElseIf mt.DataTableName = "LWDServiceCrossTab" Then
                        If e = 1 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx1Percentage
                        ElseIf e = 2 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx2Percentage
                        Else
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = txAveragePerncentage
                        End If
                    Else
                        If e = 1 Then
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = tx1Percentage
                        Else
                            txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = txAveragePerncentage
                        End If
                    End If


                    'txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width = _
                    'txControl.Tables.GetItem(tableID).Cells.GetItem(i, e).Width * percentageDelta
                Next
            Next
        End Sub

        Public Enum SectionBreakType
            PageBreak
            TextWrappingBreak
            SectionBreakAtNewPage
            SectionBreakAtNewLine
        End Enum

        Public Sub InsertSectionBreak(ByVal breakType As SectionBreakType)
            Dim dpi As Integer = (1440 / Me.txControl.CreateGraphics().DpiX)

            Select Case breakType
                Case SectionBreakType.PageBreak
                    txControl.Selection.Text = Chr(12)
                Case SectionBreakType.TextWrappingBreak
                    txControl.Selection.Text = vbLf
                Case SectionBreakType.SectionBreakAtNewLine
                    Me.TemplateState.MainDocumentState.InsertSectionStateAfter(txControl.Sections.GetItem().Number)
                    txControl.Sections.Add(SectionBreakKind.BeginAtNewLine)
                Case SectionBreakType.SectionBreakAtNewPage
                    Me.TemplateState.MainDocumentState.InsertSectionStateAfter(txControl.Sections.GetItem().Number)
                    txControl.Sections.Add(SectionBreakKind.BeginAtNewPage)
            End Select

            txControl.ScrollLocation = New System.Drawing.Point(txControl.ScrollLocation.X, txControl.InputPosition.Location.Y - (txControl.Sections.GetItem().Format.PageMargins.Top * dpi))

        End Sub

#Region "Text Control Events"

        Private Sub txControl_HeaderFooterActivated(ByVal sender As Object, ByVal e As TXTextControl.HeaderFooterEventArgs) Handles txControl.HeaderFooterActivated
            Me.RecentHeaderFooter = e.HeaderFooter
        End Sub
        Private Sub txControl_MouseMove(ByVal sender As Object, ByVal e As System.Windows.Forms.MouseEventArgs) Handles txControl.MouseMove
            mouseX = e.X
            mouseY = e.Y
        End Sub

        Private mouseX As Integer
        Private mouseY As Integer


        Private Sub txControl_TextFieldEntered(ByVal sender As Object, ByVal e As TXTextControl.TextFieldEventArgs) Handles txControl.TextFieldEntered

            Dim applicationField = TryCast(e.TextField, ApplicationField)

            If applicationField IsNot Nothing AndAlso applicationField.TypeName = "MERGEFIELD" Then
                Me.txToolTip.IsBalloon = True

                Dim mf As MergeField = New MergeField(applicationField)

                'get the state if it exists
                Dim currentFieldState As TableState = GetStateFromField(mf)
                If currentFieldState IsNot Nothing Then
                    If currentFieldState.FieldDefinitionList.Count > 0 Then
                        Me.txToolTip.Show(mf.Name, Me, mouseX, mouseY, 1000)
                    End If
                    RWebReportingWindow.SelectFieldItemCommand.Execute(mf, Application.Current.MainWindow)
                End If
            ElseIf e.TextField.Name.StartsWith("<<") Then
                Me.txToolTip.IsBalloon = True
                Me.txToolTip.Show(e.TextField.Name, Me, mouseX, mouseY, 1000)
            End If

        End Sub

        Private Sub txControl_TextFieldCreated(ByVal sender As Object, ByVal e As TXTextControl.TextFieldEventArgs) Handles txControl.TextFieldCreated

            If Merging Then
                Exit Sub
            End If

            'Required to Copy Text fields
            Dim applicationField = TryCast(e.TextField, ApplicationField)
            If applicationField IsNot Nothing Then

                'check to see if it is a mergeField that has state
                Dim mField As MergeField = New MergeField(applicationField)
                Dim currentState As TableState = GetStateFromField(mField)
                If currentState IsNot Nothing Then
                    lastUsedMergeID += 1
                    mField.ApplicationField.ID = lastUsedMergeID

                    txControl.AllowUndo = False

                    Dim dgr As Boolean
                    If Not Me.TemplateState Is Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate Then
                        dgr = True
                    End If

                    Dim mfi As New MergeFieldItem(lastUsedMergeID, currentState, dgr)

                    If Not mfi.ParameterList Is Nothing Then
                        refreshLoadedParameters(mfi)
                    End If


                    Me.FieldsCollection.Add(mfi)
                    TemplateState.DataFieldsList.Add(mfi.XMLTableState)

                    txControl.AllowUndo = True

                End If
            Else
                ' This is a TextField that came out of a table; delete it
                txControl.Selection = New Selection(e.TextField.Start - 1, e.TextField.Length)
                txControl.TextFields.Remove(e.TextField)
                txControl.Selection.Text = ""
            End If
        End Sub

        Private Sub txcontrol_TableDeleted(ByVal sender As Object, ByVal e As TXTextControl.TableEventArgs) Handles txControl.TableDeleted

        End Sub

        Private Sub txControl_TableCreated(ByVal sender As Object, ByVal e As TXTextControl.TableEventArgs) Handles txControl.TableCreated
            If Merging Then
                Exit Sub
            End If

            If e.Table.ID = 0 Then
                'skip any standard tables
                Exit Sub
            End If

            'fins existing table
            Dim applicableTable = Aggregate ts In Me.TemplateState.DataTablesList
                                  Where ts.ControlIdentifier = e.Table.ID
                                  Into FirstOrDefault()

            If applicableTable IsNot Nothing Then
                txControl.AllowUndo = False
                'lastUsedDocumentID += 1
                lastUsedDocumentID = Wrapper.FindUnusedTableID(Me.txControl)    '//ARS-20111115

                Dim tbl As Table = e.Table
                tbl.ID = lastUsedDocumentID

                Dim mt As MergeTable
                If Not Me.TemplateState Is Nothing AndAlso Me.TemplateState.MainDocumentState.DGRTemplate Then
                    mt = New MergeTable(applicableTable, True)
                Else
                    mt = New MergeTable(applicableTable, False)
                End If
                mt.DataTableID = lastUsedDocumentID

                TemplateState.DataTablesList.Add(mt.XMLTableState)
                MergeTableList.Add(mt)

                txControl.AllowUndo = True

            End If


        End Sub

        Private Sub txControl_ImageRightClicked(ByVal sender As Object, ByVal e As TXTextControl.ImageEventArgs) Handles txControl.ImageRightClicked
            ContextMenu_Images.Show(Me, Me.PointToClient(Windows.Forms.Cursor.Position))
        End Sub


        Private Sub txControl_TextFrameRightClicked(ByVal sender As Object, ByVal e As TXTextControl.TextFrameEventArgs) Handles txControl.TextFrameRightClicked
            If txControl.TextFrames.GetItem Is Nothing Then
                ContextMenu_Text.Show(Me, Me.PointToClient(Windows.Forms.Cursor.Position))
            Else
                ContextMenu_TextFrames.Show(Me, Me.PointToClient(Windows.Forms.Cursor.Position))
            End If
        End Sub



        Private Sub txControl_MouseDown(ByVal sender As Object, ByVal e As System.Windows.Forms.MouseEventArgs) Handles txControl.MouseDown
            Dim pos As System.Drawing.Point = New System.Drawing.Point(e.X, e.Y)
            If e.Button = Windows.Forms.MouseButtons.Right Then
                ContextMenu_Text.Show(txControl, pos)

            End If

            'check to auto select the table
            Dim TableAtInputPosition As TXTextControl.Table = txControl.Tables.GetItem
            'Dim i As Integer = TableAtInputPosition.ID
            'Dim j As TXTextControl.Table = txControl.Tables.GetItem(i)

            If Not TableAtInputPosition Is Nothing Then
                If IsTemplateTable(TableAtInputPosition) Then
                    RWebReportingWindow.SelectTableItemCommand.Execute(TableAtInputPosition.ID, Application.Current.MainWindow)
                End If

            End If

            MainWindow.Focus()
            Me.Focus()
        End Sub

        Private Sub txControl_Changed(ByVal sender As Object, ByVal e As System.EventArgs) Handles txControl.Changed
            If Not Merging Then
                FileManager.setDocumentDirty(True, txControl.CanUndo)
            End If
        End Sub

        Private Sub txControl_DocumentLinkClicked(ByVal sender As Object, ByVal e As TXTextControl.DocumentLinkEventArgs) Handles txControl.DocumentLinkClicked
            If Not e.DocumentLink.DocumentTarget Is Nothing Then
                Try
                    e.DocumentLink.DocumentTarget.ScrollTo()
                    txControl.Selection.Length = 0
                Catch ex As Exception

                End Try

            End If

        End Sub

        Private Sub txControl_HypertextLinkClicked(ByVal sender As System.Object, ByVal e As TXTextControl.HypertextLinkEventArgs) Handles txControl.HypertextLinkClicked
            If e.HypertextLink.Target.StartsWith("http") Then
                System.Diagnostics.Process.Start(e.HypertextLink.Target)
            End If
        End Sub
#End Region

#Region " Context Menus "

        Private Sub ContextMenu_Text_Popup(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles ContextMenu_Text.Opening
            ContextMenu_Text_TableProperties.Enabled = (Not (txControl.Tables.GetItem Is Nothing))
            Context_Menu_Text_DeleteField.Enabled = (Not (txControl.TextFields.GetItem Is Nothing)) OrElse (Not (txControl.ApplicationFields.GetItem Is Nothing))

            ContextMenu_Text_Cut.Enabled = txControl.CanCopy
            ContextMenu_Text_Copy.Enabled = txControl.CanCopy
            ContextMenu_Text_Paste.Enabled = txControl.CanPaste
        End Sub

        Private Sub ContextMenu_Images_Popup(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles ContextMenu_Images.Opening
            ContextMenu_Images_Cut.Enabled = txControl.CanCopy
            ContextMenu_Images_Copy.Enabled = txControl.CanCopy
            ContextMenu_Images_Paste.Enabled = txControl.CanPaste
        End Sub

        Private Sub ContextMenu_TextFrames_Popup(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles ContextMenu_TextFrames.Opening
            ContextMenu_TextFrames_Cut.Enabled = txControl.CanCopy
            ContextMenu_TextFrames_Copy.Enabled = txControl.CanCopy
            ContextMenu_TextFrames_Paste.Enabled = txControl.CanPaste
        End Sub

        Private Sub ContextMenu_TextFrames_Cut_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_TextFrames_Cut.Click
            Cut()
        End Sub

        Private Sub ContextMenu_TextFrames_Copy_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_TextFrames_Copy.Click
            Copy()
        End Sub

        Private Sub ContextMenu_TextFrames_Paste_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_TextFrames_Paste.Click
            Paste()
        End Sub

        Private Sub ContextMenu_TextFrames_FormatTextFrame_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_TextFrames_FormatTextFrame.Click
            If txControl.TextFrameAttributesDialog().Equals(System.Windows.Forms.DialogResult.OK) Then
                FileManager.setDocumentDirty(True, txControl.CanUndo)
            End If
        End Sub

        Private Sub ContextMenu_Images_Cut_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Images_Cut.Click
            Cut()
        End Sub

        Private Sub ContextMenu_Images_Copy_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Images_Copy.Click
            Copy()
        End Sub

        Private Sub ContextMenu_Images_Paste_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Images_Paste.Click
            Paste()
        End Sub

        Private Sub ContextMenu_Images_FormatImage_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Images_FormatImage.Click
            If txControl.ImageAttributesDialog() = System.Windows.Forms.DialogResult.OK Then
                FileManager.setDocumentDirty(True, txControl.CanUndo)
            End If
        End Sub

        Private Sub ContextMenu_Text_Cut_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_Cut.Click
            Cut()
        End Sub

        Private Sub ContextMenu_Text_Copy_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_Copy.Click
            Copy()
        End Sub

        Private Sub ContextMenu_Text_Paste_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_Paste.Click
            Paste()
        End Sub

        Private Sub ContextMenu_Text_Character_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_Character.Click
            txControl.FontDialog()
        End Sub

        Private Sub ContextMenu_Text_Paragraph_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_Paragraph.Click
            txControl.ParagraphFormatDialog()
        End Sub

        Private Sub ContextMenu_Text_BulletsAndNumbering_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_BulletsAndNumbering.Click
            txControl.ListFormatDialog()
        End Sub

        Private Sub ContextMenu_Text_InsertTable_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_InsertTable.Click
            RWebReportingWindow.InsertTableCommand.Execute(Me, Application.Current.MainWindow)
        End Sub

        Private Sub ContextMenu_Text_TableProperties_Click(ByVal sender As Object, ByVal e As EventArgs) Handles ContextMenu_Text_TableProperties.Click
            txControl.TableFormatDialog()
        End Sub

        Private Sub ContextMenu_Text_DeleteField_Click(ByVal sender As Object, ByVal e As EventArgs) Handles Context_Menu_Text_DeleteField.Click
            'delete the fielsd
            Dim appField As ApplicationField = txControl.ApplicationFields.GetItem
            If Not appField Is Nothing Then
                Dim mfi = Aggregate mf In Me.FieldsCollection
                          Where mf.FieldId = appField.ID
                          Into FirstOrDefault()

                If mfi IsNot Nothing Then
                    Me.DeleteMergeField(mfi)
                End If

                Dim mfc = Aggregate mf In Me.CustomsCollection
                          Where mf.FieldId = appField.ID
                          Into FirstOrDefault()

                If mfc IsNot Nothing Then
                    Me.DeleteMergeField(mfc)
                End If


            Else
                'check for textfield
                Dim tf As TextField = txControl.TextFields.GetItem
                If Not tf Is Nothing Then
                    Dim TableAtInputPosition As TXTextControl.Table = txControl.Tables.GetItem
                    Dim tblID As Integer
                    If Not TableAtInputPosition Is Nothing Then
                        If Not TableAtInputPosition.OuterMostTable Is Nothing Then
                            tblID = TableAtInputPosition.OuterMostTable.ID
                        Else
                            tblID = TableAtInputPosition.ID
                        End If
                    End If
                    Dim mergeTbl = Aggregate mt In Me.MergeTableList
                                   Where mt.DataTableID = tblID
                                   Into FirstOrDefault()

                    If mergeTbl IsNot Nothing AndAlso mergeTbl.GroupFieldList IsNot Nothing Then
                        Dim mfi = Aggregate mf In mergeTbl.GroupFieldList
                                  Where mf.FieldId = tf.ID
                                  Into FirstOrDefault()

                        If mfi IsNot Nothing Then
                            Me.DeleteMergeField(mfi)
                        End If
                    End If
                End If
            End If


        End Sub

        Public Sub mnuTable_Insert_ColumnToTheLeft()
            Dim TableAtInputPosition As TXTextControl.Table = txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                'get the current column
                Dim tblColumn As TableColumn = TableAtInputPosition.Columns.GetItem()
                tblColumn.Width = tblColumn.Width / 2

                txControl.Tables.GetItem.Columns.Add(TXTextControl.TableAddPosition.Before)
            End If

        End Sub

        Public Sub mnuTable_Insert_ColumnToTheRight()
            Dim TableAtInputPosition As TXTextControl.Table = txControl.Tables.GetItem
            If Not TableAtInputPosition Is Nothing Then
                'get the current column
                Dim tblColumn As TableColumn = TableAtInputPosition.Columns.GetItem()
                tblColumn.Width = tblColumn.Width / 2

                txControl.Tables.GetItem.Columns.Add(TXTextControl.TableAddPosition.After)
            End If



        End Sub

        Public Sub mnuTable_Insert_RowAbove()
            txControl.Tables.GetItem.Rows.Add(TXTextControl.TableAddPosition.Before, 1)
        End Sub

        Public Sub mnuTable_Insert_RowBelow()
            txControl.Tables.GetItem.Rows.Add(TXTextControl.TableAddPosition.After, 1)
        End Sub

        Public Sub mnuTable_Delete_Column()
            txControl.Tables.GetItem.Columns.Remove()
        End Sub

        Public Sub mnuTable_Delete_Rows()
            txControl.Tables.GetItem.Rows.Remove()
        End Sub

        Public Sub mnuTable_Delete_Table()
            txControl.Tables.Remove()
        End Sub

        Public Sub mnuTable_Split_Above()
            txControl.Tables.GetItem.Split(TXTextControl.TableAddPosition.Before)
        End Sub

        Public Sub mnuTable_Split_Below()
            txControl.Tables.GetItem.Split(TXTextControl.TableAddPosition.After)
        End Sub

        Public Sub mnuTable_Select_Table()
            txControl.Tables.GetItem.Select()


        End Sub

        Public Sub mnuTable_Select_Row()
            txControl.Tables.GetItem.Rows.GetItem.Select()
        End Sub

        Public Sub mnuTable_Select_Cell()
            txControl.Tables.GetItem.Cells.GetItem.Select()
        End Sub

        'Add YFC 20100827
        Public Sub mnuTable_Select_Column()
            txControl.Tables.GetItem.Columns.GetItem(2) 'Columns.GetItem.Select()
        End Sub

        Public Sub mnuTable_Properties()
            txControl.TableFormatDialog()
        End Sub

        Public Sub mnuTable_GridLines()
            txControl.Tables.GridLines = Not txControl.Tables.GridLines
        End Sub


        'bullets
        Public Sub mnuFormat_BulletsAndNumbering_Attributes()
            txControl.ListFormatDialog()
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_IncreaseLevel()
            txControl.Selection.ListFormat.Level += 1
            txControl.Selection.ListFormat.LeftIndent += txControl.Selection.ListFormat.HangingIndent
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_DecreaseLevel()
            txControl.Selection.ListFormat.Level -= 1
            txControl.Selection.ListFormat.LeftIndent -= txControl.Selection.ListFormat.HangingIndent
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_ArabicNumbers()
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Numbered
            txControl.Selection.ListFormat.NumberFormat = TXTextControl.NumberFormat.ArabicNumbers
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_CapitalLetters()
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Numbered
            txControl.Selection.ListFormat.NumberFormat = TXTextControl.NumberFormat.CapitalLetters
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_Letters()
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Numbered
            txControl.Selection.ListFormat.NumberFormat = TXTextControl.NumberFormat.Letters
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_RomanNumbers()
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Numbered
            txControl.Selection.ListFormat.NumberFormat = TXTextControl.NumberFormat.RomanNumbers
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_SmallRomanNumbers()
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Numbered
            txControl.Selection.ListFormat.NumberFormat = TXTextControl.NumberFormat.SmallRomanNumbers
        End Sub

        Public Sub mnuFormat_BulletsAndNumbering_Bullets()
            txControl.Selection.ListFormat.Type = TXTextControl.ListType.Bulleted
        End Sub
#End Region

#Region " Edit menu event handlers "

        Public Sub Cut()
            txControl.Cut()
        End Sub

        Public Sub Copy()
            txControl.Copy()
        End Sub

        Public Sub Paste()
            'If Clipboard.GetDataObject().GetDataPresent("TX32 Format") Then
            '    Dim stream = DirectCast(Clipboard.GetDataObject().GetData("TX32 Format"), IO.MemoryStream)
            '    Dim buffer(stream.Length - 1) As Byte
            '    stream.Read(buffer, 0, stream.Length)
            '    Dim clipboardContents = System.Text.Encoding.ASCII.GetString(buffer)
            '    Debug.Print(clipboardContents)
            '    txControl.Selection.Load(buffer, TXTextControl.StreamType.InternalUnicodeFormat)
            '    'Stop
            'ElseIf Clipboard.GetDataObject().GetDataPresent("HTML Format") Then
            '    Dim clipboardContents = Clipboard.GetDataObject().GetData("HTML Format").ToString
            '    Dim fragmentStart = clipboardContents.IndexOf("<!--StartFragment-->") + "<!--StartFragment-->".Length
            '    Dim fragmentLength = clipboardContents.IndexOf("<!--EndFragment-->") - fragmentStart
            '    Dim fragment = clipboardContents.Substring(fragmentStart, fragmentLength).Replace("<!--[if supportFields]>", "").Replace("<![endif]-->", "").Trim
            '    txControl.Selection.Load(fragment, TXTextControl.StringStreamType.HTMLFormat)
            'Else
            txControl.Paste()
            'End If
        End Sub

        Public Sub Undo()
            txControl.Undo()
        End Sub

        Public Sub Redo()
            txControl.Redo()
        End Sub

        Public Sub Find()
            txControl.Find()
        End Sub
#End Region

#Region "Headers and Footers"
        Public Sub InsertPageNumberField()




            Dim headerFooter = Me.RecentHeaderFooter

            Debug.Assert(headerFooter IsNot Nothing)
            If Not headerFooter.PageNumberFields.CanAdd Then
                headerFooter.Activate()
            End If
            headerFooter.PageNumberFields.Add(New TXTextControl.PageNumberField(1, NumberFormat.ArabicNumbers))
        End Sub
        Public Sub UpdateSectionPageNumber(ByVal sectionNumber As Integer, ByVal startNumber As Integer?, ByVal numberFormat As NumberFormat)
            Dim section = Me.txControl.Sections(sectionNumber)
            If section Is Nothing Then
                Throw New InvalidOperationException("The specified section does not exist")
            End If
            Dim sectionState = Me.TemplateState.MainDocumentState.SafeGetSectionState(sectionNumber)
            sectionState.StartPageNumber = startNumber
            sectionState.NumberFormat = numberFormat
            For Each pageNumberField In From hf In section.HeadersAndFooters.Cast(Of HeaderFooter)()
                                        From pnf In hf.PageNumberFields.Cast(Of PageNumberField)()
                                        Select pnf
                If startNumber.HasValue Then
                    pageNumberField.StartNumber = startNumber.Value
                    'pageNumberField.Text = startNumber.Value.ToString()
                Else
                    pageNumberField.StartNumber = 1
                    'pageNumberField.Text = "1"
                End If
                pageNumberField.NumberFormat = numberFormat
            Next


            'Dim selection As Selection = New Selection()
            'selection.Text = "1"
            'Me.txControl.Sections(3).HeadersAndFooters.GetItem(HeaderFooterType.Footer).Selection = selection
        End Sub
#End Region

        Public Sub print()
            Me.txControl.Print(FileManager.DocumentShortTitle)
        End Sub

        Public Sub PrintPreview()
            Me.txControl.PrintPreview(FileManager.DocumentShortTitle)
        End Sub

        Sub ViewHeaders()
            Try
                Dim CurrentSection As TXTextControl.Section = txControl.Sections.GetItem()
                Dim HeaderFooter As TXTextControl.HeaderFooter = Nothing
                If CurrentSection.HeadersAndFooters.GetItem(TXTextControl.HeaderFooterType.FirstPageHeader) IsNot Nothing Then
                    HeaderFooter = CurrentSection.HeadersAndFooters.GetItem(TXTextControl.HeaderFooterType.FirstPageHeader)
                ElseIf CurrentSection.HeadersAndFooters.GetItem(TXTextControl.HeaderFooterType.Header) IsNot Nothing Then
                    HeaderFooter = CurrentSection.HeadersAndFooters.GetItem(TXTextControl.HeaderFooterType.Header)
                Else
                    CurrentSection.HeadersAndFooters.Add(TXTextControl.HeaderFooterType.Header)
                    txControl.HeaderFooterActivationStyle = TXTextControl.HeaderFooterActivationStyle.ActivateClick
                    HeaderFooter = CurrentSection.HeadersAndFooters.GetItem(TXTextControl.HeaderFooterType.Header)
                End If
                HeaderFooter.Activate()
            Catch ex As Exception
                System.Windows.Forms.MessageBox.Show(ex.Message, "TX Text Control Words")
            End Try
        End Sub


        'Add YFC 20120910
        Public Sub mnuTable_Merge_Cells()
            If txControl.Tables.GetItem.CanMergeCells Then txControl.Tables.GetItem.MergeCells()
        End Sub

        'Add YFC 20120910
        Public Sub mnuTable_Split_Cells()
            If txControl.Tables.GetItem.CanSplitCells Then txControl.Tables.GetItem.SplitCells()
        End Sub


        Private ColorDialog1 As New System.Windows.Forms.ColorDialog


        Private Function ColorToBGR(ByVal color As System.Drawing.Color) As Integer
            Return color.B * 65536 + color.G * 256 + color.R
        End Function

        Public Sub Format_TextColor()
            ColorDialog1 = New ColorDialog()
            Dim m_CustomColors As New List(Of Integer)()
            m_CustomColors = MainWindow.ApplicationSettings.GetCustomColors

            If m_CustomColors.Count < 16 Then
                m_CustomColors.Add(ColorToBGR(txControl.Selection.ForeColor))
            End If
            ColorDialog1.CustomColors = m_CustomColors.ToArray()
            ColorDialog1.Color = txControl.Selection.ForeColor
            If ColorDialog1.ShowDialog() = System.Windows.Forms.DialogResult.OK Then
                MainWindow.ApplicationSettings.SetCustomColors(ColorDialog1.CustomColors)
                txControl.Selection.ForeColor = ColorDialog1.Color
            End If
        End Sub

        Public Sub Format_TextbackgroundColor()
            ColorDialog1 = New ColorDialog()
            Dim m_CustomColors As New List(Of Integer)()
            m_CustomColors = MainWindow.ApplicationSettings.GetCustomColors
            If m_CustomColors.Count < 16 Then
                m_CustomColors.Add(ColorToBGR(txControl.Selection.TextBackColor))
            End If
            ColorDialog1.CustomColors = m_CustomColors.ToArray()
            ColorDialog1.Color = txControl.Selection.TextBackColor
            If ColorDialog1.ShowDialog() = System.Windows.Forms.DialogResult.OK Then
                MainWindow.ApplicationSettings.SetCustomColors(ColorDialog1.CustomColors)
                txControl.Selection.TextBackColor = ColorDialog1.Color
            End If
        End Sub

        Public Sub Format_DocumentBackgroundColor()
            ColorDialog1 = New ColorDialog()
            Dim m_CustomColors As New List(Of Integer)()
            m_CustomColors = MainWindow.ApplicationSettings.GetCustomColors

            If m_CustomColors.Count < 16 Then
                m_CustomColors.Add(ColorToBGR(txControl.BackColor))
            End If
            ColorDialog1.CustomColors = m_CustomColors.ToArray()
            ColorDialog1.Color = txControl.BackColor
            If ColorDialog1.ShowDialog() = System.Windows.Forms.DialogResult.OK Then
                MainWindow.ApplicationSettings.SetCustomColors(ColorDialog1.CustomColors)
                txControl.BackColor = ColorDialog1.Color
            End If
        End Sub

        Private Sub enabletoolbarbuttons()
            'enabletoolbarbuttons()



        End Sub


        Public Sub FormattPainter()
            _useFormatPainter = True
            _selFormatPainter = CreateFormatPainterSelection()
            txControl.Cursor = Cursors.IBeam

        End Sub

        Private Function CreateFormatPainterSelection() As Selection
            Dim selFormatPainter As Selection = New Selection()
            selFormatPainter.Baseline = txControl.Selection.Baseline
            selFormatPainter.Bold = txControl.Selection.Bold
            selFormatPainter.FontName = txControl.Selection.FontName
            selFormatPainter.FontSize = txControl.Selection.FontSize
            selFormatPainter.ForeColor = txControl.Selection.ForeColor
            selFormatPainter.Italic = txControl.Selection.Italic
            selFormatPainter.ListFormat = txControl.Selection.ListFormat
            selFormatPainter.ParagraphFormat = txControl.Selection.ParagraphFormat
            selFormatPainter.Strikeout = txControl.Selection.Strikeout
            selFormatPainter.TextBackColor = txControl.Selection.TextBackColor
            selFormatPainter.Underline = txControl.Selection.Underline

            Return selFormatPainter
        End Function

        Private _useFormatPainter As Boolean = False
        Private Function UseFormatPainterSelection() As Boolean
            txControl.Selection = _selFormatPainter
            _useFormatPainter = False
            Return True
        End Function

        Private Sub txTextControl_MouseUp(ByVal sender As Object, ByVal e As MouseEventArgs) Handles txControl.MouseUp
            If _useFormatPainter Then
                UseFormatPainterSelection()
                txControl.Cursor = Cursors.Default
            End If
        End Sub

        Public Property ForPublishWellId As String
        Public Property ForPublishHoleID As String

        Public Sub RefreshEditor()
            Try
                If Me.TemplateState.MainDocumentState.WellId Is Nothing Then
                    Me.TemplateState.MainDocumentState.HoleID = Me.ForPublishHoleID
                    Me.TemplateState.MainDocumentState.WellId = Me.ForPublishWellId

                    Me.ForPublishHoleID = Nothing
                    Me.ForPublishWellId = Nothing
                End If

                If Me.TemplateState.MainDocumentState.WellId IsNot Nothing Then
                    If Me.TemplateState IsNot Nothing AndAlso MainWindow.Repository.CurrentWell IsNot Nothing Then
                        Dim blnNewTemplate As Boolean = False
                        If Me.FileManager.DocumentShortTitle = "[untitled.rwx]" Then
                            Me.FileManager.DocumentTitleCetak = "[untitled.rwx]"
                            blnNewTemplate = True
                        Else
                            If Me.FileManager.DocumentTitleCetak = "[untitled.rwx]" Then
                                blnNewTemplate = True
                            End If
                        End If

                        Dim oldFilename = Me.FileManager.DocumentFileName

                        If Not blnNewTemplate Then
                            If Me.FileManager.OldFileName = String.Empty Then
                                Me.FileManager.OldFileName = oldFilename
                            End If
                        End If

                        Dim tempFile = My.Computer.FileSystem.GetTempFileName() & ".rwx"
                        Dim repository As DataRepository = MainWindow.Repository

                        If Me.LivePreview Then
                            'Me.SaveAsTemplate(DocumentType.Template, Me.DocumentWellDefinition, tempFile, TemplateState.MainDocumentState.DGRTemplate)
                            If Me.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate Then

                                Me.ForPublishHoleID = Me.TemplateState.MainDocumentState.HoleID
                                Me.ForPublishWellId = Me.TemplateState.MainDocumentState.WellId


                                Me.SaveAsTemplate(TemplateState.MainDocumentState.DocType, Nothing, tempFile, TemplateState.MainDocumentState.DGRTemplate)
                            Else
                                Me.SaveAsTemplate(TemplateState.MainDocumentState.DocType, Me.DocumentWellDefinition, tempFile, TemplateState.MainDocumentState.DGRTemplate)
                            End If

                            If blnNewTemplate Then
                                Me.FileManager.DocumentTitleCetak = "[untitled.rwx]"
                            End If
                        Else
                            tempFile = oldFilename
                            If blnNewTemplate Then
                                oldFilename = String.Empty
                                Me.FileManager.DocumentFileName = String.Empty
                            Else
                                oldFilename = Me.FileManager.OldFileName
                                Me.FileManager.OldFileName = String.Empty
                            End If
                        End If

                        Me.txControl.Focus()
                        Me.DoMerge(True, oldFilename, tempFile, repository)
                        Me.txControl.Focus()


                        'Me.txControl.Focus()
                        'Me.DoMerge()
                        'Me.txControl.Focus()



                        'editor.LoadNewTemplate(ucBaseEditor.DocumentType.MasterTemplate, Selection.WellDefn, isDgr)
                    End If
                End If
            Catch ex As Exception
                'Logger.Log(ex)
                'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

                RWebReportingWindow.MessageLogger(ex)

                'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
                'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
                '    Logger.OpenLocationLogger()
                'End If
            End Try
        End Sub

        Public Sub CullSectionState()
            Dim allSectionKeys = Aggregate sectionState In Me.TemplateState.MainDocumentState.Sections
                                 Select sectionState.Key
                                 Into ToList()

            Dim keepSectionKeys = Aggregate sectionState In Me.TemplateState.MainDocumentState.Sections
                                  Join documentSection In Me.txControl.GetSections()
                                  On sectionState.Key Equals documentSection.Number
                                  Select sectionState.Key
                                  Into ToList()

            For Each key In allSectionKeys.Except(keepSectionKeys)
                Me.TemplateState.MainDocumentState.Sections.Remove(key)
            Next
        End Sub

        'YFC 20150313
        Public Sub PublishTest(ByVal repository As DataRepository)
            Dim messageError As String = String.Empty

            Try

                _LivePreview = True

                DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                Me.RefreshEditor()
                Me.NotifyPropertyChanged("LivePreview")

                Dim newFile = Me.SaveAsDocumentTest()

                DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                If newFile IsNot Nothing Then
                    Dim objTOC As TableOfContents = New TableOfContents(newFile)
                    objTOC.GenerateReferences(messageError)
                    repository.WordApplication = objTOC.GetWord
                    objTOC = Nothing
                End If

                DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value = DirectCast(Application.Current, RWebReporting.Application).ProgressBarReporting.ProgressBar1.Value + 1

                ''YFC 20121019 -- Thow Message Error
                'If messageError <> String.Empty Then
                '    Windows.MessageBox.Show(messageError.ToString(), "R-Web Reporting")
                'End If

                _LivePreview = False

                'Me.RefreshEditor()
                'Me.NotifyPropertyChanged("LivePreview")

            Catch ex As Exception
                'Windows.MessageBox.Show("Masuk Error Publish Tested")

                RWebReportingWindow.MessageLogger(ex)

            End Try
        End Sub

        Private Function SaveAsDocumentTest() As String
            Try
                Dim curStreamType As TXTextControl.StreamType
                curStreamType = TXTextControl.StreamType.WordprocessingML

                Dim newSaveSettings = New TXTextControl.SaveSettings() With {.DocumentTitle = String.Empty}
                
                'Me.FileManager.FileOpen()
                'Return Nothing

                If Not Me.FileManager.FileSaveAs(curStreamType, newSaveSettings, My.Settings.PathFileReport) Then
                    Return Nothing
                End If

                Dim newFile = newSaveSettings.SavedFile
                If My.Settings.CategoryTemplate <> "RWEB5" Then
                    WordProcessingMLPostProcessor.ProcessFile(newFile, Me.TemplateState)
                End If
                Return newFile

            Catch ex As Exception
                Windows.MessageBox.Show(ex.Message, "R-Web Reporting")

                'Windows.MessageBox.Show("Masuk Error Save Document")

                RWebReportingWindow.MessageLogger(ex)

                Return Nothing
            End Try
        End Function

        Public Sub Publish(ByVal saveAsDocType As String, ByVal repository As DataRepository)
            'Dim oldFilename = Me.FileManager.DocumentFileName
            'Dim tempFile = My.Computer.FileSystem.GetTempFileName() & ".rwx"
            Dim messageError As String = String.Empty

            Try
                'Me.SaveAsTemplate(DocumentType.Template, Me.DocumentWellDefinition, tempFile, TemplateState.MainDocumentState.DGRTemplate)

                'Me.MergeToPublish()

                If _LivePreview Then
                    _LivePreview = False

                    Me.RefreshEditor()
                    Me.NotifyPropertyChanged("LivePreview")
                End If

                _LivePreview = True

                Me.RefreshEditor()
                Me.NotifyPropertyChanged("LivePreview")

                Dim newFile = Me.SaveAsDocument(saveAsDocType)


                If newFile IsNot Nothing Then
                    '//ARS-20111113a
                    Dim objTOC As TableOfContents = New TableOfContents(newFile)
                    objTOC.GenerateReferences(messageError)
                    objTOC = Nothing
                    'ucBaseEditor.MainWindow.OpenDocument(newFile)
                End If

                ''YFC 20121019 -- Thow Message Error
                'If messageError <> String.Empty Then
                '    Windows.MessageBox.Show(messageError.ToString(), "R-Web Reporting")
                'End If

                'Me.ReloadTemplate(oldFilename, tempFile, repository)

                _LivePreview = False

                Me.RefreshEditor()
                Me.NotifyPropertyChanged("LivePreview")

            Catch ex As Exception
                'Logger.Log(ex)
                'Windows.MessageBox.Show(ex.Message.ToString(), "R-Web Reporting")

                RWebReportingWindow.MessageLogger(ex)

                'Logger.Log(New Exception("Failed to generate template, please see reporting log file. Detail: " & ex.Message, ex))
                'If Windows.MessageBox.Show("Failed to generate template, please see reporting log file", "R-Web Reporting") = vbOK Then
                '    Logger.OpenLocationLogger()
                'End If
            End Try


        End Sub

        'Public Sub Publish(ByVal saveAsDocType As String, ByVal repository As DataRepository)
        '    Dim oldFilename = Me.FileManager.DocumentFileName
        '    Dim tempFile = My.Computer.FileSystem.GetTempFileName() & ".rwx"
        '    Dim messageError As String = String.Empty

        '    Try
        '        Me.SaveAsTemplate(DocumentType.Template, Me.DocumentWellDefinition, tempFile, TemplateState.MainDocumentState.DGRTemplate)

        '        Me.MergeToPublish()

        '        Dim newFile = Me.SaveAsDocument(saveAsDocType)


        '        If newFile IsNot Nothing Then
        '            '//ARS-20111113a
        '            Dim objTOC As TableOfContents = New TableOfContents(newFile)
        '            objTOC.GenerateReferences(messageError)
        '            objTOC = Nothing
        '            'ucBaseEditor.MainWindow.OpenDocument(newFile)
        '        End If

        '        'YFC 20121019 -- Thow Message Error
        '        If messageError <> String.Empty Then
        '            Windows.MessageBox.Show(messageError.ToString(), "R-Web Reporting")
        '        End If

        '        Me.ReloadTemplate(oldFilename, tempFile, repository)

        '        _LivePreview = False

        '    Catch ex As Exception
        '        Windows.MessageBox.Show(ex.Message.ToString(), "R-Web Reporting")

        '    End Try


        'End Sub

        ''Add YFC 20120703
        'Public Function IsCrossTab(ByVal TableId As Integer) As Boolean

        '    If Not objTableCrossTab.ContainsKey(TableId) Then
        '        Return False
        '    End If

        '    Return Me.objTableCrossTab(TableId)

        'End Function



        'Private Sub MergeToPublish()
        '    Try
        '        If Me.LivePreview Then
        '            Me.LivePreview = False
        '        End If

        '        _LivePreview = True

        '        Me.txControl.Focus()

        '        Me.DoMerge(True)

        '        Me.txControl.Focus()
        '    Catch ex As Exception
        '        Logger.Log(ex)

        '        Windows.MessageBox.Show(ex.Message, "R-Web Reporting")
        '    End Try


        'End Sub

        Private Function SaveAsDocument(ByVal saveAsDocType As String) As String
            Try
                Dim curStreamType As TXTextControl.StreamType
                If String.IsNullOrEmpty(saveAsDocType) Then
                    curStreamType = FileHandler.DefaultSaveTypes
                ElseIf saveAsDocType = "doc" Then
                    curStreamType = TXTextControl.StreamType.MSWord
                ElseIf saveAsDocType = "docx" Then
                    curStreamType = TXTextControl.StreamType.WordprocessingML
                End If


                Dim newSaveSettings = New TXTextControl.SaveSettings() With {.DocumentTitle = String.Empty}
                'newSaveSettings.DocumentBasePath = "C:\"
                If Not Me.FileManager.FileSaveAs(curStreamType, newSaveSettings) Then
                    Return Nothing
                End If

                Dim newFile = newSaveSettings.SavedFile
                WordProcessingMLPostProcessor.ProcessFile(newFile, Me.TemplateState)
                Return newFile

            Catch ex As Exception
                'Windows.MessageBox.Show(ex.Message, "R-Web Reporting")
                RWebReportingWindow.MessageLogger(ex)
                Return Nothing
            End Try
        End Function

        Private Sub ReloadTemplate(ByVal oldFilename As String, ByVal tempfile As String, ByVal repository As DataRepository)
            Try
                Me.InternalOpenTemplate(tempfile, False, repository)
                Me.FileManager.DocumentFileName = oldFilename
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)

            End Try
        End Sub

#Region "INotifyPropertyChanged"
        Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
            If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
        End Sub
        Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
#End Region



        Private Sub _MergeTableList_CollectionChanged(ByVal sender As Object, ByVal e As System.Collections.Specialized.NotifyCollectionChangedEventArgs) Handles _MergeTableList.CollectionChanged
            Debug.Print("_MergeTableList_CollectionChanged")
        End Sub

        Private Sub FieldsCollection_CollectionChanged(ByVal sender As Object, ByVal e As System.Collections.Specialized.NotifyCollectionChangedEventArgs) Handles FieldsCollection.CollectionChanged
            Debug.Print("FieldsCollection_CollectionChanged")
        End Sub

        Private Sub CustomsCollection_CollectionChanged(ByVal sender As Object, ByVal e As System.Collections.Specialized.NotifyCollectionChangedEventArgs) Handles CustomsCollection.CollectionChanged
            Debug.Print("CustomsCollection_CollectionChanged")
        End Sub

        Protected Overrides Sub Finalize()
            MyBase.Finalize()
        End Sub

        Private Sub ucBaseEditor_Resize(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Resize

            'txSideRulerBar.Height = Me.Height - 67 '(Me.Height - 481)  'Me.txStatusBar.Height
            'txControl.Height = Me.Height - 70  '- Me.ToolStrip1.Height - Me.txTopRulerBar.Height - Me.txStatusBar.Height
            'txControl.Width = Me.Width - 23 '(Me.Width - 1290)
            ''    Me.OnResize(e)
        End Sub
    End Class
End Namespace
