Namespace TextUtility
    <Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
    Partial Class ucBaseEditor
        Inherits System.Windows.Forms.UserControl
        'UserControl overrides dispose to clean up the component list.
        <System.Diagnostics.DebuggerNonUserCode()> _
        Protected Overrides Sub Dispose(ByVal disposing As Boolean)
            Try
                If disposing AndAlso components IsNot Nothing Then
                    components.Dispose()
                End If
            Finally
                MyBase.Dispose(disposing)
            End Try
        End Sub
        'Required by the Windows Form Designer
        Private components As System.ComponentModel.IContainer
        'NOTE: The following procedure is required by the Windows Form Designer
        'It can be modified using the Windows Form Designer.  
        'Do not modify it using the code editor.
        <System.Diagnostics.DebuggerStepThrough()> _
        Private Sub InitializeComponent()
            Me.components = New System.ComponentModel.Container()
            Me.txStatusBar = New TXTextControl.StatusBar()
            Me.txTopRulerBar = New TXTextControl.RulerBar()
            Me.txSideRulerBar = New TXTextControl.RulerBar()
            Me.ContextMenu_Images = New System.Windows.Forms.ContextMenuStrip(Me.components)
            Me.ContextMenu_Images_Cut = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Images_Copy = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Images_Paste = New System.Windows.Forms.ToolStripMenuItem()
            Me.ToolStripMenuItem1 = New System.Windows.Forms.ToolStripSeparator()
            Me.ContextMenu_Images_FormatImage = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text = New System.Windows.Forms.ContextMenuStrip(Me.components)
            Me.ContextMenu_Text_Cut = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text_Copy = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text_Paste = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text_Character = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text_Paragraph = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text_BulletsAndNumbering = New System.Windows.Forms.ToolStripMenuItem()
            Me.ToolStripMenuItem2 = New System.Windows.Forms.ToolStripSeparator()
            Me.ContextMenu_Text_InsertTable = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_Text_TableProperties = New System.Windows.Forms.ToolStripMenuItem()
            Me.ToolStripMenuItem3 = New System.Windows.Forms.ToolStripSeparator()
            Me.Context_Menu_Text_DeleteField = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_TextFrames = New System.Windows.Forms.ContextMenuStrip(Me.components)
            Me.ContextMenu_TextFrames_Cut = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_TextFrames_Copy = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_TextFrames_Paste = New System.Windows.Forms.ToolStripMenuItem()
            Me.ContextMenu_TextFrames_FormatTextFrame = New System.Windows.Forms.ToolStripMenuItem()
            Me.txControlPanel = New System.Windows.Forms.Panel()
            Me.txButtonBar = New TXTextControl.ButtonBar()
            Me.ToolStripManual = New System.Windows.Forms.ToolStrip()
            Me.informationPanel = New System.Windows.Forms.Panel()
            Me.TableFieldsProgressBar = New System.Windows.Forms.ProgressBar()
            Me.DataFieldsProgressBar = New System.Windows.Forms.ProgressBar()
            Me.Label4 = New System.Windows.Forms.Label()
            Me.Label6 = New System.Windows.Forms.Label()
            Me.Label2 = New System.Windows.Forms.Label()
            Me.Label1 = New System.Windows.Forms.Label()
            Me.lblMessage = New System.Windows.Forms.Label()
            Me.txToolTip = New System.Windows.Forms.ToolTip(Me.components)
            Me.txControl = New RWebReporting.CustomTextControl()
            Me.txTempControl = New RWebReporting.CustomTextControl()
            Me.ContextMenu_Images.SuspendLayout()
            Me.ContextMenu_Text.SuspendLayout()
            Me.ContextMenu_TextFrames.SuspendLayout()
            Me.txControlPanel.SuspendLayout()
            Me.informationPanel.SuspendLayout()
            Me.SuspendLayout()
            '
            'txStatusBar
            '
            Me.txStatusBar.BackColor = System.Drawing.SystemColors.Control
            Me.txStatusBar.Dock = System.Windows.Forms.DockStyle.Bottom
            Me.txStatusBar.Location = New System.Drawing.Point(0, 489)
            Me.txStatusBar.Name = "txStatusBar"
            Me.txStatusBar.Size = New System.Drawing.Size(796, 22)
            Me.txStatusBar.TabIndex = 2
            '
            'txTopRulerBar
            '
            Me.txTopRulerBar.Dock = System.Windows.Forms.DockStyle.Top
            Me.txTopRulerBar.Location = New System.Drawing.Point(0, 28)
            Me.txTopRulerBar.Name = "txTopRulerBar"
            Me.txTopRulerBar.Size = New System.Drawing.Size(796, 25)
            Me.txTopRulerBar.TabIndex = 3
            Me.txTopRulerBar.Text = "RulerBar1"
            '
            'txSideRulerBar
            '
            Me.txSideRulerBar.Alignment = TXTextControl.RulerBarAlignment.Left
            Me.txSideRulerBar.Dock = System.Windows.Forms.DockStyle.Left
            Me.txSideRulerBar.Location = New System.Drawing.Point(0, 53)
            Me.txSideRulerBar.Name = "txSideRulerBar"
            Me.txSideRulerBar.Size = New System.Drawing.Size(25, 436)
            Me.txSideRulerBar.TabIndex = 4
            Me.txSideRulerBar.Text = "RulerBar2"
            '
            'ContextMenu_Images
            '
            Me.ContextMenu_Images.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.ContextMenu_Images_Cut, Me.ContextMenu_Images_Copy, Me.ContextMenu_Images_Paste, Me.ToolStripMenuItem1, Me.ContextMenu_Images_FormatImage})
            Me.ContextMenu_Images.Name = "ContextMenu_Images"
            Me.ContextMenu_Images.Size = New System.Drawing.Size(165, 98)
            '
            'ContextMenu_Images_Cut
            '
            Me.ContextMenu_Images_Cut.Name = "ContextMenu_Images_Cut"
            Me.ContextMenu_Images_Cut.Size = New System.Drawing.Size(164, 22)
            Me.ContextMenu_Images_Cut.Text = "Cu&t"
            '
            'ContextMenu_Images_Copy
            '
            Me.ContextMenu_Images_Copy.Name = "ContextMenu_Images_Copy"
            Me.ContextMenu_Images_Copy.Size = New System.Drawing.Size(164, 22)
            Me.ContextMenu_Images_Copy.Text = "&Copy"
            '
            'ContextMenu_Images_Paste
            '
            Me.ContextMenu_Images_Paste.Name = "ContextMenu_Images_Paste"
            Me.ContextMenu_Images_Paste.Size = New System.Drawing.Size(164, 22)
            Me.ContextMenu_Images_Paste.Text = "&Paste"
            '
            'ToolStripMenuItem1
            '
            Me.ToolStripMenuItem1.Name = "ToolStripMenuItem1"
            Me.ToolStripMenuItem1.Size = New System.Drawing.Size(161, 6)
            '
            'ContextMenu_Images_FormatImage
            '
            Me.ContextMenu_Images_FormatImage.Name = "ContextMenu_Images_FormatImage"
            Me.ContextMenu_Images_FormatImage.Size = New System.Drawing.Size(164, 22)
            Me.ContextMenu_Images_FormatImage.Text = "Format &Image..."
            '
            'ContextMenu_Text
            '
            Me.ContextMenu_Text.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.ContextMenu_Text_Cut, Me.ContextMenu_Text_Copy, Me.ContextMenu_Text_Paste, Me.ContextMenu_Text_Character, Me.ContextMenu_Text_Paragraph, Me.ContextMenu_Text_BulletsAndNumbering, Me.ToolStripMenuItem2, Me.ContextMenu_Text_InsertTable, Me.ContextMenu_Text_TableProperties, Me.ToolStripMenuItem3, Me.Context_Menu_Text_DeleteField})
            Me.ContextMenu_Text.Name = "ContextMenu_Text"
            Me.ContextMenu_Text.Size = New System.Drawing.Size(204, 214)
            '
            'ContextMenu_Text_Cut
            '
            Me.ContextMenu_Text_Cut.Name = "ContextMenu_Text_Cut"
            Me.ContextMenu_Text_Cut.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_Cut.Text = "Cu&t"
            '
            'ContextMenu_Text_Copy
            '
            Me.ContextMenu_Text_Copy.Name = "ContextMenu_Text_Copy"
            Me.ContextMenu_Text_Copy.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_Copy.Text = "&Copy"
            '
            'ContextMenu_Text_Paste
            '
            Me.ContextMenu_Text_Paste.Name = "ContextMenu_Text_Paste"
            Me.ContextMenu_Text_Paste.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_Paste.Text = "&Paste"
            '
            'ContextMenu_Text_Character
            '
            Me.ContextMenu_Text_Character.Name = "ContextMenu_Text_Character"
            Me.ContextMenu_Text_Character.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_Character.Text = "C&haracter..."
            '
            'ContextMenu_Text_Paragraph
            '
            Me.ContextMenu_Text_Paragraph.Name = "ContextMenu_Text_Paragraph"
            Me.ContextMenu_Text_Paragraph.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_Paragraph.Text = "Pa&ragraph..."
            '
            'ContextMenu_Text_BulletsAndNumbering
            '
            Me.ContextMenu_Text_BulletsAndNumbering.Name = "ContextMenu_Text_BulletsAndNumbering"
            Me.ContextMenu_Text_BulletsAndNumbering.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_BulletsAndNumbering.Text = "Bullets and &Numbering..."
            '
            'ToolStripMenuItem2
            '
            Me.ToolStripMenuItem2.Name = "ToolStripMenuItem2"
            Me.ToolStripMenuItem2.Size = New System.Drawing.Size(200, 6)
            '
            'ContextMenu_Text_InsertTable
            '
            Me.ContextMenu_Text_InsertTable.Name = "ContextMenu_Text_InsertTable"
            Me.ContextMenu_Text_InsertTable.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_InsertTable.Text = "&Insert Table..."
            '
            'ContextMenu_Text_TableProperties
            '
            Me.ContextMenu_Text_TableProperties.Name = "ContextMenu_Text_TableProperties"
            Me.ContextMenu_Text_TableProperties.Size = New System.Drawing.Size(203, 22)
            Me.ContextMenu_Text_TableProperties.Text = "T&able Properties..."
            '
            'ToolStripMenuItem3
            '
            Me.ToolStripMenuItem3.Name = "ToolStripMenuItem3"
            Me.ToolStripMenuItem3.Size = New System.Drawing.Size(200, 6)
            '
            'Context_Menu_Text_DeleteField
            '
            Me.Context_Menu_Text_DeleteField.Name = "Context_Menu_Text_DeleteField"
            Me.Context_Menu_Text_DeleteField.Size = New System.Drawing.Size(203, 22)
            Me.Context_Menu_Text_DeleteField.Text = "Delete Field"
            '
            'ContextMenu_TextFrames
            '
            Me.ContextMenu_TextFrames.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.ContextMenu_TextFrames_Cut, Me.ContextMenu_TextFrames_Copy, Me.ContextMenu_TextFrames_Paste, Me.ContextMenu_TextFrames_FormatTextFrame})
            Me.ContextMenu_TextFrames.Name = "ContextMenu_TextFrames"
            Me.ContextMenu_TextFrames.Size = New System.Drawing.Size(190, 92)
            '
            'ContextMenu_TextFrames_Cut
            '
            Me.ContextMenu_TextFrames_Cut.Name = "ContextMenu_TextFrames_Cut"
            Me.ContextMenu_TextFrames_Cut.Size = New System.Drawing.Size(189, 22)
            Me.ContextMenu_TextFrames_Cut.Text = "Cu&t"
            '
            'ContextMenu_TextFrames_Copy
            '
            Me.ContextMenu_TextFrames_Copy.Name = "ContextMenu_TextFrames_Copy"
            Me.ContextMenu_TextFrames_Copy.Size = New System.Drawing.Size(189, 22)
            Me.ContextMenu_TextFrames_Copy.Text = "&Copy"
            '
            'ContextMenu_TextFrames_Paste
            '
            Me.ContextMenu_TextFrames_Paste.Name = "ContextMenu_TextFrames_Paste"
            Me.ContextMenu_TextFrames_Paste.Size = New System.Drawing.Size(189, 22)
            Me.ContextMenu_TextFrames_Paste.Text = "&Paste"
            '
            'ContextMenu_TextFrames_FormatTextFrame
            '
            Me.ContextMenu_TextFrames_FormatTextFrame.Name = "ContextMenu_TextFrames_FormatTextFrame"
            Me.ContextMenu_TextFrames_FormatTextFrame.Size = New System.Drawing.Size(189, 22)
            Me.ContextMenu_TextFrames_FormatTextFrame.Text = "Format Te&xt Frame..."
            '
            'txControlPanel
            '
            Me.txControlPanel.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
            Me.txControlPanel.Controls.Add(Me.txControl)
            Me.txControlPanel.Controls.Add(Me.txSideRulerBar)
            Me.txControlPanel.Controls.Add(Me.txTopRulerBar)
            Me.txControlPanel.Controls.Add(Me.txButtonBar)
            Me.txControlPanel.Controls.Add(Me.txStatusBar)
            Me.txControlPanel.Controls.Add(Me.ToolStripManual)
            Me.txControlPanel.Controls.Add(Me.txTempControl)
            Me.txControlPanel.Dock = System.Windows.Forms.DockStyle.Fill
            Me.txControlPanel.Location = New System.Drawing.Point(0, 0)
            Me.txControlPanel.Name = "txControlPanel"
            Me.txControlPanel.Size = New System.Drawing.Size(796, 511)
            Me.txControlPanel.TabIndex = 5
            '
            'txButtonBar
            '
            Me.txButtonBar.BackColor = System.Drawing.SystemColors.Control
            Me.txButtonBar.ButtonOffsets = New Integer() {10, 10, 10, 0, 0, 10, 0, 0, 0, 10, 0, 0, 10, 10, 10, 0, 0, 0, 0, 0, 0, 0}
            Me.txButtonBar.ButtonPositions = New TXTextControl.Button() {TXTextControl.Button.FontNameComboBox, TXTextControl.Button.FontSizeComboBox, TXTextControl.Button.FontBoldButton, TXTextControl.Button.FontItalicButton, TXTextControl.Button.FontUnderlineButton, TXTextControl.Button.AlignmentLeftButton, TXTextControl.Button.AlignmentRightButton, TXTextControl.Button.AlignmentCenteredButton, TXTextControl.Button.AlignmentJustifiedButton, TXTextControl.Button.ListNumberedButton, TXTextControl.Button.ListBulletedButton, TXTextControl.Button.ListStructuredButton, TXTextControl.Button.TabSelectionButton, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None, TXTextControl.Button.None}
            Me.txButtonBar.ButtonSeparators = New Boolean() {False, False, True, False, False, True, False, False, False, True, False, False, True, True, True, False, False, False, False, False, False, False}
            Me.txButtonBar.Dock = System.Windows.Forms.DockStyle.Top
            Me.txButtonBar.Location = New System.Drawing.Point(0, 0)
            Me.txButtonBar.Name = "txButtonBar"
            Me.txButtonBar.Size = New System.Drawing.Size(796, 28)
            Me.txButtonBar.TabIndex = 6
            Me.txButtonBar.Text = "ButtonBar1"
            '
            'ToolStripManual
            '
            Me.ToolStripManual.Dock = System.Windows.Forms.DockStyle.None
            Me.ToolStripManual.Location = New System.Drawing.Point(0, 0)
            Me.ToolStripManual.Name = "ToolStripManual"
            Me.ToolStripManual.Size = New System.Drawing.Size(109, 25)
            Me.ToolStripManual.TabIndex = 7
            Me.ToolStripManual.Text = "ToolStrip1"
            Me.ToolStripManual.Visible = False
            '
            'informationPanel
            '
            Me.informationPanel.Controls.Add(Me.TableFieldsProgressBar)
            Me.informationPanel.Controls.Add(Me.DataFieldsProgressBar)
            Me.informationPanel.Controls.Add(Me.Label4)
            Me.informationPanel.Controls.Add(Me.Label6)
            Me.informationPanel.Controls.Add(Me.Label2)
            Me.informationPanel.Controls.Add(Me.Label1)
            Me.informationPanel.Controls.Add(Me.lblMessage)
            Me.informationPanel.Dock = System.Windows.Forms.DockStyle.Fill
            Me.informationPanel.Location = New System.Drawing.Point(0, 0)
            Me.informationPanel.Name = "informationPanel"
            Me.informationPanel.Size = New System.Drawing.Size(796, 511)
            Me.informationPanel.TabIndex = 6
            '
            'TableFieldsProgressBar
            '
            Me.TableFieldsProgressBar.Location = New System.Drawing.Point(156, 112)
            Me.TableFieldsProgressBar.Name = "TableFieldsProgressBar"
            Me.TableFieldsProgressBar.Size = New System.Drawing.Size(256, 23)
            Me.TableFieldsProgressBar.TabIndex = 10
            '
            'DataFieldsProgressBar
            '
            Me.DataFieldsProgressBar.Location = New System.Drawing.Point(156, 72)
            Me.DataFieldsProgressBar.Name = "DataFieldsProgressBar"
            Me.DataFieldsProgressBar.Size = New System.Drawing.Size(256, 23)
            Me.DataFieldsProgressBar.TabIndex = 9
            '
            'Label4
            '
            Me.Label4.AutoSize = True
            Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label4.Location = New System.Drawing.Point(193, 115)
            Me.Label4.Name = "Label4"
            Me.Label4.Size = New System.Drawing.Size(0, 20)
            Me.Label4.TabIndex = 7
            '
            'Label6
            '
            Me.Label6.AutoSize = True
            Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label6.Location = New System.Drawing.Point(31, 115)
            Me.Label6.Name = "Label6"
            Me.Label6.Size = New System.Drawing.Size(94, 20)
            Me.Label6.TabIndex = 5
            Me.Label6.Text = "Table Fields"
            '
            'Label2
            '
            Me.Label2.AutoSize = True
            Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label2.Location = New System.Drawing.Point(193, 75)
            Me.Label2.Name = "Label2"
            Me.Label2.Size = New System.Drawing.Size(0, 20)
            Me.Label2.TabIndex = 3
            '
            'Label1
            '
            Me.Label1.AutoSize = True
            Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.Label1.Location = New System.Drawing.Point(31, 75)
            Me.Label1.Name = "Label1"
            Me.Label1.Size = New System.Drawing.Size(90, 20)
            Me.Label1.TabIndex = 1
            Me.Label1.Text = "Data Fields"
            '
            'lblMessage
            '
            Me.lblMessage.AutoSize = True
            Me.lblMessage.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.lblMessage.Location = New System.Drawing.Point(31, 33)
            Me.lblMessage.Name = "lblMessage"
            Me.lblMessage.Size = New System.Drawing.Size(74, 20)
            Me.lblMessage.TabIndex = 0
            Me.lblMessage.Text = "message"
            '
            'txControl
            '
            Me.txControl.ButtonBar = Me.txButtonBar
            Me.txControl.ContextMenuStrip = Me.ContextMenu_Text
            Me.txControl.Dock = System.Windows.Forms.DockStyle.Fill
            Me.txControl.Font = New System.Drawing.Font("Arial", 10.0!)
            Me.txControl.Location = New System.Drawing.Point(25, 53)
            Me.txControl.Name = "txControl"
            Me.txControl.PageMargins.Bottom = 79.03R
            Me.txControl.PageMargins.Left = 79.03R
            Me.txControl.PageMargins.Right = 79.03R
            Me.txControl.PageMargins.Top = 79.03R
            Me.txControl.RulerBar = Me.txTopRulerBar
            Me.txControl.Size = New System.Drawing.Size(771, 436)
            Me.txControl.StatusBar = Me.txStatusBar
            Me.txControl.TabIndex = 0
            Me.txControl.VerticalRulerBar = Me.txSideRulerBar
            '
            'txTempControl
            '
            Me.txTempControl.AllowDrop = True
            Me.txTempControl.Font = New System.Drawing.Font("Arial", 10.0!)
            Me.txTempControl.Location = New System.Drawing.Point(31, 59)
            Me.txTempControl.Name = "txTempControl"
            Me.txTempControl.PageMargins.Bottom = 79.03R
            Me.txTempControl.PageMargins.Left = 79.03R
            Me.txTempControl.PageMargins.Right = 79.03R
            Me.txTempControl.PageMargins.Top = 79.03R
            Me.txTempControl.Size = New System.Drawing.Size(362, 182)
            Me.txTempControl.TabIndex = 5
            '
            'ucBaseEditor
            '
            Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
            Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
            Me.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
            Me.Controls.Add(Me.txControlPanel)
            Me.Controls.Add(Me.informationPanel)
            Me.Name = "ucBaseEditor"
            Me.Size = New System.Drawing.Size(796, 511)
            Me.ContextMenu_Images.ResumeLayout(False)
            Me.ContextMenu_Text.ResumeLayout(False)
            Me.ContextMenu_TextFrames.ResumeLayout(False)
            Me.txControlPanel.ResumeLayout(False)
            Me.txControlPanel.PerformLayout()
            Me.informationPanel.ResumeLayout(False)
            Me.informationPanel.PerformLayout()
            Me.ResumeLayout(False)

        End Sub
        Friend WithEvents txStatusBar As TXTextControl.StatusBar
        Friend WithEvents txTopRulerBar As TXTextControl.RulerBar
        Friend WithEvents txSideRulerBar As TXTextControl.RulerBar
        Friend WithEvents ContextMenu_Images As System.Windows.Forms.ContextMenuStrip
        Friend WithEvents ContextMenu_Images_Cut As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Images_Copy As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Images_Paste As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ToolStripMenuItem1 As System.Windows.Forms.ToolStripSeparator
        Friend WithEvents ContextMenu_Images_FormatImage As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text As System.Windows.Forms.ContextMenuStrip
        Friend WithEvents ContextMenu_Text_Cut As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text_Copy As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text_Paste As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text_Character As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text_Paragraph As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text_BulletsAndNumbering As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ToolStripMenuItem2 As System.Windows.Forms.ToolStripSeparator
        Friend WithEvents ContextMenu_Text_InsertTable As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_Text_TableProperties As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_TextFrames As System.Windows.Forms.ContextMenuStrip
        Friend WithEvents ContextMenu_TextFrames_Cut As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_TextFrames_Copy As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_TextFrames_Paste As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ContextMenu_TextFrames_FormatTextFrame As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents txControl As RWebReporting.CustomTextControl
        Friend WithEvents txControlPanel As System.Windows.Forms.Panel
        Friend WithEvents informationPanel As System.Windows.Forms.Panel
        Friend WithEvents txToolTip As System.Windows.Forms.ToolTip
        Friend WithEvents lblMessage As System.Windows.Forms.Label
        Friend WithEvents txTempControl As RWebReporting.CustomTextControl
        Friend WithEvents ToolStripMenuItem3 As System.Windows.Forms.ToolStripSeparator
        Friend WithEvents Context_Menu_Text_DeleteField As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents Label4 As System.Windows.Forms.Label
        Friend WithEvents Label6 As System.Windows.Forms.Label
        Friend WithEvents Label2 As System.Windows.Forms.Label
        Friend WithEvents Label1 As System.Windows.Forms.Label
        Friend WithEvents TableFieldsProgressBar As System.Windows.Forms.ProgressBar
        Friend WithEvents DataFieldsProgressBar As System.Windows.Forms.ProgressBar
        Friend WithEvents txButtonBar As TXTextControl.ButtonBar
        Friend WithEvents ToolStripManual As System.Windows.Forms.ToolStrip

        'Public Sub New()
        '    InitializeComponent()
        '    Me.txControl.RulerBar = txTopRulerBar
        '    Me.txControl.ButtonBar = txButtonBar
        '    Me.txControl.StatusBar = txStatusBar
        '    Me.txControl.VerticalRulerBar = txSideRulerBar
        'End Sub

        'Private Sub txControl_PageChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles txControl.PageChanged

        '    Dim table As TXTextControl.Table = Me.txControl.Tables.GetItem(10)
        '    Dim page As Integer
        '    If txControl.Pages <> TextUtility.ucBaseEditor.page Then
        '        page = TextUtility.ucBaseEditor.page
        '        Me.txControl.Selection.Start = table.Cells.GetItem(TextUtility.ucBaseEditor.count, 1).Start - 1
        '        Me.txControl.Tables.GetItem().Rows.Add(TXTextControl.TableAddPosition.After, 1)
        '        table.Cells.GetItem(TextUtility.ucBaseEditor.count + 1, 1).Text = "Page header " & page
        '    End If

        '    'txControl.Text = "Hello Keren"
        '    'txControl.Selection.Text = txControl.Pages.ToString()


        '    'MessageBox.Show("Hal: " + e)
        'End Sub
    End Class
End Namespace