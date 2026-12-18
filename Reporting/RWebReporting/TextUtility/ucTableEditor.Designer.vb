Namespace TextUtility
    <Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
    Partial Class ucTableEditor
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
            Me.MenuStrip1 = New System.Windows.Forms.MenuStrip
            Me.mnuTable_Insert = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Insert_ColumnToTheLeft = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Insert_ColumnToTheRight = New System.Windows.Forms.ToolStripMenuItem
            Me.ToolStripMenuItem1 = New System.Windows.Forms.ToolStripSeparator
            Me.mnuTable_Insert_RowAbove = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Insert_RowBelow = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Delete = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Delete_Column = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Delete_Row = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Select = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Select_Row = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Select_Cell = New System.Windows.Forms.ToolStripMenuItem
            Me.mnuTable_Reset = New System.Windows.Forms.ToolStripMenuItem
            Me.textControl1 = New TXTextControl.TextControl
            Me.MenuStrip1.SuspendLayout()
            Me.SuspendLayout()
            '
            'MenuStrip1
            '
            Me.MenuStrip1.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.mnuTable_Insert, Me.mnuTable_Delete, Me.mnuTable_Select, Me.mnuTable_Reset})
            Me.MenuStrip1.Location = New System.Drawing.Point(0, 0)
            Me.MenuStrip1.Name = "MenuStrip1"
            Me.MenuStrip1.Size = New System.Drawing.Size(662, 24)
            Me.MenuStrip1.TabIndex = 0
            Me.MenuStrip1.Text = "MenuStrip1"
            '
            'mnuTable_Insert
            '
            Me.mnuTable_Insert.DropDownItems.AddRange(New System.Windows.Forms.ToolStripItem() {Me.mnuTable_Insert_ColumnToTheLeft, Me.mnuTable_Insert_ColumnToTheRight, Me.ToolStripMenuItem1, Me.mnuTable_Insert_RowAbove, Me.mnuTable_Insert_RowBelow})
            Me.mnuTable_Insert.Name = "mnuTable_Insert"
            Me.mnuTable_Insert.Size = New System.Drawing.Size(48, 20)
            Me.mnuTable_Insert.Text = "Insert"
            '
            'mnuTable_Insert_ColumnToTheLeft
            '
            Me.mnuTable_Insert_ColumnToTheLeft.Name = "mnuTable_Insert_ColumnToTheLeft"
            Me.mnuTable_Insert_ColumnToTheLeft.Size = New System.Drawing.Size(182, 22)
            Me.mnuTable_Insert_ColumnToTheLeft.Text = "Column to the &Left"
            '
            'mnuTable_Insert_ColumnToTheRight
            '
            Me.mnuTable_Insert_ColumnToTheRight.Name = "mnuTable_Insert_ColumnToTheRight"
            Me.mnuTable_Insert_ColumnToTheRight.Size = New System.Drawing.Size(182, 22)
            Me.mnuTable_Insert_ColumnToTheRight.Text = "Column to the &Right"
            '
            'ToolStripMenuItem1
            '
            Me.ToolStripMenuItem1.Name = "ToolStripMenuItem1"
            Me.ToolStripMenuItem1.Size = New System.Drawing.Size(179, 6)
            '
            'mnuTable_Insert_RowAbove
            '
            Me.mnuTable_Insert_RowAbove.Name = "mnuTable_Insert_RowAbove"
            Me.mnuTable_Insert_RowAbove.Size = New System.Drawing.Size(182, 22)
            Me.mnuTable_Insert_RowAbove.Text = "Row &Above"
            '
            'mnuTable_Insert_RowBelow
            '
            Me.mnuTable_Insert_RowBelow.Name = "mnuTable_Insert_RowBelow"
            Me.mnuTable_Insert_RowBelow.Size = New System.Drawing.Size(182, 22)
            Me.mnuTable_Insert_RowBelow.Text = "Row &Below"
            '
            'mnuTable_Delete
            '
            Me.mnuTable_Delete.DropDownItems.AddRange(New System.Windows.Forms.ToolStripItem() {Me.mnuTable_Delete_Column, Me.mnuTable_Delete_Row})
            Me.mnuTable_Delete.Name = "mnuTable_Delete"
            Me.mnuTable_Delete.Size = New System.Drawing.Size(52, 20)
            Me.mnuTable_Delete.Text = "Delete"
            '
            'mnuTable_Delete_Column
            '
            Me.mnuTable_Delete_Column.Name = "mnuTable_Delete_Column"
            Me.mnuTable_Delete_Column.Size = New System.Drawing.Size(117, 22)
            Me.mnuTable_Delete_Column.Text = "&Column"
            '
            'mnuTable_Delete_Row
            '
            Me.mnuTable_Delete_Row.Name = "mnuTable_Delete_Row"
            Me.mnuTable_Delete_Row.Size = New System.Drawing.Size(117, 22)
            Me.mnuTable_Delete_Row.Text = "&Row"
            '
            'mnuTable_Select
            '
            Me.mnuTable_Select.DropDownItems.AddRange(New System.Windows.Forms.ToolStripItem() {Me.mnuTable_Select_Row, Me.mnuTable_Select_Cell})
            Me.mnuTable_Select.Name = "mnuTable_Select"
            Me.mnuTable_Select.Size = New System.Drawing.Size(50, 20)
            Me.mnuTable_Select.Text = "Select"
            '
            'mnuTable_Select_Row
            '
            Me.mnuTable_Select_Row.Name = "mnuTable_Select_Row"
            Me.mnuTable_Select_Row.Size = New System.Drawing.Size(97, 22)
            Me.mnuTable_Select_Row.Text = "&Row"
            '
            'mnuTable_Select_Cell
            '
            Me.mnuTable_Select_Cell.Name = "mnuTable_Select_Cell"
            Me.mnuTable_Select_Cell.Size = New System.Drawing.Size(97, 22)
            Me.mnuTable_Select_Cell.Text = "&Cell"
            '
            'mnuTable_Reset
            '
            Me.mnuTable_Reset.Name = "mnuTable_Reset"
            Me.mnuTable_Reset.Size = New System.Drawing.Size(47, 20)
            Me.mnuTable_Reset.Text = "Reset"
            '
            'textControl1
            '
            Me.textControl1.AllowDrop = True
            Me.textControl1.BorderStyle = TXTextControl.BorderStyle.None
            Me.textControl1.Dock = System.Windows.Forms.DockStyle.Fill
            Me.textControl1.Font = New System.Drawing.Font("Arial", 10.0!)
            Me.textControl1.Location = New System.Drawing.Point(0, 24)
            Me.textControl1.Name = "textControl1"
            Me.textControl1.PageMargins.Bottom = 79
            Me.textControl1.PageMargins.Left = 79
            Me.textControl1.PageMargins.Right = 79
            Me.textControl1.PageMargins.Top = 79
            Me.textControl1.Size = New System.Drawing.Size(662, 520)
            Me.textControl1.TabIndex = 1
            '
            'ucTableEditor
            '
            Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
            Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
            Me.Controls.Add(Me.textControl1)
            Me.Controls.Add(Me.MenuStrip1)
            Me.Name = "ucTableEditor"
            Me.Size = New System.Drawing.Size(662, 544)
            Me.MenuStrip1.ResumeLayout(False)
            Me.MenuStrip1.PerformLayout()
            Me.ResumeLayout(False)
            Me.PerformLayout()

        End Sub
        Friend WithEvents MenuStrip1 As System.Windows.Forms.MenuStrip
        Friend WithEvents mnuTable_Insert As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Insert_ColumnToTheLeft As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Insert_ColumnToTheRight As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents ToolStripMenuItem1 As System.Windows.Forms.ToolStripSeparator
        Friend WithEvents mnuTable_Insert_RowAbove As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Insert_RowBelow As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Delete As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Delete_Column As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Delete_Row As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Select As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Select_Row As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Select_Cell As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents mnuTable_Reset As System.Windows.Forms.ToolStripMenuItem
        Friend WithEvents textControl1 As TXTextControl.TextControl

    End Class
End Namespace