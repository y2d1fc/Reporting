Imports TXTextControl

Public Class CustomTextControl
    Inherits TXTextControl.TextControl

    Protected Overrides Function ProcessCmdKey(ByRef msg As System.Windows.Forms.Message, ByVal keyData As System.Windows.Forms.Keys) As Boolean
        Dim eventHandled As Boolean = False

        Select Case keyData
            Case Forms.Keys.Control Or Forms.Keys.B
                Me.Selection.Bold = Not Me.Selection.Bold
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.I
                Me.Selection.Italic = Not Me.Selection.Italic
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.U
                If Me.Selection.Underline = TXTextControl.FontUnderlineStyle.Single Then
                    Me.Selection.Underline = TXTextControl.FontUnderlineStyle.None
                Else
                    Me.Selection.Underline = TXTextControl.FontUnderlineStyle.Single
                End If
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.Z
                Me.Undo()
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.L
                Me.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.R
                Me.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Right
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.E
                Me.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Center
                eventHandled = True

            Case Forms.Keys.Control Or Forms.Keys.Tab
                Me.Selection.Text = Chr(9)
                ' Me.Selection.ParagraphFormat.TabTypes = New TabType() {TXTextControl.TabType.RightTab, TXTextControl.TabType.RightTab, TXTextControl.TabType.RightTab, TXTextControl.TabType.RightTab}
                'Dim left As TXTextControl.TabType = TXTextControl.TabType.RightTab
                'Dim center As TXTextControl.TabType = TXTextControl.TabType.CenterTab
                'Me.Selection.ParagraphFormat.TabPositions = New Integer() {1000, 2000, 3000, 4000, 5000, 6000, 0, 0, 0, 0, 0, 0, 0, 0}
                'Me.Selection.ParagraphFormat.TabTypes = New TXTextControl.TabType() {left, left, left, left, left, left, left, left, left, left, left, left, left, left}

                eventHandled = True

                '//ARS-20111111-a
                'for testing only
            Case Forms.Keys.Control Or Forms.Keys.Shift Or Forms.Keys.F12
                Dim tbl As TXTextControl.Table = Me.Tables.GetItem()
                If tbl Is Nothing Then
                    MessageBox.Show("No table found", "Debug")
                    eventHandled = True
                    Exit Select
                End If

                Dim strMsg As String = "Currently in Table with ID = " + tbl.ID.ToString() & vbNewLine + "and OuterTable ID = "
                If tbl.OuterTable Is Nothing Then
                    strMsg += "none"
                Else
                    strMsg += tbl.OuterTable.ID.ToString()
                End If
                MessageBox.Show(strMsg, "Debug")
                eventHandled = True

        End Select

        If Not eventHandled Then
            eventHandled = MyBase.ProcessCmdKey(msg, keyData)
        End If

        Return eventHandled
    End Function

    'Protected Overrides Sub OnTextFieldLeft(ByVal e As TXTextControl.TextFieldEventArgs)
    '    MyBase.OnTextFieldLeft(e)
    'End Sub

    'Protected Overrides Sub OnTextFieldEntered(ByVal e As TXTextControl.TextFieldEventArgs)
    '    MyBase.OnTextFieldEntered(e)
    'End Sub

    'Protected Overrides Sub OnCursorChanged(ByVal e As System.EventArgs)
    '    MyBase.OnCursorChanged(e)
    'End Sub

End Class
