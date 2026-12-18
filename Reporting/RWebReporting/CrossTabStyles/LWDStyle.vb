Imports RWebReporting.TextUtility

Namespace CrossTabStyles
    Public Class LWDStyle
        Public Sub SetTableCellStyle(ByVal table As TXTextControl.Table, Optional ByVal defaultdesign As Boolean = False)
            If defaultdesign Then
                RowStyle(table)
            End If
        End Sub

        Public Sub SetTableCellStyle(ByVal table As TXTextControl.Table, ByVal txControl As RWebReporting.CustomTextControl, ByVal fieldname As String, ByVal rowIndex As Integer, ByVal colIndex As Integer, Optional ByVal defaultdesign As Boolean = False)
            If defaultdesign Then
                TextFieldStyle(table, txControl, fieldname, rowIndex, colIndex)
            End If
        End Sub

        Private Sub RowStyle(ByVal table As TXTextControl.Table)
            Dim objWirelineLoggingDetail As New WirelineLoggingDetailStyle

            For Each row As TXTextControl.TableRow In table.Rows
                If row.Row = 1 Then
                    row.CellFormat.BackColor = System.Drawing.Color.LightGray
                    row.CellFormat.VerticalAlignment = TXTextControl.VerticalAlignment.Center

                    objWirelineLoggingDetail.lineBorder(row)
                ElseIf row.Row = 2 Then
                    row.CellFormat.BackColor = System.Drawing.Color.White
                    row.CellFormat.VerticalAlignment = TXTextControl.VerticalAlignment.Center

                    objWirelineLoggingDetail.lineBorder(row)
                End If
            Next
        End Sub

        Private Sub TextFieldStyle(ByVal table As TXTextControl.Table, ByVal txControl As RWebReporting.CustomTextControl, ByVal fieldname As String, ByVal rowIndex As Integer, ByVal colIndex As Integer)
            'txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
            'txControl.Selection.Length = Len(fieldname)
            'txControl.Clear()
            'txControl.Selection.Text = ""

            If rowIndex = 3 And colIndex = 1 Then
                txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                txControl.Selection.Length = 11
            Else
                txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                txControl.Selection.Length = Len(fieldname)
                txControl.Clear()
                txControl.Selection.Text = ""
            End If

            txControl.Selection.FontName = "Arial"
            txControl.Selection.FontSize = 180


            'If (colIndex = 1) Then
            '    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
            'End If

            If rowIndex = 1 Then
                

                If (colIndex > 1) Then
                    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Center
                    txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                    txControl.Selection.Length = 0
                    txControl.Selection.Text = fieldname

                    txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                    txControl.Selection.Length = Len(fieldname)
                    txControl.Selection.FontName = "Arial"
                    txControl.Selection.FontSize = 180
                    txControl.Selection.Bold = True
                Else
                    If Not fieldname.Trim = "Class" Then
                        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
                        txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                        txControl.Selection.Length = 0
                        txControl.Selection.Text = fieldname

                        txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                        txControl.Selection.Length = Len(fieldname)
                        txControl.Selection.FontName = "Arial"
                        txControl.Selection.FontSize = 180
                        txControl.Selection.Bold = True
                    Else
                        

                        txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
                        txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                        txControl.Selection.Length = 0
                        txControl.Selection.Text = "Event"

                        txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                        txControl.Selection.Length = 5
                        txControl.Selection.FontName = "Arial"
                        txControl.Selection.FontSize = 180
                        txControl.Selection.Bold = True
                    End If
                End If

                txControl.Selection.Length = 0

            ElseIf rowIndex = 2 Then
                If (colIndex > 1) Then
                    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Right
                    txControl.Selection.Bold = False
                Else
                    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
                    txControl.Selection.Bold = False
                End If

                txControl.Selection.Length = 0
            End If

        End Sub
    End Class
End Namespace
