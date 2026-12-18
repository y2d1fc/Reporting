Imports RWebReporting.TextUtility


Namespace CrossTabStyles
    Public Class WirelineLoggingDetailStyle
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

        Private Sub ColoumnStyle(ByVal table As TXTextControl.Table)
            For Each coloum As TXTextControl.TableColumn In table.Columns
                If coloum.Column = 1 Then
                    coloum.CellFormat.BackColor = System.Drawing.Color.Blue

                End If
            Next
        End Sub

        Public Sub lineBorder(ByVal row As TXTextControl.TableRow)
            row.CellFormat.BottomBorderWidth = 1
            row.CellFormat.LeftBorderWidth = 1
            row.CellFormat.TopBorderWidth = 1
            row.CellFormat.RightBorderWidth = 1
        End Sub

        Private Sub RowStyle(ByVal table As TXTextControl.Table)
            For Each row As TXTextControl.TableRow In table.Rows
                If row.Row = 1 Then
                    row.CellFormat.BackColor = System.Drawing.Color.LightGray 'System.Drawing.Color.Gray
                    row.CellFormat.VerticalAlignment = TXTextControl.VerticalAlignment.Center

                    lineBorder(row)
                    
                ElseIf row.Row = 2 Then
                    row.CellFormat.BackColor = System.Drawing.Color.White
                    row.CellFormat.VerticalAlignment = TXTextControl.VerticalAlignment.Center

                    lineBorder(row)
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

            'If (colIndex = 1 Or colIndex = 2) Then
            '    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
            'Else
            '    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Right
            'End If

            If rowIndex = 1 Then
                If (colIndex = 1 Or colIndex = 2) Then
                    If Not fieldname.Trim = "Class" And Not fieldname.Trim = "SubClass" Then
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
                        If fieldname.Trim = "Class" Then
                            txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
                            txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                            txControl.Selection.Length = 0
                            txControl.Selection.Text = "Type"

                            txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                            txControl.Selection.Length = 4
                            txControl.Selection.FontName = "Arial"
                            txControl.Selection.FontSize = 180
                            txControl.Selection.Bold = True

                        ElseIf fieldname.Trim = "SubClass" Then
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


                Else
                    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Right
                    txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                    txControl.Selection.Length = 0
                    txControl.Selection.Text = fieldname

                    txControl.Selection.Start = table.Cells.GetItem(rowIndex, colIndex).Start - 1
                    txControl.Selection.Length = Len(fieldname)
                    txControl.Selection.FontName = "Arial"
                    txControl.Selection.FontSize = 180
                    txControl.Selection.Bold = True
                End If

                txControl.Selection.Length = 0
            ElseIf rowIndex = 2 Then
                If (colIndex = 1 Or colIndex = 2) Then
                    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Left
                    txControl.Selection.Bold = False
                Else
                    txControl.Selection.ParagraphFormat.Alignment = TXTextControl.HorizontalAlignment.Right
                    txControl.Selection.Bold = False
                End If

                txControl.Selection.Length = 0
            End If

        End Sub

        Private Sub CellStyle(ByVal table As TXTextControl.Table)
            For Each cell As TXTextControl.TableCell In table.Cells
                If cell.Row = 1 And cell.Column = 1 Then
                    cell.CellFormat.BackColor = System.Drawing.Color.LightGray
                End If
            Next
        End Sub

    End Class
End Namespace
