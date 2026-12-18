Imports TXTextControl

Public Module Tables
    Public Sub MoveSelectionOutOfTable(ByVal txControl As TextControl, ByVal table As TXTextControl.Table, Optional ByVal moveUp As Boolean = False)
        Tables.PutSelectionInsideTable(txControl, table)
            Wrapper.MoveSelectionUntil(txControl, Function() Not Tables.SelectionIsInTable(txControl), moveUp)

        
    End Sub

    Public Sub MoveSelectionIntoNextTable(ByVal txControl As TextControl, ByVal table As TXTextControl.Table, Optional ByVal moveUp As Boolean = False)
            Tables.MoveSelectionOutOfTable(txControl, table, moveUp)
            Wrapper.MoveSelectionUntil(txControl, Function() Tables.SelectionIsInTable(txControl), moveUp, True)

        
    End Sub

    Public Sub PutSelectionInsideTable(ByVal txControl As TextControl, ByVal table As TXTextControl.Table)
            Dim lastCell = table.Cells.GetItem(table.Rows.Count, table.Columns.Count)
            txControl.Selection = New Selection(lastCell.Start + lastCell.Length - 1, 0)

    End Sub

    Public Function SelectionIsInTable(ByVal txControl As TextControl)
        Return txControl.Tables.GetItem() IsNot Nothing
    End Function

    'Public Sub RemoveTable(ByVal txControl As TextControl, ByVal table As TXTextControl.Table)
    '    For Each nestedTable In table.NestedTables.Cast(Of TXTextControl.Table)()
    '        Tables.RemoveTable(txControl, nestedTable)
    '    Next
    '    If Not txControl.Tables.Remove(table.ID) Then
    '        Throw New CouldNotRemoveTableException(String.Format("Could not remove table with ID {0}", table.ID), Nothing)
    '    End If
    'End Sub

    Public Sub RemoveTable(ByVal txControl As TextControl, ByVal table As TXTextControl.Table)
            For Each nestedTable In table.NestedTables.Cast(Of TXTextControl.Table)()
                Tables.RemoveTable(txControl, nestedTable)
            Next

            If Not txControl.Tables.Remove(table.ID) Then
                Throw New CouldNotRemoveTableException(String.Format("Could not remove table with ID {0}", table.ID), Nothing)
            Else
                txControl.Selection.Length = 1
                If txControl.Selection.Text = " " Then
                    txControl.Selection.Length = 0

                    Dim objLine As TXTextControl.Line
                    objLine = txControl.Lines.GetItem(txControl.Selection.Start)
                    txControl.Selection.Length = objLine.Length
                    txControl.Clear()
                End If
            End If
        

    End Sub

    Public Function GetTableByID(ByVal txControl As TextControl, ByVal tblID As Integer) As Table
            Dim targetTable As TXTextControl.Table = txControl.Tables.GetItem(tblID)
            If targetTable Is Nothing Then
                For Each s As Section In txControl.Sections
                    For Each hf As HeaderFooter In s.HeadersAndFooters
                        If Not hf.Tables Is Nothing Then
                            For Each tbl As Table In hf.Tables
                                If tbl.ID = tblID Then
                                    Return tbl
                                End If
                            Next
                        End If
                    Next
                Next
            Else
                Return targetTable
            End If
            Return Nothing
        

    End Function
End Module
