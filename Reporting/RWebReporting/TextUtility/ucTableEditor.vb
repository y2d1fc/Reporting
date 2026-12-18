Option Strict Off

Imports RWebObjects
Imports TXTextControl.DocumentServer.Fields
Imports TXTextControl



Namespace TextUtility
    Public Class ucTableEditor



        Public Sub New()

            ' This call is required by the Windows Form Designer.
            InitializeComponent()

            ' Add any initialization after the InitializeComponent() call.
            textControl1.CreateControl()

            ResetTable()
        End Sub

        Public Function GetTable() As TXTextControl.Table
            If textControl1.Tables.Count > 0 Then
                Return textControl1.Tables(0)
            End If
            Return Nothing
        End Function

#Region " Table Menu "

        Public Sub ResetTable()
            textControl1.Tables.Add(2, 4)
        End Sub

        Private Sub mnuTable_Insert_Popup(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Insert.DropDownOpening

            Dim TableAtInputPosition As TXTextControl.Table = textControl1.Tables.GetItem
            If TableAtInputPosition Is Nothing Then
                mnuTable_Insert_ColumnToTheLeft.Enabled = False
                mnuTable_Insert_ColumnToTheRight.Enabled = False
                mnuTable_Insert_RowAbove.Enabled = False
                mnuTable_Insert_RowBelow.Enabled = False
            Else
                mnuTable_Insert_ColumnToTheLeft.Enabled = TableAtInputPosition.Columns.CanAdd
                mnuTable_Insert_ColumnToTheRight.Enabled = TableAtInputPosition.Columns.CanAdd
                mnuTable_Insert_RowAbove.Enabled = TableAtInputPosition.Rows.CanAdd
                mnuTable_Insert_RowBelow.Enabled = TableAtInputPosition.Rows.CanAdd
            End If
        End Sub

        

        Private Sub mnuTable_Insert_ColumnToTheLeft_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Insert_ColumnToTheLeft.Click
            textControl1.Tables.GetItem.Columns.Add(TXTextControl.TableAddPosition.Before)
        End Sub

        Private Sub mnuTable_Insert_ColumnToTheRight_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Insert_ColumnToTheRight.Click
            textControl1.Tables.GetItem.Columns.Add(TXTextControl.TableAddPosition.After)
        End Sub

        Private Sub mnuTable_Insert_RowAbove_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Insert_RowAbove.Click
            textControl1.Tables.GetItem.Rows.Add(TXTextControl.TableAddPosition.Before, 1)
        End Sub

        Private Sub mnuTable_Insert_RowBelow_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Insert_RowBelow.Click
            textControl1.Tables.GetItem.Rows.Add(TXTextControl.TableAddPosition.After, 1)
        End Sub

        Private Sub mnuTable_Delete_Popup(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Delete.DropDownOpening
            Dim TableAtInputPosition As TXTextControl.Table = textControl1.Tables.GetItem
            If TableAtInputPosition Is Nothing Then
                mnuTable_Delete_Column.Enabled = False
                mnuTable_Delete_Row.Enabled = False
            Else

                mnuTable_Delete_Column.Enabled = TableAtInputPosition.Columns.CanRemove
                mnuTable_Delete_Row.Enabled = TableAtInputPosition.Rows.CanRemove
            End If
        End Sub


        Private Sub mnuTable_Delete_Column_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Delete_Column.Click
            textControl1.Tables.GetItem.Columns.Remove()
        End Sub

        Private Sub mnuTable_Delete_Rows_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Delete_Row.Click
            textControl1.Tables.GetItem.Rows.Remove()
        End Sub



        Private Sub mnuTable_Select_Popup(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Select.DropDownOpening
            Dim TableAtInputPosition As TXTextControl.Table = Nothing
            Dim RowAtInputPosition As TXTextControl.TableRow = Nothing
            Dim CellAtInputPosition As TXTextControl.TableCell = Nothing
            TableAtInputPosition = textControl1.Tables.GetItem
            If Not (TableAtInputPosition Is Nothing) Then
                RowAtInputPosition = TableAtInputPosition.Rows.GetItem
                CellAtInputPosition = TableAtInputPosition.Cells.GetItem
            End If

            mnuTable_Select_Row.Enabled = (Not (RowAtInputPosition Is Nothing))
            mnuTable_Select_Cell.Enabled = (Not (CellAtInputPosition Is Nothing))
        End Sub

   

        Private Sub mnuTable_Select_Row_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Select_Row.Click
            textControl1.Tables.GetItem.Rows.GetItem.Select()
        End Sub

        Private Sub mnuTable_Select_Cell_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Select_Cell.Click
            textControl1.Tables.GetItem.Cells.GetItem.Select()
        End Sub

        'Private Sub mnuTable_GridLines_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_GridLines.Click
        '    textControl1.Tables.GridLines = Not textControl1.Tables.GridLines
        'End Sub

        'Private Sub mnuTable_Properties_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles mnuTable_Properties.Click
        '    textControl1.TableFormatDialog()
        'End Sub
#End Region


      

        Private Sub textControl1_DragDrop(ByVal sender As System.Object, ByVal e As System.Windows.Forms.DragEventArgs) Handles textControl1.DragDrop

        End Sub

        Private Sub textControl1_DragEnter(ByVal sender As System.Object, ByVal e As System.Windows.Forms.DragEventArgs) Handles textControl1.DragEnter

        End Sub

        Private Sub textControl1_DragOver(ByVal sender As System.Object, ByVal e As System.Windows.Forms.DragEventArgs) Handles textControl1.DragOver
            e.Effect = DragDropEffects.Copy
        End Sub

        Private Sub textControl1_DragLeave(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles textControl1.DragLeave

        End Sub
    End Class
End Namespace