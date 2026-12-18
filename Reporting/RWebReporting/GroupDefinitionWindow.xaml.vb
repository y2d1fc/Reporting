Option Strict Off

Imports RWebReporting.TextUtility

Public Class GroupDefinitionWindow


    Private Sub cmdOK_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)

        If cboSortBy.SelectedItem IsNot Nothing AndAlso Not Me.txtSortDefinition.Text.Contains(CType(cboSortBy.SelectedItem, FieldDefinition).ColumnName) Then
            Select Case MessageBox.Show("A sort column has been selected, but not added to the sort definition. Do you wish to add it?", My.Application.Info.Title, System.Windows.MessageBoxButton.YesNoCancel, MessageBoxImage.Question)
                Case MessageBoxResult.Yes
                    Me.AddSortDefinition(CType(cboSortBy.SelectedItem, FieldDefinition).ColumnName, rbAscSort.IsChecked)
                Case MessageBoxResult.Cancel
                    Exit Sub
            End Select
        End If
        Me.DialogResult = True
        Me.Close()
    End Sub

    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.DialogResult = False
        Me.Close()
    End Sub

    Private Sub cmdSortAdd_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        If cboSortBy.SelectedItem IsNot Nothing Then
            Me.AddSortDefinition(CType(cboSortBy.SelectedItem, FieldDefinition).ColumnName, rbAscSort.IsChecked)
        Else
            MessageBox.Show("Please select a sort column.", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        End If
    End Sub

    Private Sub cmdSortClear_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.txtSortDefinition.Text = String.Empty
    End Sub

    Private Sub AddSortDefinition(ByVal columnName As String, ByVal ascending As Boolean)
        If Not String.IsNullOrEmpty(Me.txtSortDefinition.Text) Then Me.txtSortDefinition.Text &= ","
        Me.txtSortDefinition.Text &= String.Format("[{0}] {1}", columnName, If(ascending, "ASC", "DESC"))
    End Sub
End Class
