Public Class DGRSelectionWindow

    Public Sub New()

        ' This call is required by the designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

    End Sub

    Private Sub cmdOk_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        If dgrListBox.SelectedItem IsNot Nothing Then
            Me.DialogResult = True
            Me.Close()
        Else
            MessageBox.Show("Please select a report date.", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
        End If


    End Sub

    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.Windows.RoutedEventArgs)
        Me.DialogResult = False
        Close()
    End Sub
End Class
