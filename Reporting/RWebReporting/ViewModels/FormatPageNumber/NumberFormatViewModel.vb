Namespace ViewModels.FormatPageNumber
    Public Class NumberFormatViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal txTextControlNumberFormat As TXTextControl.NumberFormat, ByVal caption As String, Optional ByVal isSelected As Boolean = False)
            Me.TxTextControlNumberFormat = txTextControlNumberFormat
            Me.Caption = caption
            Me.IsSelected = isSelected
        End Sub
        Public Property TxTextControlNumberFormat As TXTextControl.NumberFormat
        Public Property Caption As String
        Private _IsSelected As Boolean
        Public Property IsSelected As Boolean
            Get
                Return _IsSelected
            End Get
            Set(ByVal value As Boolean)
                If value <> _IsSelected Then
                    _IsSelected = value
                    Me.NotifyPropertyChanged("IsSelected")
                End If
            End Set
        End Property
    End Class
End Namespace