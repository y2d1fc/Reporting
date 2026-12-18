
Namespace State
    Public Class SectionState
        Public Sub New()
        End Sub

        Public Sub New(ByVal startPageNumber As Integer?, ByVal numberFormat As TXTextControl.NumberFormat)
            Me.StartPageNumber = startPageNumber
            Me.NumberFormat = numberFormat
        End Sub

        Public Property StartPageNumber As Integer?
        Public Property NumberFormat As TXTextControl.NumberFormat
    End Class
End Namespace
