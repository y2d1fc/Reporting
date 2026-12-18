Namespace ViewModels.FormatPageNumber
    Public Class SectionViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal number As Integer, ByVal sectionState As State.SectionState)
            _Number = number
            Me.NumberFormat = sectionState.NumberFormat
            Me.StartPageNumber = sectionState.StartPageNumber
        End Sub

        Public ReadOnly Property DisplayName As String
            Get
                Return String.Format("Section {0}", Me.Number)
            End Get
        End Property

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

        Private ReadOnly _Number As Integer
        Public ReadOnly Property Number As Integer
            Get
                Return _Number
            End Get
        End Property

        Public Property NumberFormat As TXTextControl.NumberFormat
        Public Property StartPageNumber As Integer?
    End Class
End Namespace