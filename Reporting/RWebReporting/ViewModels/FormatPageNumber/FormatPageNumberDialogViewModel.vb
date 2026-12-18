Imports System.ComponentModel

Namespace ViewModels.FormatPageNumber
    Public Class FormatPageNumberDialogViewModel
        Inherits OkCancelDialogViewModelBase

        Private _DocumentState As State.DocumentState

        Public Sub New(ByVal documentState As State.DocumentState, ByVal currentSectionNumber As Integer)
            _DocumentState = documentState
            _Sections = New SectionListViewModel(_DocumentState.Sections)
            Me.Sections.CurrentSection = Aggregate section In Me.Sections.Sections
                                         Where section.Number = currentSectionNumber
                                         Into SingleOrDefault()
        End Sub

        Private WithEvents _Sections As SectionListViewModel
        Public ReadOnly Property Sections As SectionListViewModel
            Get
                Return _Sections
            End Get
        End Property

        Private WithEvents _NumberFormat As NumberFormatListViewModel
        Public Property NumberFormat As NumberFormatListViewModel
            Get
                Return _NumberFormat
            End Get
            Set(ByVal value As NumberFormatListViewModel)
                If value IsNot _NumberFormat Then
                    _NumberFormat = value
                    Me.NotifyPropertyChanged("NumberFormat")
                End If
            End Set
        End Property

        Private WithEvents _PageNumberType As PageNumberTypeUserControlViewModel
        Public Property PageNumberType As PageNumberTypeUserControlViewModel
            Get
                Return _PageNumberType
            End Get
            Set(ByVal value As PageNumberTypeUserControlViewModel)
                If value IsNot _PageNumberType Then
                    _PageNumberType = value
                    Me.NotifyPropertyChanged("PageNumberType")
                End If
            End Set
        End Property

        Private Sub _Sections_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles _Sections.PropertyChanged
            Select Case e.PropertyName
                Case "CurrentSection"
                    Dim currentSection = Me.Sections.CurrentSection
                    If currentSection IsNot Nothing Then
                        Me.NumberFormat = New NumberFormatListViewModel(currentSection.NumberFormat)
                        Me.PageNumberType = New PageNumberTypeUserControlViewModel(currentSection.StartPageNumber)
                    Else
                        Me.NumberFormat = Nothing
                        Me.PageNumberType = Nothing
                    End If
            End Select
        End Sub

        Private Sub _NumberFormat_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles _NumberFormat.PropertyChanged
            Select Case e.PropertyName
                Case "SelectedNumberFormat"
                    Dim currentSection = Me.Sections.CurrentSection
                    If currentSection IsNot Nothing Then
                        currentSection.NumberFormat = Me.NumberFormat.SelectedNumberFormat
                    End If
            End Select
        End Sub

        Private Sub _PageNumberType_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles _PageNumberType.PropertyChanged
            Select Case e.PropertyName
                Case "StartNumber"
                    Dim currentSection = Me.Sections.CurrentSection
                    If currentSection IsNot Nothing Then
                        currentSection.StartPageNumber = Me.PageNumberType.StartNumber
                    End If
            End Select
        End Sub
    End Class
End Namespace