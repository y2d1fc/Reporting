Imports System.Collections.ObjectModel

Namespace ViewModels.TemplateSelection
    Public Class SelectTemplateDialogViewModel
        Inherits ViewModels.OkCancelDialogViewModelBase

        'Public Sub New(ByVal folder As String)
        '    Me.TemplateList = New TemplateListViewModel(folder)
        'End Sub

        Public Sub New(ByVal isDGR As Boolean)
            Me.TemplateList = New TemplateListViewModel(isDGR)
        End Sub


        ''Add YFC 20231005============
        'Public Sub New()
        '    Me.TemplateList = New TemplateListViewModel()
        'End Sub
        ''Add YFC 20231005============

        'YFC 20150211
        'Public Sub New(ByVal isDGR As Boolean, ByVal groupTemplateList As ObservableCollection(Of GroupTemplate))
        '    Me.TemplateList = New TemplateListViewModel(isDGR, groupTemplateList)
        'End Sub

        Public Property TemplateList As TemplateListViewModel

        Public Overrides Function Validate() As Boolean
            Return Me.TemplateList.Validate()
        End Function


        ''YFC 20150207 -- Update TreeView Saat Load View
        'Public Sub GroupTemplateSelected(ByVal pathTemplate As String)
        '    Me.TemplateList.GroupTemplateSelected(pathTemplate)
        'End Sub
    End Class
End Namespace