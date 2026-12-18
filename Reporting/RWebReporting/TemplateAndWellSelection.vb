Imports RWebReporting.ViewModels.TemplateSelection
Imports System.Collections.ObjectModel

Public Class TemplateAndWellSelection
    Public Sub New(ByVal source As SelectTemplateAndWellDialogViewModel)
        If source.SelectWell.SelectDgrDate.DgrDateSelectionRequired Then
            Me.DgrParameter = source.SelectWell.SelectDgrDate.SelectedDgrParameter
            ''YFC 20120718
            source.SelectWell.SelectWell.SelectedWell.WellDefinition.DGRDate = source.SelectWell.SelectDgrDate.SelectedDgrParameter.ParameterDescription

            source.SelectWell.SelectWell.SelectedWell.WellDefinition.DGRDateKey = source.SelectWell.SelectDgrDate.SelectedDgrParameter.ParameterKey 'YFC 20130107

            Me.DgrHide = source.SelectDgrHide
        End If

        Dim fileInfo As FileInfoViewModel = CType(source.SelectTemplate.TemplateList.FileCollection1.CurrentItem, FileInfoViewModel)
        'Me.CategoryTemplate = fileInfo.Type
        source.SelectWell.SelectWell.SelectedWell.WellDefinition.CategoryTemplate = fileInfo.Type

        Me.TemplateFilename = source.SelectTemplate.TemplateList.SelectedFileInfo.FullName

        Me.WellDefinition = source.SelectWell.SelectWell.SelectedWell.WellDefinition

        Me.WellDefinitionMulti = New ObservableCollection(Of RWebObjects.WellDefinition)
        For intI As Integer = 0 To source.SelectWell.SelectWell.SelectedWellMulti.Count - 1
            Me.WellDefinitionMulti.Add(source.SelectWell.SelectWell.SelectedWellMulti(intI).WellDefinition)
        Next


    End Sub

    Public Property DgrParameter As RWebObjects.DatasetParameter
    Public Property TemplateFilename As String
    Public Property WellDefinition As RWebObjects.WellDefinition
    Public Property WellDefinitionMulti As New ObservableCollection(Of RWebObjects.WellDefinition)
    
    'Public Property DgrHideFS As Boolean
    'Public Property DgrHideMS As Boolean
    'Public Property DgrHideCS As Boolean
    'Public Property DgrHideS As Boolean

    'Public Property DgrHideWS As Boolean
    'Public Property DgrHideFTS As Boolean
    'Public Property DgrHideFPS As Boolean
    'Public Property DgrHideGS As Boolean

    'Public Property DgrHideRS As Boolean
    'Public Property DgrHideSS As Boolean
    'Public Property DgrHideLS As Boolean
    'Public Property DgrHideMWDS As Boolean



    Public Property DgrHide As RWebObjects.DGRHideProperty
End Class
