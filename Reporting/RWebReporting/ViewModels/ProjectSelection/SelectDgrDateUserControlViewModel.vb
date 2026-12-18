Imports System.ComponentModel
Imports RWebObjects

Namespace ViewModels.ProjectSelection
    Public Class SelectDgrDateUserControlViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal required As Boolean)
            Me.DgrDateSelectionRequired = required
        End Sub

        Public Property DgrDateSelectionRequired As Boolean

        Private _DgrHideList As IEnumerable(Of DGRHideProperty)
        Public Property DgrHideList As IEnumerable(Of DGRHideProperty)
            Get
                Return _DgrHideList
            End Get
            Set(ByVal value As IEnumerable(Of DGRHideProperty))
                If value IsNot _DgrHideList Then
                    _DgrHideList = value
                    Me.NotifyPropertyChanged("DgrHideList")
                End If
            End Set
        End Property

        Private _DgrParameterList As IEnumerable(Of DatasetParameterViewModel)
        Public Property DgrParameterList As IEnumerable(Of DatasetParameterViewModel)
            Get
                Return _DgrParameterList
            End Get
            Set(ByVal value As IEnumerable(Of DatasetParameterViewModel))
                If value IsNot _DgrParameterList Then
                    _DgrParameterList = value
                    Me.NotifyPropertyChanged("DgrParameterList")
                End If
            End Set
        End Property

        Private _SelectedIndex As Integer
        Public Property SelectedIndex As Integer
            Get
                Return _SelectedIndex
            End Get
            Set(ByVal value As Integer)
                If value <> _SelectedIndex Then
                    _SelectedIndex = value
                    Me.NotifyPropertyChanged("SelectedIndex")
                End If
            End Set
        End Property

        Public ReadOnly Property SelectedDgrParameter As DatasetParameter
            Get
                If Me.DgrParameterList IsNot Nothing Then
                    Dim selectedParameter = Me.DgrParameterList.ElementAtOrDefault(Me.SelectedIndex)
                    If selectedParameter IsNot Nothing Then
                        Return selectedParameter.DatasetParameter
                    Else
                        Return Nothing
                    End If
                Else
                    Return Nothing
                End If
            End Get
        End Property

        Public Function Validate() As Boolean
            Return Not (Me.DgrDateSelectionRequired AndAlso Me.SelectedDgrParameter Is Nothing)
        End Function
    End Class

    Public Class DatasetParameterViewModel
        Public Property Description As String
        Public Property DatasetParameter As DatasetParameter

        'Public Property HideDGR As DGRHideProperty

        Public Sub New(ByVal datasetParameter As DatasetParameter)
            Me.DatasetParameter = datasetParameter
            Me.Description = datasetParameter.ParameterDescription
        End Sub
    End Class
End Namespace