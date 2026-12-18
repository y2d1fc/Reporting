Imports System.ComponentModel
Imports RWebObjects

Public Class SelectDgrDateUserControlViewModel
    Implements INotifyPropertyChanged

    Public Sub New(ByVal required As Boolean)
        Me.DgrDateSelectionRequired = required
    End Sub

    Public Property DgrDateSelectionRequired As Boolean

    Private _DgrParameterList As IEnumerable(Of DatasetParameterViewModel)
    Public Property DgrParameterList As IEnumerable(Of DatasetParameterViewModel)
        Get
            Return _DgrParameterList
        End Get
        Set(ByVal value As IEnumerable(Of DatasetParameterViewModel))
            If value IsNot _DgrParameterList Then
                _DgrParameterList = value
                NotifyPropertyChanged("DgrParameterList")
            End If
        End Set
    End Property

    Public ReadOnly Property SelectedDgrParameter As DatasetParameter
        Get
            If Me.DgrParameterList IsNot Nothing Then
                Return Me.DgrParameterList.Where(Function(dp) dp.IsSelected).Select(Function(dp) dp.DatasetParameter).SingleOrDefault()
            Else
                Return Nothing
            End If
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
        If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class

Public Class DatasetParameterViewModel
    Public Property IsSelected As Boolean
    Public Property Description As String
    Public Property DatasetParameter As DatasetParameter

    Public Sub New(ByVal datasetParameter As DatasetParameter)
        Me.DatasetParameter = datasetParameter
        Me.Description = datasetParameter.ParameterDescription
    End Sub
End Class