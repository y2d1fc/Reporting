Imports RWebObjects

Namespace ViewModels.SelectParameters

    Public Class ParameterViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal datasetParameter As DatasetParameter)
            _DatasetParameter = datasetParameter
        End Sub

        Private _DatasetParameter As DatasetParameter
        Public ReadOnly Property DatasetParameter As DatasetParameter
            Get
                Return _DatasetParameter
            End Get
        End Property

        Public ReadOnly Property Description As String
            Get
                Return _DatasetParameter.ParameterDescription
            End Get
        End Property

        Public Property IsChecked As Boolean
            Get
                Return _DatasetParameter.Include
            End Get
            Set(ByVal value As Boolean)
                If value <> _DatasetParameter.Include Then
                    _DatasetParameter.Include = value

                    MyBase.NotifyPropertyChanged("IsChecked")
                End If
            End Set
        End Property

        Public ReadOnly Property Key As String
            Get
                Return _DatasetParameter.ParameterKey
            End Get
        End Property
    End Class
End Namespace