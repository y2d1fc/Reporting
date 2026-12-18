Imports RWebObjects

Namespace ViewModels.FieldExplorer
    Public Class DatasetParameterViewModel
        Inherits ViewModelBase

        Private WithEvents _Parameter As DatasetParameter
        Public Sub New(ByVal parameter As DatasetParameter)
            _Parameter = parameter
        End Sub

        Public ReadOnly Property Parameter As DatasetParameter
            Get
                Return _Parameter
            End Get
        End Property

        Public ReadOnly Property Description As String
            Get
                Return _Parameter.ParameterDescription
            End Get
        End Property

        Public Property IsChecked As Boolean
            Get
                Return _Parameter.Include
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.Include Then
                    _Parameter.Include = value
                    Me.NotifyPropertyChanged("IsChecked")
                End If
            End Set
        End Property

        'Di Remark YFC 20130516
        'In Tab Table if one parameter check or uncheck, all follow to update that
        'Private Sub _Parameter_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _Parameter.PropertyChanged
        '    If e.PropertyName = "Include" Then
        '        Me.NotifyPropertyChanged("IsChecked")
        '    End If
        'End Sub
    End Class
End Namespace