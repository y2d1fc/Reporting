Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DatasetParameter
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pkey As String, ByVal pDesc As String)
        _parameterKey = pkey
        _parameterDescription = pDesc
    End Sub

    Public Sub New(ByVal pkey As String, ByVal pDesc As String, ByVal inc As Boolean)
        _parameterKey = pkey
        _parameterDescription = pDesc
        _include = inc
    End Sub

    Private _parameterKey As String
    Public ReadOnly Property ParameterKey() As String
        Get
            Return _parameterKey
        End Get
    End Property

    Private _parameterDescription As String
    Public ReadOnly Property ParameterDescription() As String
        Get
            Return _parameterDescription
        End Get
    End Property

    Private _include As Boolean
    Public Property Include() As Boolean
        Get
            Return _include
        End Get
        Set(ByVal value As Boolean)
            If value <> _include Then
                _include = value
                Me.OnPropertyChanged("Include")
            End If
        End Set
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

    Public Overrides Function Equals(ByVal obj As Object) As Boolean
        Dim otherDatasetParameter = TryCast(obj, DatasetParameter)
        If otherDatasetParameter IsNot Nothing Then
            Return Me.ParameterKey = otherDatasetParameter.ParameterKey
        Else
            Return False
        End If
    End Function
End Class