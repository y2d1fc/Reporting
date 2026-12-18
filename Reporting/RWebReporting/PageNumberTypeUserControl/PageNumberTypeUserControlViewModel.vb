Imports System.ComponentModel

Public Class PageNumberTypeUserControlViewModel
    Implements INotifyPropertyChanged

    Public Sub New(ByVal startNumber As Integer?)
        _StartNumber = startNumber
    End Sub

    Public Property ContinueFromPreviousSection As Boolean
        Get
            Return Not _StartNumber.HasValue
        End Get
        Set(ByVal value As Boolean)
            If _StartNumber.HasValue AndAlso value Then
                Me.StartNumber = Nothing
            ElseIf Not _StartNumber.HasValue AndAlso Not value Then
                Me.StartNumber = 1
            End If
        End Set
    End Property

    Public Property UseStartNumber As Boolean
        Get
            Return _StartNumber.HasValue
        End Get
        Set(ByVal value As Boolean)
            If _StartNumber.HasValue And Not value Then
                Me.StartNumber = Nothing
            ElseIf Not _StartNumber.HasValue AndAlso value Then
                Me.StartNumber = 1
            End If
        End Set
    End Property

    Private _StartNumber As Integer?
    Public Property StartNumber As Integer?
        Get
            Return _StartNumber
        End Get
        Set(ByVal value As Integer?)
            If Not Object.Equals(value, _StartNumber) Then
                _StartNumber = value
                Me.NotifyPropertyChanged("StartNumber")
                Me.NotifyPropertyChanged("ContinueFromPreviousSection")
                Me.NotifyPropertyChanged("UseStartNumber")
            End If
        End Set
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
    Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
        If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
