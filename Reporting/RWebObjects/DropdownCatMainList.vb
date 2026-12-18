Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DropdownCatMainList
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDCatMainkey As String, ByVal pDCatPrimarykey As String, ByVal pDCatMainDesc As String)
        _dCatMainKey = pDCatMainkey
        _dCatPrimaryKey = pDCatPrimarykey
        _dCatMainDescription = pDCatMainDesc
    End Sub

    'For Cat Main
    Private _dCatMainKey As String
    Public ReadOnly Property DCatMainKey() As String
        Get
            Return _dCatMainKey
        End Get
    End Property

    Private _dCatPrimaryKey As String
    Public ReadOnly Property DCatPrimaryKey() As String
        Get
            Return _dCatPrimaryKey
        End Get
    End Property


    Private _dCatMainDescription As String
    Public ReadOnly Property DCatMainDescription() As String
        Get
            Return _dCatMainDescription
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
