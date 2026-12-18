Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DropdownCatPrimaryList
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDCatPrimarykey As String, ByVal pDCatPrimaryDesc As String)
        _dCatPrimaryKey = pDCatPrimarykey
        _dCatPrimaryDescription = pDCatPrimaryDesc
    End Sub

    'For Cat Primary
    Private _dCatPrimaryKey As String
    Public ReadOnly Property DCatPrimaryKey() As String
        Get
            Return _dCatPrimaryKey
        End Get
    End Property

    Private _dCatPrimaryDescription As String
    Public ReadOnly Property DCatPrimaryDescription() As String
        Get
            Return _dCatPrimaryDescription
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
