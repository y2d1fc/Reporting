Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DropdownObjectList
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDObjectkey As String, ByVal pDObjectTypekey As String, ByVal pDObjectDesc As String)
        _dropdownObjectKey = pDObjectkey
        _dropdownObjectTypeKey = pDObjectTypekey
        _dropdownObjectDescription = pDObjectDesc
    End Sub

    'For Object
    Private _dropdownObjectKey As String
    Public ReadOnly Property DropdownObjectKey() As String
        Get
            Return _dropdownObjectKey
        End Get
    End Property

    Private _dropdownObjectTypeKey As String
    Public ReadOnly Property DropdownObjectTypeKey() As String
        Get
            Return _dropdownObjectTypeKey
        End Get
    End Property

    Private _dropdownObjectDescription As String
    Public ReadOnly Property DropdownObjectDescription() As String
        Get
            Return _dropdownObjectDescription
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
