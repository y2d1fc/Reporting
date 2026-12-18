Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DropdownTypeList
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDTypekey As String, ByVal pDTypeDesc As String)
        _dropdownTypeKey = pDTypekey
        _dropdownTypeDescription = pDTypeDesc
    End Sub

    'For Type
    Private _dropdownTypeKey As String
    Public ReadOnly Property DropdownTypeKey() As String
        Get
            Return _dropdownTypeKey
        End Get
    End Property

    Private _dropdownTypeDescription As String
    Public ReadOnly Property DropdownTypeDescription() As String
        Get
            Return _dropdownTypeDescription
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
