Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DropdownWellList
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDWellkey As String, ByVal pDWellDesc As String)
        _dropdownWellKey = pDWellkey
        _dropdownWellDescription = pDWellDesc
    End Sub

    'For Object
    Private _dropdownWellKey As String
    Public ReadOnly Property DropdownWellKey() As String
        Get
            Return _dropdownWellKey
        End Get
    End Property

    Private _dropdownWellDescription As String
    Public ReadOnly Property DropdownWellDescription() As String
        Get
            Return _dropdownWellDescription
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
