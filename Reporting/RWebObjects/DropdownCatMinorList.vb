Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DropdownCatMinorList
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDCatMinorkey As String, ByVal pDCatMainkey As String, ByVal pDCatMinorDesc As String)
        _dCatMinorKey = pDCatMinorkey
        _dCatMainKey = pDCatMainkey
        _dCatMinorDescription = pDCatMinorDesc
    End Sub

    'For Cat Main
    Private _dCatMinorKey As String
    Public ReadOnly Property DCatMinorKey() As String
        Get
            Return _dCatMinorKey
        End Get
    End Property

    Private _dCatMainKey As String
    Public ReadOnly Property DCatMainKey() As String
        Get
            Return _dCatMainKey
        End Get
    End Property


    Private _dCatMinorDescription As String
    Public ReadOnly Property DCatMinorDescription() As String
        Get
            Return _dCatMinorDescription
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
