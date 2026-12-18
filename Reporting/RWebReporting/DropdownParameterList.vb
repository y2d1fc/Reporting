Imports System.ComponentModel
Imports RWebReporting.ViewModels.FieldExplorer

<CLSCompliant(True)>
Public Class DropdownParameterList1
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDParameterkey1 As String, ByVal pDParameterDesc1 As String)
        _dropdownParameterKey1 = pDParameterkey1
        _dropdownParameterDescription1 = pDParameterDesc1
    End Sub

    'For Object
    Private _dropdownParameterKey1 As String
    Public ReadOnly Property DropdownParameterKey1() As String
        Get
            Return _dropdownParameterKey1
        End Get
    End Property

    Private _dropdownParameterDescription1 As String
    Public ReadOnly Property DropdownParameterDescription1() As String
        Get
            Return _dropdownParameterDescription1
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class

<CLSCompliant(True)>
Public Class DropdownParameterList2
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDParameterkey2 As String, ByVal pDParameterDesc2 As String)
        _dropdownParameterKey2 = pDParameterkey2
        _dropdownParameterDescription2 = pDParameterDesc2
    End Sub

    'For Object
    Private _dropdownParameterKey2 As String
    Public ReadOnly Property DropdownParameterKey2() As String
        Get
            Return _dropdownParameterKey2
        End Get
    End Property

    Private _dropdownParameterDescription2 As String
    Public ReadOnly Property DropdownParameterDescription2() As String
        Get
            Return _dropdownParameterDescription2
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class

<CLSCompliant(True)>
Public Class DropdownParameterList3
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDParameterkey3 As String, ByVal pDParameterDesc3 As String)
        _dropdownParameterKey3 = pDParameterkey3
        _dropdownParameterDescription3 = pDParameterDesc3
    End Sub

    'For Object
    Private _dropdownParameterKey3 As String
    Public ReadOnly Property DropdownParameterKey3() As String
        Get
            Return _dropdownParameterKey3
        End Get
    End Property

    Private _dropdownParameterDescription3 As String
    Public ReadOnly Property DropdownParameterDescription3() As String
        Get
            Return _dropdownParameterDescription3
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class

<CLSCompliant(True)>
Public Class DropdownParameterList4
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDParameterkey4 As String, ByVal pDParameterDesc4 As String)
        _dropdownParameterKey4 = pDParameterkey4
        _dropdownParameterDescription4 = pDParameterDesc4
    End Sub

    'For Object
    Private _dropdownParameterKey4 As String
    Public ReadOnly Property DropdownParameterKey4() As String
        Get
            Return _dropdownParameterKey4
        End Get
    End Property

    Private _dropdownParameterDescription4 As String
    Public ReadOnly Property DropdownParameterDescription4() As String
        Get
            Return _dropdownParameterDescription4
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class

<CLSCompliant(True)>
Public Class DropdownParameterList5
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDParameterkey5 As String, ByVal pDParameterDesc5 As String)
        _dropdownParameterKey5 = pDParameterkey5
        _dropdownParameterDescription5 = pDParameterDesc5
    End Sub

    'For Object
    Private _dropdownParameterKey5 As String
    Public ReadOnly Property DropdownParameterKey5() As String
        Get
            Return _dropdownParameterKey5
        End Get
    End Property

    Private _dropdownParameterDescription5 As String
    Public ReadOnly Property DropdownParameterDescription5() As String
        Get
            Return _dropdownParameterDescription5
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class

<CLSCompliant(True)>
Public Class DropdownParameterList6
    Implements INotifyPropertyChanged

    Public Sub New(ByVal pDParameterkey6 As String, ByVal pDParameterDesc6 As String)
        _dropdownParameterKey6 = pDParameterkey6
        _dropdownParameterDescription6 = pDParameterDesc6
    End Sub

    'For Object
    Private _dropdownParameterKey6 As String
    Public ReadOnly Property DropdownParameterKey6() As String
        Get
            Return _dropdownParameterKey6
        End Get
    End Property

    Private _dropdownParameterDescription6 As String
    Public ReadOnly Property DropdownParameterDescription6() As String
        Get
            Return _dropdownParameterDescription6
        End Get
    End Property

    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class



<CLSCompliant(True)>
Public Class DropdownDataParameterList
    Implements INotifyPropertyChanged

    Public Event UpdateSelected()

    Private _Parent As CustomParameterViewModel

    Public Sub New(ByRef Parent As CustomParameterViewModel, ByVal pDParameterDataKey As String, ByVal pDParameterDataDesc As String, ByVal pDIsSelected As Boolean)
        _Parent = Parent
        _dropdownParameterDataKey = pDParameterDataKey
        _dropdownParameterDataDescription = pDParameterDataDesc
        _isSelected = pDIsSelected
    End Sub

    'For Object
    Private _dropdownParameterDataKey As String
    Public ReadOnly Property DropdownParameterDataKey() As String
        Get
            Return _dropdownParameterDataKey
        End Get
    End Property

    Private _dropdownParameterDataDescription As String
    Public ReadOnly Property DropdownParameterDataDescription() As String
        Get
            Return _dropdownParameterDataDescription
        End Get
    End Property

    Private _isSelected As Boolean
    Public Property IsSelected() As Boolean
        Get
            Return _isSelected
        End Get
        Set(ByVal value As Boolean)
            _isSelected = value
            OnPropertyChanged("IsSelected")
            _Parent.UpdateComboBoxSelection(_dropdownParameterDataKey, _isSelected)
        End Set
    End Property


    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub

End Class
