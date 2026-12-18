Imports System.ComponentModel


<CLSCompliant(True)>
Public Class FillListBoxList
    Implements INotifyPropertyChanged

    Public Shared ArrayKey As List(Of String)
    Public Shared DDCustomParameter As String

    Public Sub New(ByVal pCheckedKey As String, ByVal pCheckedName As String, ByVal pIsCheckedList As Boolean)
        _checkedKey = pCheckedKey
        _checkedName = pCheckedName
        _isCheckedList = pIsCheckedList
    End Sub

    'For Object
    Private _checkedKey As String
    Public Property CheckedKey() As String
        Get
            Return _checkedKey
        End Get
        Set(ByVal value As String)
            _checkedKey = value

        End Set
    End Property

    Private _checkedName As String
    Public Property CheckedName() As String
        Get
            Return _checkedName
        End Get
        Set(ByVal value As String)
            _checkedName = value
        End Set
    End Property

    Private _isCheckedList As Boolean
    Public Property IsCheckedList() As Boolean
        Get
            Return _isCheckedList
        End Get
        Set(ByVal value As Boolean)
            _isCheckedList = value

            If value Then
                ArrayKey.Add(_checkedKey)
            Else
                ArrayKey.Remove(_checkedKey)
            End If


            'If value Then
            '    ViewModels.FieldExplorer.CustomParameterViewModel.ArrayKey.Add(_checkedKey)
            'Else
            '    ViewModels.FieldExplorer.CustomParameterViewModel.ArrayKey.Remove(_checkedKey)
            'End If

            'Dim customParameter As New ViewModels.FieldExplorer.CustomParameterViewModel
            'customParameter.ListBoxCheckBox1 = _isCheckedList

            'ViewModels.FieldExplorer.CustomParameterViewModel.ListBoxKey1 = _checkedKey
            'ViewModels.FieldExplorer.CustomParameterViewModel.ListBoxCheckBox1 = _isCheckedList



            NotifyPropertyChanged("IsCheckedList")
            

            'customParameter.DDCustomParameter = customParameter.getCustomParameterText(_checkedKey, 3)

            'OnHandler()

            'OnPropertyChanged("IsCheckedList")
        End Set
    End Property

    
    'Public Event Handler()
    'Private Sub OnHandler()
    '    MessageBox.Show("Event Coi")
    '    RaiseEvent Handler()
    'End Sub


    'Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged
    'Private Sub OnPropertyChanged(ByVal propertyName As String)
    '    RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    'End Sub

    Protected Sub NotifyPropertyChanged(ByVal propertyName As String)
        If Me.PropertyChangedEvent IsNot Nothing Then RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
    Public Event PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Implements System.ComponentModel.INotifyPropertyChanged.PropertyChanged


End Class


