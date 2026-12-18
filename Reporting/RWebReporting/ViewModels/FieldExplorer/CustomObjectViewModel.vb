Imports RWebObjects

Namespace ViewModels.FieldExplorer
    Public Class CustomObjectViewModel
        Inherits ViewModelBase

        Private _selectedDDObjectKey As String = String.Empty
        Property DDObjectList As IList(Of DropdownObjectList) = New List(Of DropdownObjectList)

        Public Property DDObjectKey As String
            Get
                Return _selectedDDObjectKey
            End Get
            Set(ByVal value As String)
                _selectedDDObjectKey = value
                NotifyPropertyChanged("DDObjectKey")
                NotifyPropertyChanged("DDCustomParameter")
            End Set
        End Property

        Public Sub New(ByVal dropdownObjectList As IList(Of DropdownObjectList), Optional ByVal dropdownObjectKey As String = Nothing)
            DDObjectList = dropdownObjectList
            If dropdownObjectKey IsNot Nothing Then
                DDObjectKey = dropdownObjectKey
            End If
        End Sub
    End Class

End Namespace
