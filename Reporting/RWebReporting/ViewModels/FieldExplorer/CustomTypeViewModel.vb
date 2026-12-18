Imports RWebObjects

Namespace ViewModels.FieldExplorer
    Public Class CustomTypeViewModel
        Inherits ViewModelBase

        Private _selectedDDTypeKey As String = String.Empty
        Property DDTypeList As IList(Of DropdownTypeList) = New List(Of DropdownTypeList)

        Public Property DDTypeKey As String
            Get
                Return _selectedDDTypeKey
            End Get
            Set(ByVal value As String)
                _selectedDDTypeKey = value
                NotifyPropertyChanged("DDTypeKey")
            End Set
        End Property

        Public Sub New(ByVal dropdownTypeList As IList(Of DropdownTypeList), Optional ByVal dropdownTypeKey As String = Nothing)
            DDTypeList = dropdownTypeList
            If dropdownTypeKey IsNot Nothing Then
                DDTypeKey = dropdownTypeKey
            End If
        End Sub

        'Private _DObjectList As CustomObjectViewModel
        'Public ReadOnly Property DObjectList As CustomObjectViewModel
        '    Get
        '        Return _DObjectList
        '    End Get
        'End Property
    End Class

    
End Namespace

