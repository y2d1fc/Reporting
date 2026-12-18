Imports RWebObjects
Imports RWebReporting.State

Namespace ViewModels.SelectParameters

    Public Class ParameterListViewModel
        Public Sub New(ByVal category As ReportCategory)
            _AvailableParameters = Aggregate parameter In category.DatasetParameterList
                                   Select New ParameterViewModel(parameter)
                                   Into ToList()

            _Name = category.CategoryName
        End Sub



        Private _Name As String
        Public ReadOnly Property Name As String
            Get
                Return _Name
            End Get
        End Property

        Private _AvailableParameters As IEnumerable(Of ParameterViewModel)
        Public ReadOnly Property AvailableParameters As IEnumerable(Of ParameterViewModel)
            Get
                Return _AvailableParameters
            End Get
        End Property

        Public ReadOnly Property CheckedParameters As IEnumerable(Of RWebObjects.DatasetParameter)
            Get
                Return From p In Me.AvailableParameters
                       Where p.IsChecked
                       Select p.DatasetParameter
            End Get
        End Property

        Public Sub SelectAll()
            For Each parameter In Me.AvailableParameters
                parameter.IsChecked = True
            Next
        End Sub

        Public Sub DeselectAll()
            For Each parameter In Me.AvailableParameters
                parameter.IsChecked = False
            Next
        End Sub
    End Class
End Namespace