Imports RWebObjects

Namespace ViewModels.SelectParameters

    Public Class CategoryListViewModel
        Public Sub New(ByVal source As IEnumerable(Of CategoryListCategoryViewModel))
            _Categories = source
            For Each category In Me.Categories
                AddHandler category.IsSelectedChanged, AddressOf Me.RaiseSelectionChanged
            Next
        End Sub

        Private _Categories As IEnumerable(Of CategoryListCategoryViewModel)
        Public ReadOnly Property Categories As IEnumerable(Of CategoryListCategoryViewModel)
            Get
                Return _Categories
            End Get
        End Property

        Public ReadOnly Property Selection As CategoryListCategoryViewModel
            Get
                Return Aggregate item In Me.Categories
                       Where item.IsSelected
                       Into SingleOrDefault()

            End Get
        End Property

        Public Event SelectionChanged(ByVal sender As Object, ByVal e As EventArgs)

        Private Sub RaiseSelectionChanged(ByVal sender As Object, ByVal e As EventArgs)
            RaiseEvent SelectionChanged(Me, EventArgs.Empty)
        End Sub
    End Class

End Namespace