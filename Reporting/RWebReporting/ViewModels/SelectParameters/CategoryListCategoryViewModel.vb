Imports RWebObjects

Namespace ViewModels.SelectParameters

    Public Class CategoryListCategoryViewModel
        Public Sub New(ByVal category As ReportCategory)
            _Category = category
        End Sub

        Private _Category As ReportCategory
        Public ReadOnly Property Category As ReportCategory
            Get
                Return _Category
            End Get
        End Property

        Private _IsSelected As Boolean
        Public Property IsSelected As Boolean
            Get
                Return _IsSelected
            End Get
            Set(ByVal value As Boolean)
                If value <> _IsSelected Then
                    _IsSelected = value
                    RaiseEvent IsSelectedChanged(Me, EventArgs.Empty)
                End If
            End Set
        End Property

        Public ReadOnly Property Name As String
            Get
                Return _Category.CategoryName
            End Get
        End Property

        Public Event IsSelectedChanged(ByVal sender As Object, ByVal e As EventArgs)
    End Class
End Namespace