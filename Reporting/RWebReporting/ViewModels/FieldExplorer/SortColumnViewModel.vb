Imports RWebReporting.TextUtility
Imports System.ComponentModel

Namespace ViewModels.FieldExplorer
    Public Class SortColumnViewModel
        Inherits ViewModelBase

        Private Sub New(ByVal parent As SortColumnListViewModel)
            _MoveUp = New MoveUpCommand(Me, parent)
            _MoveDown = New MoveDownCommand(Me, parent)
        End Sub

        Public Sub New(ByVal columnName As String, ByVal direction As SortDirection, ByVal parent As SortColumnListViewModel)
            MyClass.New(parent)
            _ColumnName = columnName
            Me.Direction = direction
        End Sub

        Private ReadOnly _ColumnName As String
        Public ReadOnly Property ColumnName As String
            Get
                Return _ColumnName
            End Get
        End Property

        Private _Direction As SortDirection
        Public Property Direction As SortDirection
            Get
                Return _Direction
            End Get
            Set(ByVal value As SortDirection)
                If value <> _Direction Then
                    _Direction = value
                    Me.NotifyPropertyChanged("Direction")
                End If
            End Set
        End Property

        Public ReadOnly Property DirectionSymbol As String
            Get
                If Me.Direction = SortDirection.Ascending Then
                    Return "˄"
                Else
                    Return "˅"
                End If
            End Get
        End Property

        Public Overrides Function ToString() As String
            Return String.Format("[{0}] {1}", Me.ColumnName, If(Me.Direction = SortDirection.Descending, "DESC", "ASC"))
        End Function

        Private Sub Me_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "Direction"
                    Me.NotifyPropertyChanged("DirectionSymbol")
            End Select
        End Sub

        Public Event DeleteMe(ByVal sender As Object, ByVal e As EventArgs)

        Private Sub RaiseDelete()
            RaiseEvent DeleteMe(Me, EventArgs.Empty)
        End Sub

        Private ReadOnly _ToggleDirection As ICommand = New ToggleDirectionCommand(Me)
        Public ReadOnly Property ToggleDirection As ICommand
            Get
                Return _ToggleDirection
            End Get
        End Property

        Private ReadOnly _MoveUp As ICommand
        Public ReadOnly Property MoveUp As ICommand
            Get
                Return _MoveUp
            End Get
        End Property

        Private ReadOnly _MoveDown As ICommand
        Public ReadOnly Property MoveDown As ICommand
            Get
                Return _MoveDown
            End Get
        End Property

        Private ReadOnly _Delete As ICommand = New DeleteCommand(Me)
        Public ReadOnly Property Delete As ICommand
            Get
                Return _Delete
            End Get
        End Property

        Private Class ToggleDirectionCommand
            Inherits ViewModelCommandBase(Of SortColumnViewModel)

            Public Sub New(ByVal model As SortColumnViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.Direction = SortDirection.Ascending Then
                    Me.Model.Direction = SortDirection.Descending
                Else
                    Me.Model.Direction = SortDirection.Ascending
                End If
            End Sub
        End Class
        Private Class MoveUpCommand
            Inherits ViewModelCommandBase(Of SortColumnViewModel)

            Private WithEvents _VMParent As SortColumnListViewModel
            Public Sub New(ByVal vm As SortColumnViewModel, ByVal vmParent As SortColumnListViewModel)
                MyBase.New(vm)
                _VMParent = vmParent
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return _VMParent.SortColumns.IndexOf(Me.Model) > 0
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Dim currentIndex = _VMParent.SortColumns.IndexOf(Me.Model)
                Debug.Assert(currentIndex > 0)
                _VMParent.SortColumns.Move(currentIndex, currentIndex - 1)
            End Sub

            Private Sub _VMParent_Changed(ByVal sender As Object, ByVal e As System.EventArgs) Handles _VMParent.Changed
                Me.RaiseCanExecuteChanged()
            End Sub
        End Class
        Private Class MoveDownCommand
            Inherits ViewModelCommandBase(Of SortColumnViewModel)

            Private WithEvents _VMParent As SortColumnListViewModel
            Public Sub New(ByVal vm As SortColumnViewModel, ByVal vmParent As SortColumnListViewModel)
                MyBase.New(vm)
                _VMParent = vmParent
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return _VMParent.SortColumns.IndexOf(Me.Model) < _VMParent.SortColumns.Count - 1
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Dim currentIndex = _VMParent.SortColumns.IndexOf(Me.Model)
                Debug.Assert(currentIndex < _VMParent.SortColumns.Count - 1)
                _VMParent.SortColumns.Move(currentIndex, currentIndex + 1)
            End Sub

            Private Sub _VMParent_Changed(ByVal sender As Object, ByVal e As System.EventArgs) Handles _VMParent.Changed
                Me.RaiseCanExecuteChanged()
            End Sub
        End Class
        Private Class DeleteCommand
            Inherits ViewModelCommandBase(Of SortColumnViewModel)

            Public Sub New(ByVal model As SortColumnViewModel)
                MyBase.New(model)
                AddHandler Me.Model.PropertyChanged, AddressOf Model_PropertyChanged
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Me.Model.RaiseDelete()
            End Sub

            Private Sub Model_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs)
                Select Case e.PropertyName
                    Case "SelectedColumn"
                        Me.RaiseCanExecuteChanged()
                End Select
            End Sub
        End Class
    End Class
End Namespace