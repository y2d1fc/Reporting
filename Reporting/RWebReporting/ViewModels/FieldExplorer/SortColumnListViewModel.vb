Imports System.Collections.ObjectModel
Imports System.Collections.Specialized
Imports System.ComponentModel

Namespace ViewModels.FieldExplorer
    Public Class SortColumnListViewModel
        Inherits ViewModelBase

        Public Sub New(ByVal str As String, ByVal availableFields As IList(Of TextUtility.FieldDefinition))
            Dim sc As IEnumerable(Of SortColumnViewModel)

            If String.IsNullOrEmpty(str) Then
                sc = Enumerable.Empty(Of SortColumnViewModel)()
            Else
                Dim parser = New SortCriterionParser()
                sc = Aggregate token In str.Split(","c)
                     Select result = parser.Parse(token)
                     Select New SortColumnViewModel(result.ColumnName, result.Direction, Me)
                     Into Tolist()
            End If

            Me.SortColumns = New ObservableCollection(Of SortColumnViewModel)(sc)
            For Each column In Me.SortColumns
                AddHandler column.PropertyChanged, AddressOf _SortColumns_Item_PropertyChanged
                AddHandler column.DeleteMe, AddressOf _SortColumns_Item_DeleteMe
            Next
            Me.NewSortColumn = New NewSortColumnViewModel(availableFields)
        End Sub

        Private WithEvents _NewSortColumn As NewSortColumnViewModel
        Public Property NewSortColumn As NewSortColumnViewModel
            Get
                Return _NewSortColumn
            End Get
            Set(ByVal value As NewSortColumnViewModel)
                _NewSortColumn = value
            End Set
        End Property

        Private _SelectedIndex As Integer
        Public Property SelectedIndex As Integer
            Get
                Return _SelectedIndex
            End Get
            Set(ByVal value As Integer)
                If value <> _SelectedIndex Then
                    _SelectedIndex = value
                    Me.NotifyPropertyChanged("SelectedIndex")
                End If
            End Set
        End Property

        Public Property SelectedColumn As SortColumnViewModel
            Get
                Return Me.SortColumns.ElementAtOrDefault(Me.SelectedIndex)
            End Get
            Set(ByVal value As SortColumnViewModel)
                Me.SelectedIndex = Me.SortColumns.IndexOf(value)
            End Set
        End Property

        Private WithEvents _SortColumns As ObservableCollection(Of SortColumnViewModel)
        Public Property SortColumns As ObservableCollection(Of SortColumnViewModel)
            Get
                Return _SortColumns
            End Get
            Set(ByVal value As ObservableCollection(Of SortColumnViewModel))
                If value IsNot _SortColumns Then
                    _SortColumns = value
                    Me.NotifyPropertyChanged("SortColumns")
                End If
            End Set
        End Property

        Public Overrides Function ToString() As String
            Return String.Join(", ", Aggregate column In Me.SortColumns
                                     Select s = column.ToString()
                                     Into ToArray())

        End Function

        Private Sub Me_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "SelectedIndex"
                    Me.NotifyPropertyChanged("SelectedColumn")
            End Select
        End Sub

        Private Sub _SortColumns_Item_PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            RaiseEvent Changed(Me, EventArgs.Empty)
        End Sub

        Private Sub _SortColumns_Item_DeleteMe(ByVal sender As Object, ByVal e As EventArgs)
            Dim column = TryCast(sender, SortColumnViewModel)
            If column IsNot Nothing Then
                Me.SortColumns.Remove(column)
            End If
        End Sub

        Private Sub _SortColumns_CollectionChanged(ByVal sender As Object, ByVal e As System.Collections.Specialized.NotifyCollectionChangedEventArgs) Handles _SortColumns.CollectionChanged
            If e.OldItems IsNot Nothing Then
                For Each oldColumn In e.OldItems.Cast(Of SortColumnViewModel)()
                    RemoveHandler oldColumn.PropertyChanged, AddressOf _SortColumns_Item_PropertyChanged
                    RemoveHandler oldColumn.DeleteMe, AddressOf _SortColumns_Item_DeleteMe
                Next
            End If
            If e.NewItems IsNot Nothing Then
                For Each newColumn In e.NewItems.Cast(Of SortColumnViewModel)()
                    AddHandler newColumn.PropertyChanged, AddressOf _SortColumns_Item_PropertyChanged
                    AddHandler newColumn.DeleteMe, AddressOf _SortColumns_Item_DeleteMe
                Next
            End If

            RaiseEvent Changed(Me, EventArgs.Empty)
        End Sub

        Private Sub _NewSortColumn_AddMe(ByVal sender As Object, ByVal e As System.EventArgs) Handles _NewSortColumn.AddMe
            Me.SortColumns.Add(New SortColumnViewModel(Me.NewSortColumn.SelectedField.ColumnName, SortDirection.Ascending, Me))
        End Sub

        Public Event Changed(ByVal sender As Object, ByVal e As EventArgs)
    End Class
End Namespace