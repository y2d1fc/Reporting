Imports RWebObjects
Imports RWebReporting.State
Imports System.ComponentModel

Namespace ViewModels.SelectParameters

    Public Class SelectParametersViewModel
        Inherits OkDialogViewModelBase

        '-----------------------------------------------------------------------------------------------------
        'Add YFC 20130516
        '-----------------------------------------------------------------------------------------------------
        Private _selectedDCatPrimaryKey As String = String.Empty
        Private _selectedDCatMainKey As String = String.Empty
        Private _selectedDCatMinorKey As String = String.Empty

        Private _DCatPrimaryList As IList(Of DropdownCatPrimaryList) = New List(Of DropdownCatPrimaryList)
        Public Property DCatPrimaryList() As IList(Of DropdownCatPrimaryList)
            Get
                Return _DCatPrimaryList
            End Get
            Set(ByVal value As IList(Of DropdownCatPrimaryList))
                If value IsNot _DCatPrimaryList Then
                    _DCatPrimaryList = value
                    NotifyPropertyChanged("DCatPrimaryList")
                End If
            End Set
        End Property

        Private _DCatMainList As IList(Of DropdownCatMainList) = New List(Of DropdownCatMainList)
        Public Property DCatMainList() As IList(Of DropdownCatMainList)
            Get
                Return _DCatMainList
            End Get
            Set(ByVal value As IList(Of DropdownCatMainList))
                If value IsNot _DCatMainList Then
                    _DCatMainList = value
                    NotifyPropertyChanged("DCatMainList")
                End If
            End Set
        End Property

        Private _DCatMinorList As IList(Of DropdownCatMinorList) = New List(Of DropdownCatMinorList)
        Public Property DCatMinorList() As IList(Of DropdownCatMinorList)
            Get
                Return _DCatMinorList
            End Get
            Set(ByVal value As IList(Of DropdownCatMinorList))
                If value IsNot _DCatMinorList Then
                    _DCatMinorList = value
                    NotifyPropertyChanged("DCatMinorList")
                End If
            End Set
        End Property

        Public Property DCatPrimaryKey As String
            Get
                Return _selectedDCatPrimaryKey
            End Get
            Set(ByVal value As String)
                _selectedDCatPrimaryKey = value
                If Not _selectedDCatPrimaryKey Is Nothing Then
                    DCatMainList = Me.WellObject.fillDCatMainList(_selectedDCatPrimaryKey)
                    DCatMinorList = Nothing
                End If
                NotifyPropertyChanged("DCatPrimaryKey")
            End Set
        End Property

        Public Property DCatMainKey As String
            Get
                Return _selectedDCatMainKey
            End Get
            Set(ByVal value As String)
                _selectedDCatMainKey = value
                If Not _selectedDCatMainKey Is Nothing Then
                    DCatMinorList = Me.WellObject.fillDCatMinorList(_selectedDCatMainKey)
                End If
                NotifyPropertyChanged("DCatMainKey")
            End Set
        End Property

        Public Property DCatMinorKey As String
            Get
                Return _selectedDCatMinorKey
            End Get
            Set(ByVal value As String)
                _selectedDCatMinorKey = value
                NotifyPropertyChanged("DCatMinorKey")
            End Set
        End Property
        '-----------------------------------------------------------------------------------------------------



        Public Shared Function Create(ByVal templateFileState As TemplateFileState, ByVal wellObject As WellObject) As SelectParametersViewModel
            Dim value = New SelectParametersViewModel(templateFileState, wellObject, True)
            Return value
        End Function

        Public Shared Function CreateDgr(ByVal templateFileState As TemplateFileState, ByVal wellObject As WellObject, Optional ByVal isMasterDailyTemplate As Boolean = False) As SelectParametersViewModel
            Dim value = New SelectParametersViewModel(templateFileState, wellObject, False, isMasterDailyTemplate)
            Return value
        End Function

        Private Sub New(ByVal templateFileState As TemplateFileState, ByVal wellObject As WellObject, ByVal includeDgrCategory As Boolean, Optional ByVal isMasterDailyTemplate As Boolean = False)
            Me.WellObject = wellObject

            DCatPrimaryList = wellObject.fillDCatPrimaryList 'YFC 20130524
            DCatPrimaryKey = Guid.Empty.ToString()
            DCatMainKey = Guid.Empty.ToString()
            DCatMinorKey = Guid.Empty.ToString()

            

            Dim presentDatasets = Me.GetPresentDatasets(templateFileState)

            Dim wellCategories As IEnumerable(Of ReportCategory)
            If includeDgrCategory Then
                wellCategories = Me.GetWellCategoriesWithParameters(wellObject)
            Else
                wellCategories = Me.GetWellCategoriesWithParametersExceptDgr(wellObject)
            End If

            Dim categoryList = Aggregate cat In wellCategories
                               Where Me.CategoryHasAnyDatasetsPresent(cat, presentDatasets)
                               Select New CategoryListCategoryViewModel(cat)
                               Into ToList()

            'YFC 20120824
            If isMasterDailyTemplate = True Then
                categoryList = Aggregate cat In wellCategories
                               Where Me.CategoryHasAnyDatasetsPresent(cat, presentDatasets) Or cat.CategoryName <> "DGRLast5Survey" Or cat.CategoryName <> "DGRLesson"
                               Select New CategoryListCategoryViewModel(cat)
                               Into ToList()

                categoryList = Aggregate cat In wellCategories
                               Where Me.CategoryHasAnyDatasetsPresent(cat, presentDatasets)
                               Select New CategoryListCategoryViewModel(cat)
                               Into ToList()
            End If

            'ARS-20120803
            If Not includeDgrCategory And isMasterDailyTemplate = False Then
                'If RWebReportingWindow.ViewLoadParameterLastDGR = False Then
                'always show dgrTest parameter in Select Parameter window
                categoryList = Aggregate cat In wellCategories
                               Where Me.CategoryHasAnyDatasetsPresent(cat, presentDatasets) Or cat.CategoryName = "DGRLast5Survey" Or cat.CategoryName = "DGRLesson"
                               Select New CategoryListCategoryViewModel(cat)
                               Into ToList()

                'Else
                '    RWebReportingWindow.ViewLoadParameterLastDGR = False
                'End If
            End If


            _CategoryList = New CategoryListViewModel(categoryList)

            For Each category In _CategoryList.Categories
                If category.Name = "LessonLearned" Or category.Name = "LinkedDocuments" Then
                    For Each parameter In category.Category.DatasetParameterList
                        For Each holeId In Me.WellObject.WellDefn.HoleIdMulti
                            If parameter.ParameterKey = holeId Then
                                parameter.Include = True
                                Exit For
                            End If
                        Next
                    Next
                Else
                    For Each parameter In category.Category.DatasetParameterList
                        parameter.Include = True
                    Next
                End If
            Next

            'For Each parameter In From category In _CategoryList.Categories
            '                      From p In category.Category.DatasetParameterList
            '                      Select p

            '    parameter.Include = True
            'Next

            Dim firstCategory = _CategoryList.Categories.FirstOrDefault()
            If firstCategory IsNot Nothing Then
                firstCategory.IsSelected = True
            End If
        End Sub

        Private Function GetPresentDatasets(ByVal templateFileState As TemplateFileState) As IEnumerable(Of BaseClass)
            Dim presentDatasets = From fieldState In Enumerable.Concat(templateFileState.DataFieldsList, templateFileState.DataTablesList)
                                  Select Me.GetDatasetForFieldState(fieldState)

            Return New HashSet(Of BaseClass)(presentDatasets)
        End Function

        Private Function GetDatasetForFieldState(ByVal fieldState As TableState) As BaseClass
            Return Aggregate category In Me.WellObject.CategoryList
                   From dataset In category.DatasetList
                   Where dataset.InternalName = fieldState.FindTableName()
                   Select dataset
                   Into SingleOrDefault()
        End Function

        Private Function GetWellCategoriesWithParametersExceptDgr(ByVal wellObject As WellObject) As IEnumerable(Of ReportCategory)
            Return From cat In Me.GetWellCategoriesWithParameters(wellObject)
                   Where Not cat.ISDGRCategory
        End Function

        Private Function GetWellCategoriesWithParameters(ByVal wellObject As WellObject) As IEnumerable(Of ReportCategory)
            Return From cat In Me.WellObject.CategoryList
                   Where cat.DatasetParameterList IsNot Nothing AndAlso cat.DatasetParameterList.Any()
        End Function

        Private Function CategoryHasAnyDatasetsPresent(ByVal category As ReportCategory, ByVal presentDatasets As IEnumerable(Of BaseClass)) As Boolean
            Return Aggregate wellDataset In category.DatasetList
                   Join presentDataset In presentDatasets
                   On wellDataset Equals presentDataset
                   Into Any()
        End Function

        Private WithEvents _CategoryList As CategoryListViewModel
        Public ReadOnly Property CategoryList As CategoryListViewModel
            Get
                Return _CategoryList
            End Get
        End Property

        Private WithEvents _CategoryParameters As ParameterListViewModel
        Public Property CategoryParameters As ParameterListViewModel
            Get
                Return _CategoryParameters
            End Get
            Set(ByVal value As ParameterListViewModel)
                If value IsNot _CategoryParameters Then
                    _CategoryParameters = value
                    Me.NotifyPropertyChanged("CategoryParameters")
                End If
            End Set
        End Property

        Public Property WellObject As WellObject

        Private Sub _CategoryList_SelectionChanged(ByVal sender As Object, ByVal e As EventArgs) Handles _CategoryList.SelectionChanged
            If Me.CategoryList.Selection IsNot Nothing Then
                Me.CategoryParameters = New ParameterListViewModel(Me.CategoryList.Selection.Category)
            Else
                Me.CategoryParameters = Nothing
            End If
        End Sub

        Private WithEvents _Buttons As New ButtonsViewModel()
        Public ReadOnly Property Buttons As ButtonsViewModel
            Get
                Return _Buttons
            End Get
        End Property

        Private Sub _Buttons_DeselectAll(ByVal sender As Object, ByVal e As System.EventArgs) Handles _Buttons.DeselectAll
            _CategoryParameters.DeselectAll()
        End Sub

        Private Sub _Buttons_SelectAll(ByVal sender As Object, ByVal e As System.EventArgs) Handles _Buttons.SelectAll
            _CategoryParameters.SelectAll()
        End Sub


    End Class

    'Public Class PrimaryCategoryChangedCommand
    '    Implements ICommand

    '    Private objView As SelectParametersViewModel

    '    Public Sub New(ByVal vm As SelectParametersViewModel)
    '        Me.objView = vm
    '    End Sub

    '    Public Function CanExecute(ByVal parameter As Object) As Boolean Implements System.Windows.Input.ICommand.CanExecute
    '        Return True
    '    End Function

    '    Public Event CanExecuteChanged(ByVal sender As Object, ByVal e As System.EventArgs) Implements System.Windows.Input.ICommand.CanExecuteChanged

    '    Public Sub Execute(ByVal parameter As Object) Implements System.Windows.Input.ICommand.Execute
    '        'Mengubah isi dari combo box yang kedua
    '        MsgBox(Me.objView.DCatPrimaryKey)
    '    End Sub
    'End Class
End Namespace
