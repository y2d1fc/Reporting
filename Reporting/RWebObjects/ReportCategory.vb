Imports System.Collections.ObjectModel

<CLSCompliant(True)>
Public Class ReportCategory
    Private _categoryName As String
    Private _datasetList As List(Of BaseClass)
    Private _datasetParameterList As List(Of DatasetParameter)
    Private _datasetReportCategoryList As List(Of ReportCategory)

    ''YFC 20141020
    'Private _reportParameterList As List(Of ReportParameter)
    Public Property ISDGRCategory As Boolean

    Public Sub New()

    End Sub

    Public Sub New(ByVal name As String)
        CategoryName = name
        _datasetList = New List(Of BaseClass)
    End Sub

    Public Property CategoryName() As String
        Get
            Return _categoryName
        End Get
        Set(ByVal value As String)
            _categoryName = value
        End Set
    End Property

    Public Property DatasetList() As List(Of BaseClass)
        Get
            Return _datasetList
        End Get
        Set(ByVal value As List(Of BaseClass))
            _datasetList = value
        End Set
    End Property

    Public Property DatasetParameterList() As List(Of DatasetParameter)
        Get
            Return _datasetParameterList
        End Get
        Set(ByVal value As List(Of DatasetParameter))
            _datasetParameterList = value
        End Set
    End Property

    Public Property DatasetReportCategoryList() As List(Of ReportCategory)
        Get
            Return _datasetReportCategoryList
        End Get
        Set(value As List(Of ReportCategory))
            _datasetReportCategoryList = value
        End Set
    End Property

    ''YFC 20141020
    'Public Property ReportParameterList() As List(Of ReportParameter)
    '    Get
    '        Return _reportParameterList
    '    End Get
    '    Set(ByVal value As List(Of ReportParameter))
    '        _reportParameterList = value
    '    End Set
    'End Property
End Class
