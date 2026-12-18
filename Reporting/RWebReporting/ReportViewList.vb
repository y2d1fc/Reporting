Imports System.Collections.ObjectModel

Public Class ReportViewList
    Inherits ObservableCollection(Of ReportViewItem)

    Public Sub New()
        MyBase.New()

        'Add(New ReportViewItem("Header 1", New TextUtility.ucBaseEditor))
        'Add(New ReportViewItem("Header 2", New TextUtility.ucBaseEditor))

        'Add(New ReportViewItem("Header 3", New TextUtility.ucBaseEditor))


        Add(New ReportViewItem("Header 1", "str 1"))
        Add(New ReportViewItem("Header 2", "str 2"))

        Add(New ReportViewItem("Header 3", "str3"))
    End Sub

End Class
