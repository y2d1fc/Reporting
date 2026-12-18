Public Interface IRWebReportingWindow
    ReadOnly Property CurrentUOMType As RWebObjects.UnitConvertor.UnitMeasurmentType
    Property Repository As RWebObjects.DataRepository

    Function GetCurrentEditor() As TextUtility.ucBaseEditor

    Event CurrentEditorChanged(ByVal sender As Object, ByVal e As EventArgs)


End Interface
