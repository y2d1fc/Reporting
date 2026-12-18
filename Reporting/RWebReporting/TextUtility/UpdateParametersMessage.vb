
Imports System.Collections.ObjectModel
Imports RWebObjects
Imports TXTextControl

Namespace TextUtility
    Public Class UpdateParametersMessage

        Public Property ParameterList As List(Of DatasetParameter)
        Public Property SelectedCategory As ReportCategory

        Public Sub New()

        End Sub

    End Class
End Namespace
