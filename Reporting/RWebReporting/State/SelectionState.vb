Option Strict On

Imports RWebObjects
Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel

Namespace State
    Public Class SelectionState
        Public Property WellDefn As WellDefinition
        Public Property DgrParameter As DatasetParameter
        Public Property TemplateFileName As String

        Public Property WellDefnMulti As New ObservableCollection(Of WellDefinition)

        Public Sub New()

        End Sub
    End Class
End Namespace
