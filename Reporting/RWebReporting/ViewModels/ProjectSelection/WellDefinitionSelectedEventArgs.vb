Namespace ViewModels.ProjectSelection
    Public Class WellDefinitionSelectedEventArgs
        Inherits EventArgs

        Public Sub New(ByVal wellDefinition As WellDefinitionViewModel)
            Me.WellDefinition = wellDefinition
        End Sub

        Public Property WellDefinition As WellDefinitionViewModel
    End Class
End Namespace