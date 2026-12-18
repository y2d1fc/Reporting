Option Strict On

Imports RWebObjects

Namespace State
    Public Class ParameterState
        Public Sub New()

        End Sub

        Public Sub New(ByVal p As DatasetParameter)
            Me.ParameterKey = p.ParameterKey
            Me.ParameterDescription = p.ParameterDescription
            Me.Include = p.Include
        End Sub

        Public Property Include() As Boolean
        Public Property ParameterDescription() As String
        Public Property ParameterKey() As String
    End Class
End Namespace