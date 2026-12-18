Option Strict On

Imports RWebObjects

Namespace State
    Public Class DTypeState
        Public Sub New()

        End Sub

        Public Sub New(ByVal ddo As DropdownTypeList)
            Me.DTypeKey = ddo.DropdownTypeKey
            Me.DTypeDesc = ddo.DropdownTypeDescription
        End Sub

        Public Property DTypeKey() As String
        Public Property DTypeTypeKey() As String
        Public Property DTypeDesc() As String
    End Class
End Namespace

