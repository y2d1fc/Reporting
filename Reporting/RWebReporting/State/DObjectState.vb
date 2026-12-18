Option Strict On

Imports RWebObjects

Namespace State
    Public Class DObjectState
        Public Sub New()

        End Sub

        Public Sub New(ByVal ddo As DropdownObjectList)
            Me.DObjectKey = ddo.DropdownObjectKey
            Me.DObjectTypeKey = ddo.DropdownObjectTypeKey
            Me.DObjectDesc = ddo.DropdownObjectDescription
        End Sub

        Public Property DObjectKey() As String
        Public Property DObjectTypeKey() As String
        Public Property DObjectDesc() As String
    End Class
End Namespace
