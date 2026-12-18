Public Class BooleanProperty
    Inherits BaseProperty

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass)
        MyBase.New(name, niceName, bc)
        BaseType = GetType(Boolean)
    End Sub
End Class
