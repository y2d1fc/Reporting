<CLSCompliant(True)>
Public Class IntegerProperty
    Inherits BaseProperty

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass)
        MyBase.New(name, niceName, bc)
        BaseType = GetType(Integer)
    End Sub

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass, ByVal newValues As List(Of ValueObject))
        MyBase.New(name, niceName, bc)
        BaseType = GetType(Integer)
        BaseValues = newValues
    End Sub
End Class
