<CLSCompliant(True)>
Public Class StringProperty
    Inherits BaseProperty

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass)
        MyBase.New(name, niceName, bc)
        BaseType = GetType(String)
    End Sub

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass, ByVal newValue As String)
        MyBase.New(name, niceName, bc)
        BaseType = GetType(String)
        BaseValues.Add(New ValueObject(newValue, False))
    End Sub

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass, ByVal newValues As List(Of ValueObject))
        MyBase.New(name, niceName, bc)
        BaseType = GetType(String)
        BaseValues = newValues
    End Sub

End Class
