<CLSCompliant(True)>
Public Class DateTimeProperty
    Inherits BaseProperty

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass)
        MyBase.New(name, niceName, bc)
        BaseType = GetType(DateTime)

    End Sub

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass, ByVal newValues As List(Of ValueObject))
        MyBase.New(name, niceName, bc)
        BaseType = GetType(DateTime)
        BaseValues = newValues
    End Sub


End Class
