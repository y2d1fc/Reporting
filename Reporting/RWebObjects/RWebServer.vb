Public Class RWebServer


    Private _name As String
    Private _rwebDatabases As New List(Of String)

    Public Sub New()

    End Sub

    Public Sub New(ByVal sname As String)
        Name = sname

    End Sub

    Public Property Name() As String
        Get
            Return _name
        End Get
        Set(ByVal value As String)
            _name = value
        End Set
    End Property

    Public Property RwebDatabases() As List(Of String)
        Get
            Return _rwebDatabases
        End Get
        Set(ByVal value As List(Of String))
            _rwebDatabases = value
        End Set
    End Property

    Public Overrides Function ToString() As String
        Return Name
    End Function
End Class
