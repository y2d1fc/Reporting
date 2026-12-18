Public Class Discussion
    Inherits BaseClass

    Public Sub New(ByVal repository As DataRepository, ByVal name As String, ByVal text As String)
        MyBase.New(repository)

        Me.PropertyList.Add(Me.DisNameProperty)
        Me.PropertyList.Add(Me.DiscussTxtProperty)

        Me.DisNameProperty.RecordValue(name, False, Nothing)
        Me.DiscussTxtProperty.RecordValue(text, False, Nothing)

        Me.DisNameProperty.ParentName = name
        Me.DiscussTxtProperty.ParentName = name
    End Sub

    Public Property DisNameProperty As New StringProperty("DisName", "Name", Me)
    Public Property DiscussTxtProperty As New StringProperty("DiscussTxt", "Text", Me)

    Public ReadOnly Property Name As String
        Get
            Return CStr(Me.DisNameProperty.GetValue(Nothing))
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "LU_Discuss"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "Discussions"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return Me.Name
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return Me.Name
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return Me.Name
        End Get
    End Property
End Class
