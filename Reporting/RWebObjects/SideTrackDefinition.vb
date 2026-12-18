Public Class SideTrackDefinition
    Inherits WellDefinition

    Public Sub New()
        MyBase.New()
    End Sub

    Public Sub loadParentInfo(ByVal wd As WellDefinition)
        ParentHoleId = wd.HoleId
        ParentKoDepth = wd.KoDepth
        ParentTdDrillerMd = wd.TdDrillerMd
        ParentWellType = wd.WellType
    End Sub

    Public Property ParentHoleId As String
    Public Property ParentKoDepth As Double
    Public Property ParentTdDrillerMd As Double
    Public Property ParentWellType As String
End Class
