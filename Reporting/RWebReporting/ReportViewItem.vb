Imports System.Collections.ObjectModel

Public Class ReportViewItem

    Private _header As String
    Private _txControl As TextUtility.ucBaseEditor
    Private _text As String

    Public Sub New(ByVal header As String, ByVal txControl As TextUtility.ucBaseEditor)
        _header = header
        _txControl = txControl
    End Sub

    Public Sub New(ByVal header As String, ByVal text As String)
        _header = header
        ' _txControl = txControl
        _text = text
    End Sub

    Public Property Header() As String
        Get
            Return _header
        End Get
        Set(ByVal value As String)
            _header = value
        End Set
    End Property

    Public Property Content22() As TextUtility.ucBaseEditor
        Get
            Return _txControl
        End Get
        Set(ByVal value As TextUtility.ucBaseEditor)
            _txControl = value
        End Set
    End Property

    Public Property Content() As String
        Get
            Return _text
        End Get
        Set(ByVal value As String)
            _text = value
        End Set
    End Property
End Class
