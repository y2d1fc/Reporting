Option Strict Off

Imports System.IO
Imports System.IO.Packaging

Public Class TXPackage
    Implements IDisposable

    Private Shared txFileUri As Uri = PackUriHelper.CreatePartUri(New Uri("Resources\TXFile.tx", UriKind.Relative))
    Private Shared objFileUri As Uri = PackUriHelper.CreatePartUri(New Uri("Resources\ObjectXML.xml", UriKind.Relative))

    Private _Package As ZipPackage
    Private _TXFilePart As PackagePart
    Private _ObjFilePart As PackagePart

    Private Sub New()

    End Sub

    Public Sub New(ByVal fileName As String)
        _Package = Package.Open(fileName, IO.FileMode.Create)

        _TXFilePart = _Package.CreatePart(txFileUri, System.Net.Mime.MediaTypeNames.Application.Octet)
        _Package.CreateRelationship(_TXFilePart.Uri, TargetMode.Internal, "test")

        _ObjFilePart = _Package.CreatePart(objFileUri, System.Net.Mime.MediaTypeNames.Text.Xml)
        _Package.CreateRelationship(_ObjFilePart.Uri, TargetMode.Internal, "test2")
    End Sub

    Public Shared Function Open(ByVal fileName As String) As TXPackage
        Try

            Dim txPackage = New TXPackage()

            'File.SetAttributes(fileName, FileAttributes.Normal)

            txPackage._Package = Package.Open(fileName, FileMode.Open, FileAccess.ReadWrite)
            txPackage._TXFilePart = txPackage._Package.GetPart(txFileUri)
            txPackage._ObjFilePart = txPackage._Package.GetPart(objFileUri)
            Return txPackage
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
        
    End Function

    Public ReadOnly Property TXFileStream As IO.Stream
        Get
            Return _TXFilePart.GetStream
        End Get
    End Property

    Public ReadOnly Property ObjFileStream As IO.Stream
        Get
            Return _ObjFilePart.GetStream
        End Get
    End Property

#Region "IDisposable Support"
    Private disposedValue As Boolean ' To detect redundant calls

    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                _Package.Close()
            End If

        End If
        Me.disposedValue = True
    End Sub

    ' This code added by Visual Basic to correctly implement the disposable pattern.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' Do not change this code.  Put cleanup code in Dispose(ByVal disposing As Boolean) above.
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

End Class