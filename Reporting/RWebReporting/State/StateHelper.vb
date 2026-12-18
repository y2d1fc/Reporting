Option Strict On

Imports System.Xml.Serialization
Imports System.Xml
Imports System.IO

Namespace State
    Public Class StateHelper
        Public Shared Function Serialize(ByVal obj As Object) As String
            Dim ser = New XmlSerializer(obj.[GetType]())
            Using tw = New StringWriter()
                Dim setting As New XmlWriterSettings
                setting.OmitXmlDeclaration = True
                Using xw = XmlWriter.Create(tw, setting)
                    Dim ns = New XmlSerializerNamespaces()
                    ns.Add("", "")
                    ser.Serialize(xw, obj, ns)
                    Return (tw.ToString())
                End Using
            End Using
        End Function

        Public Shared Function DeSerialize(ByVal sourceString As String, ByVal t As System.Type) As Object
            Dim o As Object
            Dim ser = New XmlSerializer(t)
            Using tv = New StringReader(sourceString)
                Dim ttt As XmlReaderSettings = New XmlReaderSettings
                'ttt.IgnoreWhitespace = True


                Using xv = XmlReader.Create(tv, ttt)
                    o = ser.Deserialize(xv)
                End Using
            End Using
            Return o
        End Function
    End Class
End Namespace
