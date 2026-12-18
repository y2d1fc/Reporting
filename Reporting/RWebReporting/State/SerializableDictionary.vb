Option Strict On

Imports System.Xml
Imports System.Xml.Schema
Imports System.Xml.Serialization

<XmlRoot("dictionary")>
Public Class SerializableDictionary(Of TKey, TValue)
    Inherits Dictionary(Of TKey, TValue)
    Implements IXmlSerializable

    Private Shared _KeySerializer As New XmlSerializer(GetType(TKey))
    Private Shared _ValueSerializer As New XmlSerializer(GetType(TValue))

    Public Function GetSchema() As XmlSchema Implements IXmlSerializable.GetSchema
        Return Nothing
    End Function

    Public Sub ReadXml(ByVal reader As XmlReader) Implements IXmlSerializable.ReadXml
        Dim wasEmpty = reader.IsEmptyElement
        reader.Read()

        If wasEmpty Then
            Exit Sub
        End If

        Do Until reader.NodeType = XmlNodeType.EndElement
            reader.ReadStartElement("item")

            reader.ReadStartElement("key")
            Dim key = DirectCast(_KeySerializer.Deserialize(reader), TKey)
            reader.ReadEndElement()

            reader.ReadStartElement("value")
            Dim value = DirectCast(_ValueSerializer.Deserialize(reader), TValue)
            reader.ReadEndElement()

            Me.Add(key, value)

            reader.ReadEndElement()
            reader.MoveToContent()
        Loop

        reader.ReadEndElement()
    End Sub

    Public Sub WriteXml(ByVal writer As XmlWriter) Implements IXmlSerializable.WriteXml
        For Each kvp In Me
            writer.WriteStartElement("item")

            writer.WriteStartElement("key")
            _KeySerializer.Serialize(writer, kvp.Key)
            writer.WriteEndElement()

            writer.WriteStartElement("value")
            _ValueSerializer.Serialize(writer, kvp.Value)
            writer.WriteEndElement()

            writer.WriteEndElement()
        Next
    End Sub
End Class
