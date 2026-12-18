
Imports System.Data
Imports System.IO

Imports System.Xml
Imports System.Data.Linq.Mapping
Imports RWebDB

Public Class ModelParser
    Dim db As New RWebDataContext
    Public Shared Sub ReadCsdlCollection()

        'Dim e As Edmx = Edmx.Load("C:\svnAgile\Dev\RWebReporting\RWebDAL\RWeb.edmx")
        'Dim entityTypes = e.GetItems(Of EntityType)()

    End Sub

    Private Shared Function GetCsdlFromEdmx(ByVal xdoc As XDocument) As XElement

        Return (From item In xdoc.Descendants(XName.Get("Schema", "RWeb5114")) Select item).First()
    End Function



    Public Sub doparse()

        For Each tbl As MetaTable In db.Mapping.GetTables
            Dim name As String = tbl.TableName
            For Each att As MetaDataMember In tbl.RowType.DataMembers
                If att.IsAssociation Then
                    Dim x As String = "aaa"


                End If
            Next

        Next




        ' Dim edmxfile As String = "C:\svnAgile\Dev\RWebReporting\RWebDAL\RWeb.edmx"
        'Dim doc As XmlDocument = New XmlDocument()
        ''doc.Load(edmxfile)
        'Dim nodes As XmlNodeList = doc.GetElementsByTagName("EntityType")
        ' var types = from n in nodes.OfType<XmlNode>()     let name = n.Attributes[0].Value    let props = from p in n.ChildNodes.OfType<XmlNode>()     .Where( n2=> n2.Name=="Property") select p.Attributes    select new     {     DClass = name,     Properties = from at in props select new         {             Name = at.AttValue("Name"),             Type = at.AttValue("Type"),            Nullable = at.AttValue("Nullable")                  }     };   
    End Sub

    'Public Shared Function AttValue(ByVal src As XmlAttributeCollection, ByVal name As String) As String
    '          Dim at As     XmlAttribute  = src.OfType(of XmlAttribute)().FirstOrDefault(a => a.Name == name);                 return at == null ? null : at.Value;          } 

End Class
