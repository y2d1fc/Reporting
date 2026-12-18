Imports System.Data.Linq.Mapping
Imports System.Collections.ObjectModel

Namespace TextUtility
    Public Class TableDefinition
        Private _columnName As String
        Private _columnHeader As String
        Private _position As Integer
        Private _include As Boolean
        Private _tableName As String
        Private _text As String
        Private _mapped As Boolean = True

        Public Sub New()

        End Sub

        Public Sub New(ByVal pos As Integer, ByVal source As MetaDataMember)
            ColumnName = source.Name
            ColumnHeader = source.Name.Replace("_", " ")
            TableName = source.DeclaringType.Name
            Position = pos
            Include = False
            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub

        Public Sub New(ByVal pos As Integer, ByVal mappingName As String, ByVal tblName As String)
            ColumnName = mappingName.Replace("<<", "").Replace(">>", "").Trim

            'TODO not setting column headers at thsi stage
            'ColumnHeader = source.Name.Replace("_", " ")
            TableName = tblName
            Position = pos
            Include = True
            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub

        Public Property Position() As Integer
            Get
                Return _position
            End Get
            Set(ByVal value As Integer)
                _position = value
            End Set
        End Property

        Public Property Include() As Boolean
            Get
                Return _include
            End Get
            Set(ByVal value As Boolean)
                _include = value
            End Set
        End Property

        Public Property ColumnName() As String
            Get
                Return _columnName
            End Get
            Set(ByVal value As String)
                _columnName = value
            End Set
        End Property

        Public Property ColumnHeader() As String
            Get
                Return _columnHeader
            End Get
            Set(ByVal value As String)
                _columnHeader = value
            End Set
        End Property

        Public Property TableName() As String
            Get
                Return _tableName
            End Get
            Set(ByVal value As String)
                _tableName = value
            End Set
        End Property

        Public Property Mapped() As Boolean
            Get
                Return _mapped
            End Get
            Set(ByVal value As Boolean)
                _mapped = value
            End Set
        End Property

        Public Property Text() As String
            Get
                Return _text
            End Get
            Set(ByVal value As String)
                _text = value
            End Set
        End Property

        Public Shared Function GenerateDefinitions(ByVal tbl As TXTextControl.Table, ByVal mt As MergeTable) As ObservableCollection(Of TableDefinition)
            'TODO handle verticle tables
            Dim col As New ObservableCollection(Of TableDefinition)

            'determine if columnheaders
            Dim colHeaders As Boolean = True
            For i As Integer = 1 To tbl.Columns.Count
                If tbl.Cells.GetItem(1, i).Text.StartsWith("<<") Then
                    colHeaders = False
                    Exit For
                End If
            Next
            mt.columnHeaders = colHeaders
            If mt.columnHeaders Then
                mt.lastRow = 2
            Else
                mt.lastRow = 1
            End If

            For i As Integer = 1 To tbl.Columns.Count
                If tbl.Cells.GetItem(mt.lastRow, i).Text.StartsWith("<<") Then
                    Dim td As New TableDefinition(i, tbl.Cells.GetItem(mt.lastRow, i).Text, mt.tableName)
                    col.Add(td)
                End If
            Next

            Return col
        End Function
    End Class
End Namespace