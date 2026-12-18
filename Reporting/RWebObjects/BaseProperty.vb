<CLSCompliant(True)>
Public Class BaseProperty
    Public Sub New()

    End Sub

    Public Sub New(ByVal name As String, ByVal niceName As String, ByVal bc As BaseClass)
        Me.PropertyName = name
        Me.DisplayName = niceName
        Me.TheBaseClass = bc
    End Sub

    Public ReadOnly Property SourceName As String
        Get
            Return Me.TheBaseClass.Lable
        End Get
    End Property

    Public ReadOnly Property SourceCategoryName As String
        Get
            Return Me.TheBaseClass.Category
        End Get
    End Property

    Public ReadOnly Property Count As Integer
        Get
            Return Me.BaseValues.Count
        End Get
    End Property

    Public Property PropertyName As String
    Public Property PropertyDescription As String
    Public Property ReportFormat As String
    Public Property NullDatabaseValue As Boolean
    Public Property ParentName As String
    Public Property DisplayName As String
    Public Property SourceTable As DataTable
    Public Property BaseValues As New List(Of ValueObject)
    Public Property LookupKey As String
    Public Property ShortUnitName As String
    Public Property LongUnitName As String
    Public Property BaseType As Type
    Public Property FilterKey As String
    Public Property TheBaseClass As BaseClass

    Public Sub RecordValue(ByVal baseValue As Object, ByVal valueIsNull As Boolean, ByVal key As String)
        Me.BaseValues.Add(New ValueObject(baseValue, valueIsNull, key))
    End Sub

    Public Shared Function GetColumnValue(ByVal dt As DataTable, ByVal row As DataRow, ByVal columnName As String, ByRef null As Boolean) As Object
        If dt.Columns.Contains(columnName) Then
            If IsDBNull(row.Item(dt.Columns(columnName))) Then
                null = True
                Return Nothing
            Else
                null = False
                Return row.Item(dt.Columns(columnName))
            End If

        Else
            Throw New Exception(String.Format("Column name {0} not found in table", columnName))
        End If
    End Function

    Public Function GetValue(ByVal forKey As String) As Object
        Dim valueObject = Me.BaseValues.FirstOrDefault(Function(vo) vo.BaseKey = forKey)
        If valueObject IsNot Nothing Then
            Return valueObject.BaseValue
        Else
            Return Nothing
        End If
    End Function

    Public ReadOnly Property FormattedValue(ByVal i As Integer) As String
        Get
            Return String.Format("{0:" + Me.ReportFormat + "}", Me.BaseValues(i).BaseValue)
        End Get
    End Property

    Public Class ValueObject
        Public Sub New(ByVal val As Object, ByVal nullValue As Boolean, Optional ByVal bk As String = "")
            Me.ValueIsNull = nullValue
            If Not nullValue Then
                If TypeOf val Is String Then
                    Me.BaseValue = CType(val, String) '.Trim
                Else
                    Me.BaseValue = val
                End If

            End If
            Me.BaseKey = bk
        End Sub

        Public Property BaseValue As Object
        Public Property ValueIsNull As Boolean
        Public Property BaseKey As String

        Public Function GetValueOrDefault(Optional ByVal defaultValue As Object = Nothing) As Object
            If Me.ValueIsNull Then
                Return defaultValue
            Else
                Return Me.BaseValue
            End If
        End Function
    End Class
End Class
