Option Strict On

Imports RWebReporting.TextUtility

Namespace State
    Public Class FieldState
        Public Sub New()

        End Sub

        Public Sub New(ByVal fd As FieldDefinition)
            Me.TextFieldID = fd.TextFieldID
            Me.ColumnName = fd.ColumnName
            Me.TableName = fd.TableName
            Me.ColumnHeader = fd.ColumnHeader
            Me.DefaultFormat = fd.DefaultFormat
            Me.LookupKey = fd.LookupKey
            Me.Position = fd.Position
            Me.Suffix = fd.Suffix
            Me.AppendSuffix = fd.AppendSuffix
        End Sub

        Public Property AppendSuffix() As Boolean
        Public Property ColumnHeader() As String
        Public Property ColumnName() As String
        Public Property DefaultFormat() As String
        Public Property LookupKey() As String
        Public Property Position() As Integer
        Public Property Suffix() As String
        Public Property TableName() As String
        Public Property TextFieldID() As Integer
    End Class
End Namespace
