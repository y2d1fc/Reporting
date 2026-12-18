
Imports System.Collections.ObjectModel
Imports RWebObjects
Imports TXTextControl

Namespace TextUtility
    Public Class InsertItemMessage

        Public Enum ItemType
            Field
            Table
            AdvancedTable
            CustomField
        End Enum

        Public Property RepeatingTable As Boolean
        'Add YFC 20120703
        Public Property TableType As MergeTableType
        Public Property GroupColumnName As String
        '//YFC 20120502
        Public Property FooterColumnName As String
        Public Property SortColumnName As String
        Public Property SortOrder As Integer
        Public Property IsUOMLabelField As Boolean
        Public Property IsCountField As Boolean
        '//YFC 20120418

        'YFC 20131028
        Public Property IsDataLine As Boolean

        Public Property IsSumField As Boolean
        Public Property FormattedTable As Boolean
        Public Property FieldDefCol As ObservableCollection(Of FieldDefinition)
        Public Property ParameterList As IList(Of DatasetParameter)

        'Public Property ReportParameterList As IList(Of ReportParameter) 'YFC 20141020
        Public Property MessageType As ItemType
        Public Property TxTable As Table
        Public Property TableDatabaseName As String

        '//YFC 20120806
        Public Property SelectedCategory As ReportCategory
        
        'Public Property IsCrossTab As Boolean

        ''Add YFC 20120702
        'Private Shared _CrossTabTable As Boolean
        'Public Shared Property CrossTabTable As Boolean
        '    Get
        '        Return _CrossTabTable
        '    End Get
        '    Set(ByVal value As Boolean)
        '        _CrossTabTable = value
        '    End Set
        'End Property

        Public Sub New(ByVal mtype As ItemType, ByVal fdef As ObservableCollection(Of FieldDefinition), ByVal plist As IList(Of DatasetParameter), Optional ByVal tbl As TXTextControl.Table = Nothing)
            Me.MessageType = mtype
            Me.FieldDefCol = fdef
            Me.ParameterList = plist

            'Me.ReportParameterList = preportList
            Me.TxTable = tbl
        End Sub

        'Public Sub New(ByVal mtype As ItemType, ByVal fdef As ObservableCollection(Of FieldDefinition), ByVal plist As IList(Of DatasetParameter), ByVal preportlist As IList(Of ReportParameter), Optional ByVal tbl As TXTextControl.Table = Nothing)
        '    Me.MessageType = mtype
        '    Me.FieldDefCol = fdef
        '    Me.ParameterList = plist
        '    Me.ReportParameterList = preportlist

        '    Me.TxTable = tbl
        'End Sub

    End Class
End Namespace