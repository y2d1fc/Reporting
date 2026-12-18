Option Strict On

Imports RWebObjects
Imports RWebReporting.TextUtility

Namespace State
    Public Class TableState

        Public Sub New()

        End Sub

        Public Sub New(ByVal mt As MergeTable)
            Me.ColumnHeaders = mt.ColumnHeaders
            Me.ControlIdentifier = mt.DataTableID
            Me.TableName = mt.DataTableName
            Me.RepeatingTable = mt.IsRepeatingTable
            'Add YFC 20120703
            Me.CrossTable = mt.IsCrossTable
            Me.LastRow = mt.LastRow
            Me.GroupByColumn = mt.GroupByColumn
            Me.SortColumn = mt.SortColumn

            'Add YFC 20120724
            Me.TableType = mt.TableType

            If mt.TableDefCol IsNot Nothing Then
                Me.FieldDefinitionList = (From fd In mt.TableDefCol Select New FieldState(fd)).ToList()
            End If

            If mt.ParameterList IsNot Nothing Then
                Me.ParameterList = (From p In mt.ParameterList Select New ParameterState(p)).ToList()
            End If

            
            ''YFC 20141020
            'If mt.ReportParameterList IsNot Nothing Then
            '    Me.ReportParameterList = (From r In mt.ReportParameterList Select New ReportParameterState(r)).ToList()
            'End If

            If mt.GroupFieldList IsNot Nothing Then
                Me.GroupFieldDefinitionList = (From mfi In mt.GroupFieldList
                                               Where mfi.FieldItemDef IsNot Nothing
                                               Select New FieldState(mfi.FieldItemDef) With {.TextFieldID = mfi.FieldId}
                                               ).ToList()
            End If

        End Sub

        Public Sub New(ByVal mfi As MergeFieldItem)
            ColumnHeaders = False
            ControlIdentifier = mfi.FieldId

            If mfi.FieldItemDef IsNot Nothing Then
                Me.FieldDefinitionList = New List(Of FieldState) From {New FieldState(mfi.FieldItemDef)}
            End If

            If mfi.ParameterList IsNot Nothing Then
                Me.ParameterList = (From p In mfi.ParameterList Select New ParameterState(p)).ToList()
            End If

            '-------------------------------------------------------------------------------------------------------------
            'Add YFC 20130701
            '-------------------------------------------------------------------------------------------------------------
            If mfi.CustomFieldDropdownTypeList IsNot Nothing Then
                Me.DTypeList = (From ddo In mfi.CustomFieldDropdownTypeList Select New DTypeState(ddo)).ToList()
            End If

            If mfi.CustomFieldDropdownObjectList IsNot Nothing Then
                Me.DObjectList = (From ddt In mfi.CustomFieldDropdownObjectList Select New DObjectState(ddt)).ToList()
            End If

            Me.DCustomParameter = mfi.CustomFieldCustomParameter
            Me.DObjectKey = mfi.CustomFieldObjectKey
            Me.DTypeKey = mfi.CustomFieldTypeKey

            Me.DIsCheckedCustom = mfi.CustomFieldIsCheckedCustom
            Me.DTableID = mfi.CustomFieldTableID
            '-------------------------------------------------------------------------------------------------------------
        End Sub

        Public Property ColumnHeaders() As Boolean
        Public Property ControlIdentifier() As Integer
        Public Property FieldDefinitionList() As List(Of FieldState)
        Public Property GroupByColumn() As String
        Public Property GroupFieldDefinitionList() As List(Of FieldState)
        Public Property ImageField() As Boolean
        Public Property LastRow() As Integer
        Public Property ParameterList() As List(Of ParameterState)

        ''YFC 20141020
        'Public Property ReportParameterList() As List(Of ReportParameterState)
        Public Property RepeatingTable() As Boolean
        'Add YFC 20120703
        Public Property CrossTable() As Boolean
        Public Property SortColumn() As String
        Public Property TableName() As String = ""

        'Add YFC 20120723
        Public Property TableType() As MergeTableType = Nothing

        '----------------------------------------------------------------
        'Add YFC 20130701
        '----------------------------------------------------------------
        Public Property DTypeKey() As String
        Public Property DObjectKey() As String
        Public Property DCustomParameter() As String
        Public Property DIsCheckedCustom() As Boolean

        Public Property DObjectList() As List(Of DObjectState)
        Public Property DTypeList() As List(Of DTypeState)
        Public Property DTableID() As Integer
        '----------------------------------------------------------------


        Public Function FindTableName() As String
            If Not String.IsNullOrEmpty(Me.TableName) Then
                Return Me.TableName
            Else
                Return Aggregate fieldState In Enumerable.Concat(Me.FieldDefinitionList, Me.GroupFieldDefinitionList)
                       Select tableName = fieldState.TableName
                       Where Not String.IsNullOrEmpty(tableName)
                       Into FirstOrDefault()
            End If
        End Function
    End Class
End Namespace