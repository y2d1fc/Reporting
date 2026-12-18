Imports System.Collections.ObjectModel
Imports System.Text
Imports System.ComponentModel
Imports RWebObjects
Imports RWebReporting.State
Imports TXTextControl.DocumentServer.Fields
Imports TXTextControl

Namespace TextUtility

    'Add YFC 20120705
    Public Enum MergeTableType
        FormattedTable
        TemplatedType
        CrossTab
        Chart
    End Enum

    Public Class MergeTable
        Implements INotifyPropertyChanged

        Dim _Id As String = Guid.NewGuid.ToString()
        Public ReadOnly Property Id As String
            Get
                Return _Id
            End Get
        End Property


        'Add YFC 20120705
        Dim _TableType As MergeTableType
        Public Property TableType As MergeTableType
            Get
                Return _TableType
            End Get
            Set(ByVal value As MergeTableType)
                _TableType = value
            End Set
        End Property


        Public Sub New(ByVal docID As Integer, ByVal msg As InsertItemMessage, ByVal dgr As Boolean)
            Me.DataTableID = docID
            Me.TableDefCol = msg.FieldDefCol
            Me.DataTableName = msg.FieldDefCol(0).TableName
            Me.GroupByColumn = msg.GroupColumnName
            Me.SortColumn = msg.SortColumnName

            Me.CurrentTableDefinitionState = TableDefinitionState.Definition
            Me.RecordParameterList(msg.ParameterList)
            'Me.RecordReportParameterList(msg.ReportParameterList) 'YFC 20141020

            
            '//YFC 20120806
            If msg.SelectedCategory IsNot Nothing Then
                If msg.SelectedCategory.CategoryName = "Daily Geological Report" Then
                    Me.DisplayParameters = Not dgr
                    'Else
                    '    Me.DisplayParameters = DisplayParameters
                End If
            End If
            
        End Sub

        'Update YFC 20100810
        Public Sub New(ByVal currentState As State.TableState, ByVal dgr As Boolean, Optional ByVal repository As DataRepository = Nothing)
            Me.DataTableID = currentState.ControlIdentifier
            Me.DataTableName = currentState.TableName
            Me.IsRepeatingTable = currentState.RepeatingTable
            'Add YFC 20120703
            Me.TableType = currentState.TableType

            Me.IsCrossTable = currentState.CrossTable
            Me.GroupByColumn = currentState.GroupByColumn
            Me.SortColumn = currentState.SortColumn

            'create the tableDefCol
            Me.TableDefCol = New ObservableCollection(Of FieldDefinition)
            Me.GroupFieldList = New ObservableCollection(Of MergeFieldItem)
            Me.ApplyState(currentState)

            'Update YFC 20120531
            Dim blnDgr As Boolean = dgr
            Dim strDgr As String = String.Empty
            If dgr Then
                If Not repository Is Nothing Then
                    For i = 0 To repository.CurrentWell.DGRCategory.DatasetList.Count - 1
                        If currentState.TableName = repository.CurrentWell.DGRCategory.DatasetList(i).InternalName Then
                            strDgr = "DGR"
                            Exit For
                        End If
                    Next
                End If
                If strDgr = String.Empty Then
                    blnDgr = False
                End If
                Me.DisplayParameters = Not blnDgr AndAlso Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any()
            Else
                Me.DisplayParameters = Not dgr AndAlso Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any()
            End If
            
            'Me.DisplayParameters = Not dgr AndAlso Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any()
        End Sub

        Public Property ColumnHeaders As Boolean = True
        Public Property CurrentTableDefinitionState As TableDefinitionState
        Public Property DataTableID() As Integer
        Public Property DataTableName() As String
        Public Property DisplayParameters As Boolean = True 'Default True (YFC 20130214)
        Public ReadOnly Property EstimatedSize As Integer
            Get
                If Me.ParameterList IsNot Nothing Then
                    Return Me.TableDefCol.Count * Me.ParameterList.Count
                Else
                    Return Me.TableDefCol.Count
                End If
            End Get
        End Property
        Public Property GroupByColumn() As String
        Private _groupFieldsList As ObservableCollection(Of MergeFieldItem)
        Public Property GroupFieldList As ObservableCollection(Of MergeFieldItem)
            Get
                Return _groupFieldsList
            End Get
            Set(ByVal value As ObservableCollection(Of MergeFieldItem))
                _groupFieldsList = value
                Me.OnPropertyChanged("GroupFieldList")
            End Set
        End Property
        Public Property LastRow As Integer

        Private _parameterList As List(Of DatasetParameter)
        Public Property ParameterList() As List(Of DatasetParameter)
            Get
                Return _parameterList
            End Get
            Set(ByVal value As List(Of DatasetParameter))
                unregisterParameterListEventHandler()   '//ARS-Task-999
                _parameterList = value
                registerParameterListEventHandler()     '//ARS-Task-999
                Me.OnPropertyChanged("ParameterList")
            End Set
        End Property

        'YFC 20141020
        Private _reportParameterList As List(Of ReportParameter)
        Public Property ReportParameterList() As List(Of ReportParameter)
            Get
                Return _reportParameterList
            End Get
            Set(ByVal value As List(Of ReportParameter))
                _reportParameterList = value
                Me.OnPropertyChanged("ReportParameterList")
            End Set
        End Property


#Region "DatasetParameter event handler (ARS-Task-999)"
        '//ARS-Task-999
        '//add event handler for every DatasetParameter
        Private Sub OnDatasetParameterPropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
            If e.PropertyName = "Include" Then
                RaiseEvent PropertyChanged(Me, e)
            End If
        End Sub

        Private Sub registerParameterListEventHandler()
            If _parameterList IsNot Nothing Then
                For Each dsp In _parameterList
                    AddHandler dsp.PropertyChanged, AddressOf OnDatasetParameterPropertyChanged
                Next
            End If
        End Sub

        Private Sub unregisterParameterListEventHandler()
            If _parameterList IsNot Nothing Then
                For Each dsp In _parameterList
                    RemoveHandler dsp.PropertyChanged, AddressOf OnDatasetParameterPropertyChanged
                Next
            End If
        End Sub

        'Public Event DatasetParameterPropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs)
        '//end of ARS-Task-999

#End Region


        ''' <summary>Indicates whether the MergeTable was created with the 
        ''' "Insert Table Template" button. Also currently known as a "Grouped 
        ''' Table" at various points in the code.</summary>
        Public Property IsRepeatingTable As Boolean
        Public Property IsCrossTable As Boolean

        Private _SortColumn As String
        Public Property SortColumn As String
            Get
                Return _SortColumn
            End Get
            Set(ByVal value As String)
                If value <> _SortColumn Then
                    _SortColumn = value
                    Me.OnPropertyChanged("SortColumn")
                End If
            End Set
        End Property
        Public Property TableDefCol As ObservableCollection(Of FieldDefinition)

        Public Function AddGroupField(ByVal mfi As MergeFieldItem, ByRef errmsg As String) As Boolean

            If mfi.FieldItemDef.TableName <> Me.DataTableName Then
                errmsg = String.Format("Field {0} from table {1}, cannot be added a table definition for {2}", mfi.FieldItemDef.ColumnName, mfi.FieldItemDef.TableName, Me.DataTableName)
                Return False
            End If

            If Me.GroupFieldList Is Nothing Then
                Me.GroupFieldList = New ObservableCollection(Of MergeFieldItem)
            End If

            Dim exists As Boolean = False
            For Each mf As MergeFieldItem In GroupFieldList
                If mf.FieldName = mfi.FieldName Then
                    exists = True
                    Exit For
                End If
            Next

            If Not exists Then
                Me.GroupFieldList.Add(mfi)
                Return True
                'Remark YFC mesti fix tidak bisa di add kolom atau baris
                'Else
                '    If mfi.FieldItemDef.TableName.EndsWith("CrossTab") Then
                '        Return True
                '    End If
            End If



            errmsg = String.Format("Field {0} already contained in table", mfi.FieldItemDef.ColumnName)
            Return False
        End Function

        Private Sub RecordParameterList(ByVal plist As IList(Of DatasetParameter))
            If Not plist Is Nothing AndAlso plist.Count > 0 Then
                ParameterList = New List(Of DatasetParameter)
                For Each dp As DatasetParameter In plist
                    ParameterList.Add(New DatasetParameter(dp.ParameterKey, dp.ParameterDescription, dp.Include))
                Next

                DisplayParameters = True
            Else
                DisplayParameters = False
            End If

        End Sub

        ''YFC 20141020
        'Private Sub RecordReportParameterList(ByVal preportlist As IList(Of ReportParameter))
        '    If Not preportlist Is Nothing AndAlso preportlist.Count > 0 Then
        '        ReportParameterList = New List(Of ReportParameter)
        '        For Each dp As ReportParameter In preportlist
        '            ReportParameterList.Add(New ReportParameter(dp.HoleIdKey, dp.OrganicTable, dp.OrganicChart, dp.OrganicPlot, dp.MineralogyTable, dp.MineralogyChart, dp.MineralogyPlot, dp.BrittlenessTable, dp.BrittlenessChart, dp.BrittlenessPlot))
        '        Next
        '    End If
        'End Sub

        Public Sub SetTableDefinitionState(ByVal tbl As Table)
            'determine data state
            Me.CurrentTableDefinitionState = TableDefinitionState.Data

            Dim colHeaders As Boolean = True
            For i As Integer = 1 To tbl.Columns.Count
                If tbl.Cells.GetItem(Me.LastRow, i).Text.StartsWith("<<") Then
                    Me.CurrentTableDefinitionState = TableDefinitionState.Definition
                    Exit For
                End If
            Next
        End Sub

        Public Sub ApplyState(ByVal state As State.TableState)
            Me.ColumnHeaders = state.ColumnHeaders
            Me.GroupByColumn = state.GroupByColumn
            Me.SortColumn = state.SortColumn

            Me.UpdateTableDefinitions(state.FieldDefinitionList)
            Me.UpdateParameterList(state.ParameterList)

            ''YFC 20141020
            'Me.UpdateReportParameterList(state.ReportParameterList)
            Me.UpdateGroupFieldDefinitions(state.GroupFieldDefinitionList)
            Me.UpdateLastRow()
        End Sub

        Private Sub UpdateGroupFieldDefinitions(ByVal groupFieldStates As IEnumerable(Of FieldState))
            If groupFieldStates IsNot Nothing Then
                For Each fs In groupFieldStates
                    GroupFieldList.Add(New MergeFieldItem(fs.TextFieldID, New FieldDefinition(fs), False))
                Next
            End If
        End Sub

        Private Sub UpdateLastRow()
            If Me.ColumnHeaders Then
                Me.LastRow = 2
            Else
                Me.LastRow = 1
            End If
        End Sub

        ''YFC 20141020
        'Private Sub UpdateReportParameterList(ByVal reportParameterStates As IEnumerable(Of ReportParameterState))
        '    If reportparameterStates IsNot Nothing Then
        '        If Me.ReportParameterList IsNot Nothing Then
        '            For Each m In From ps In reportParameterStates
        '                          Join p In Me.ReportParameterList
        '                          On ps.HoleIdKey Equals p.HoleIdKey
        '            Next
        '        Else
        '            Me.ReportParameterList = Aggregate ps In reportParameterStates
        '                               Select New ReportParameter(ps.HoleIdKey, ps.OrganicTable, ps.OrganicChart, ps.OrganicPlot, ps.MineralogyTable, ps.MineralogyChart, ps.MineralogyPlot, ps.BrittlenessTable, ps.BrittlenessChart, ps.BrittlenessPlot)
        '                               Into ToList()
        '        End If
        '    End If
        'End Sub

        Private Sub UpdateParameterList(ByVal parameterStates As IEnumerable(Of ParameterState))
            If parameterStates IsNot Nothing Then
                If Me.ParameterList IsNot Nothing Then
                    For Each m In From ps In parameterStates
                                  Join p In Me.ParameterList
                                  On ps.ParameterKey Equals p.ParameterKey

                        m.ps.Include = m.p.Include
                    Next
                Else
                    Me.ParameterList = Aggregate ps In parameterStates
                                       Select New DatasetParameter(ps.ParameterKey, ps.ParameterDescription, ps.Include)
                                       Into ToList()
                End If

                Me.DisplayParameters = parameterStates.Any()
            Else
                Me.DisplayParameters = False
            End If
        End Sub

        Private Sub UpdateTableDefinitions(ByVal fieldStates As IEnumerable(Of FieldState))
            'clear orignal definitions
            Me.TableDefCol.Clear()

            If fieldStates IsNot Nothing Then
                For Each fs In fieldStates
                    Me.TableDefCol.Add(New FieldDefinition(fs))
                Next
            End If
        End Sub

        Public Function XMLTableState() As TableState
            Dim t As New State.TableState(Me)
            Return t
        End Function

        Public Sub FormatTable(ByVal txControl As TextControl, ByVal tab As TXTextControl.Table, Optional ByVal updateHeaders As Boolean = True)
            If Me.IsRepeatingTable Then
                Me.FormatRepeatingTable(txControl, tab, updateHeaders)
            Else
                Me.FormatStandardTable(txControl, tab, updateHeaders)
            End If
        End Sub

        Public Sub AddColumnHeaders(ByVal txControl As TextControl, ByVal tab As TXTextControl.Table)
            Dim colIndex As Integer = 1
            Dim rowIndex As Integer = 1

            For Each td As FieldDefinition In TableDefCol
                tab.Cells.GetItem(rowIndex, colIndex).Text = td.DisplayColumnHeader
                tab.Cells.GetItem(rowIndex + 1, colIndex).Select()
                tab.Cells.GetItem(rowIndex + 1, colIndex).Text = td.Text

                colIndex += 1
            Next

        End Sub

        Private Sub FormatStandardTable(ByVal txControl As TextControl, ByVal tab As TXTextControl.Table, Optional ByVal updateHeaders As Boolean = True)
            Dim colIndex As Integer = 1
            Dim rowIndex As Integer = 1

            For Each td As FieldDefinition In TableDefCol
                If Me.ColumnHeaders Then
                    If updateHeaders Then
                        tab.Cells.GetItem(rowIndex, colIndex).Text = td.DisplayColumnHeader
                    End If
                    tab.Cells.GetItem(rowIndex + 1, colIndex).Select()
                    tab.Cells.GetItem(rowIndex + 1, colIndex).Text = td.Text
                Else
                    tab.Cells.GetItem(rowIndex, colIndex).Select()
                    tab.Cells.GetItem(rowIndex, colIndex).Text = td.Text
                End If
                colIndex += 1
            Next

            Me.UpdateLastRow()
        End Sub

        Private Sub FormatRepeatingTable(ByVal txControl As TextControl, ByVal tab As TXTextControl.Table, Optional ByVal updateHeaders As Boolean = True)
            Me.ColumnHeaders = Not String.IsNullOrEmpty(Me.GroupByColumn)
            Me.UpdateLastRow()

            If Me.GroupFieldList IsNot Nothing Then
                For Each mfi As MergeFieldItem In Me.GroupFieldList
                    Dim txField As TextField = txControl.TextFields.GetItem(mfi.FieldId)
                    If txField IsNot Nothing Then
                        txField.Text = txField.Name
                    End If
                Next
            End If


        End Sub

        Public Function GetBaseClass() As BaseClass
            Return ucBaseEditor.MainWindow.Repository.CurrentWell.GetBaseList(Me.DataTableName)
        End Function

        Private Sub insertMergeField(ByVal fieldText As String, ByVal txControl As TextControl)
            Dim newField As MergeField = New MergeField()

            newField.Name = fieldText
            newField.Text = String.Format("[[{0}]]", fieldText)
            newField.ApplicationField.DoubledInputPosition = True
            newField.ApplicationField.ShowActivated = True
            newField.ApplicationField.Editable = False

            Dim fieldAdded As Boolean = txControl.ApplicationFields.Add(newField.ApplicationField)

            txControl.Selection.Text = "  "
            txControl.Selection.Start = -1

        End Sub

        Public Sub RefreshParameterList(ByVal plist As List(Of DatasetParameter), ByVal dgr As Boolean)
            Dim updatedParameterList = New List(Of DatasetParameter)
            For Each ps As DatasetParameter In plist
                Dim updatedPara As DatasetParameter = New DatasetParameter(ps.ParameterKey, ps.ParameterDescription, ps.Include)
                updatedParameterList.Add(updatedPara)

                '//ARS-20120210 remarked
                ''For Each oldPara As DatasetParameter In plist
                ''    If oldPara.ParameterKey = updatedPara.ParameterKey Then
                ''        updatedPara.Include = oldPara.Include
                ''        Exit For
                ''    End If
                ''Next
            Next

            Me._parameterList = updatedParameterList

            Me.DisplayParameters = Not dgr AndAlso Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any()
        End Sub

        Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
        Private Sub OnPropertyChanged(ByVal propertyName As String)
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
        End Sub

        Public Enum TableDefinitionState
            Data
            Definition
        End Enum

    End Class
End Namespace
