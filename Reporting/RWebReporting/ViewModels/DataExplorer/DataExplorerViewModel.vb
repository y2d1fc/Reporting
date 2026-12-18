Imports RWebObjects
Imports RWebReporting.TextUtility
Imports System.Collections.ObjectModel
Imports System.Data


Namespace ViewModels.DataExplorer
    Public Class DataExplorerViewModel
        Inherits ViewModelBase

        '\\YFC 20120425
        Friend AllowInsertTable As Boolean = True

        

        Public Sub New(ByVal window As IRWebReportingWindow)
            _Window = window
            _Window_CurrentEditorChanged(Me.Window, EventArgs.Empty)
        End Sub

        Private ReadOnly _ApplyDgrParameterToDocument As ICommand = New ApplyDgrParameterToDocumentCommand(Me)
        Public ReadOnly Property ApplyDgrParameterToDocument As ICommand
            Get
                Return _ApplyDgrParameterToDocument
            End Get
        End Property

        Private _CurrentCategoryIsDgr As Boolean
        Public Property CurrentCategoryIsDgr As Boolean
            Get
                Return _CurrentCategoryIsDgr
            End Get
            Set(ByVal value As Boolean)
                If value <> _CurrentCategoryIsDgr Then
                    _CurrentCategoryIsDgr = value
                    Me.NotifyPropertyChanged("CurrentCategoryIsDgr")
                End If
            End Set
        End Property

        Private WithEvents _Editor As ucBaseEditor
        Public Property Editor As ucBaseEditor
            Get
                Return _Editor
            End Get
            Private Set(ByVal value As ucBaseEditor)
                If value IsNot _Editor Then
                    _Editor = value
                    Me.NotifyPropertyChanged("Editor")
                End If
            End Set
        End Property

        Private ReadOnly _InsertCountField As ICommand = New InsertCountFieldCommand(Me)
        Public ReadOnly Property InsertCountField As ICommand
            Get
                Return _InsertCountField
            End Get
        End Property

        '\\YFC 20120418
        Private ReadOnly _InsertSumField As ICommand = New InsertSumFieldCommand(Me)
        Public ReadOnly Property InsertSumField As ICommand
            Get
                Return _InsertSumField
            End Get
        End Property

        Private ReadOnly _InsertField As ICommand = New InsertFieldCommand(Me)
        Public ReadOnly Property InsertField As ICommand
            Get
                Return _InsertField
            End Get
        End Property

        '-------------------------------------------------------------------------------------------------
        'YFC 20131028
        '-------------------------------------------------------------------------------------------------
        Private ReadOnly _InsertFieldDataLine As ICommand = New InsertFieldDataLineCommand(Me)
        Public ReadOnly Property InsertFieldDataLine As ICommand
            Get
                Return _InsertFieldDataLine
            End Get
        End Property
        '-------------------------------------------------------------------------------------------------

        '-------------------------------------------------------------------------------------------------
        'Add YFC 20130701
        '-------------------------------------------------------------------------------------------------
        Private ReadOnly _InsertCustomField As ICommand = New InsertCustomCommand(Me)
        Public ReadOnly Property InsertCustomField As ICommand
            Get
                Return _InsertCustomField
            End Get
        End Property
        '-------------------------------------------------------------------------------------------------

        Private ReadOnly _InsertFormattedTableField As ICommand = New InsertFormattedTableFieldCommand(Me)
        Public ReadOnly Property InsertFormattedTableField As ICommand
            Get
                Return _InsertFormattedTableField
            End Get
        End Property

        Private ReadOnly _InsertGroupedTableField As ICommand = New InsertGroupedTableFieldCommand(Me)
        Public ReadOnly Property InsertGroupedTableField As ICommand
            Get
                Return _InsertGroupedTableField
            End Get
        End Property

        'Add YFC 20120702
        Private ReadOnly _InsertTableCrossTabField As ICommand = New InsertTableCrossTabFieldCommand(Me)
        Public ReadOnly Property InsertTableCrossTabField As ICommand
            Get
                Return _InsertTableCrossTabField
            End Get
        End Property


        'Add YFC 20120705
        Private ReadOnly _InsertTableChartField As ICommand = New InsertTableChartFieldCommand(Me)
        Public ReadOnly Property InsertTableChartField As ICommand
            Get
                Return _InsertTableChartField
            End Get
        End Property


        Private ReadOnly _InsertUnitField As ICommand = New InsertUnitFieldCommand(Me)
        Public ReadOnly Property InsertUnitField As ICommand
            Get
                Return _InsertUnitField
            End Get
        End Property

        Private _IsDgrEnabled As Boolean
        Public Property IsDgrEnabled As Boolean
            Get
                Return _IsDgrEnabled
            End Get
            Set(ByVal value As Boolean)
                If value <> _IsDgrEnabled Then
                    _IsDgrEnabled = value
                    Me.NotifyPropertyChanged("IsDgrEnabled")
                End If
            End Set
        End Property

        Private _Parameters As New ObservableCollection(Of DatasetParameter)()
        Public Property Parameters As ObservableCollection(Of DatasetParameter)
            Get
                Return _Parameters
            End Get
            Set(ByVal value As ObservableCollection(Of DatasetParameter))
                If value IsNot _Parameters Then
                    _Parameters = value
                    Me.NotifyPropertyChanged("Parameters")
                End If
            End Set
        End Property

        'YFC 20141020
        Private _ReportParameters As New ObservableCollection(Of ReportParameter)()
        Public Property ReportParameters As ObservableCollection(Of ReportParameter)
            Get
                Return _ReportParameters
            End Get
            Set(ByVal value As ObservableCollection(Of ReportParameter))
                If value IsNot _ReportParameters Then
                    _ReportParameters = value
                    Me.NotifyPropertyChanged("ReportParameters")
                End If
            End Set
        End Property

        Private ReadOnly _PreviewData As ICommand = New PreviewDataCommand(Me)
        Public ReadOnly Property PreviewData As ICommand
            Get
                Return _PreviewData
            End Get
        End Property

        Private _PreviewList As PreviewListViewModel
        Public Property PreviewList As PreviewListViewModel
            Get
                Return _PreviewList
            End Get
            Set(ByVal value As PreviewListViewModel)
                If value IsNot _PreviewList Then
                    _PreviewList = value
                    Me.NotifyPropertyChanged("PreviewList")
                End If
            End Set
        End Property

        Private ReadOnly _SelectAllFields As ICommand = New SelectAllFieldsCommand(Me)
        Public ReadOnly Property SelectAllFields As ICommand
            Get
                Return _SelectAllFields
            End Get
        End Property

        Private WithEvents _Window As IRWebReportingWindow
        Public ReadOnly Property Window As IRWebReportingWindow
            Get
                Return _Window
            End Get
        End Property

        Public Property SelectedParameter As DatasetParameter
            Get
                Return Me.Parameters.ElementAtOrDefault(Me.SelectedParameterIndex)
            End Get
            Set(ByVal value As DatasetParameter)
                If Not Object.Equals(value, Me.SelectedParameter) Then
                    Me.SelectedParameterIndex = Me.Parameters.IndexOf(value)
                End If
            End Set
        End Property

        Private _SelectedParameterIndex As Integer = -1
        Public Property SelectedParameterIndex As Integer
            Get
                Return _SelectedParameterIndex
            End Get
            Set(ByVal value As Integer)
                If value <> _SelectedParameterIndex Then
                    _SelectedParameterIndex = value
                    Me.NotifyPropertyChanged("SelectedParameterIndex")
                End If
            End Set
        End Property

        Private _ShowParameters As Boolean
        Public Property ShowAnyParameters As Boolean
            Get
                Return _ShowParameters
            End Get
            Set(ByVal value As Boolean)
                If value <> _ShowParameters Then
                    _ShowParameters = value
                    Me.NotifyPropertyChanged("ShowAnyParameters")
                End If
            End Set
        End Property

        Public ReadOnly Property ShowParameterList As Boolean
            Get
                Return Not Me.ShowSingleParameter
            End Get
        End Property

        Public ReadOnly Property ShowSingleParameter As Boolean
            Get
                Return Me.CurrentCategoryIsDgr AndAlso Me.Editor IsNot Nothing AndAlso Me.Editor.TemplateState IsNot Nothing AndAlso Me.Editor.TemplateState.MainDocumentState.DGRTemplate
            End Get
        End Property

        Private _WorkingFieldDefinitionCollection As New ObservableCollection(Of FieldDefinition)()
        Public Property WorkingFieldDefinitionCollection As ObservableCollection(Of FieldDefinition)
            Get
                Return _WorkingFieldDefinitionCollection
            End Get
            Set(ByVal value As ObservableCollection(Of FieldDefinition))
                If value IsNot _WorkingFieldDefinitionCollection Then
                    _WorkingFieldDefinitionCollection = value
                    Me.NotifyPropertyChanged("WorkingFieldDefinitionCollection")
                End If
            End Set
        End Property

        Public Sub Display(ByVal bc As BaseClass)
            Me.ClearParameterList()

            Dim cat = Me.Window.Repository.CurrentWell.GetCategory(bc.InternalName)

            If cat IsNot Nothing AndAlso cat.ISDGRCategory Then
                Me.CurrentCategoryIsDgr = True
                If Me.Editor IsNot Nothing AndAlso Me.Editor.DefaultDGRParameter IsNot Nothing Then
                    For Each dp In cat.DatasetParameterList
                        dp.Include = (dp.ParameterKey = Me.Editor.DefaultDGRParameter.ParameterKey)
                    Next
                End If

                Me.SetUpParameters(bc, cat)
            Else
                Me.CurrentCategoryIsDgr = False

                Me.SetUpParameters(bc)
            End If

            Me.WorkingFieldDefinitionCollection = FieldDefinition.GenerateDefinitions(bc)
            Me.SetUpColumnHeaderWithUnit()
            Me.ShowPreview()
        End Sub

        Public Sub Display(ByVal bp As BaseProperty)
            Me.ClearParameterList()
            Me.SetUpParameters(bp.TheBaseClass)

            Me.WorkingFieldDefinitionCollection = FieldDefinition.GenerateDefinitions(bp)
            Me.SetUpColumnHeaderWithUnit()
            Me.ShowPreview()
        End Sub

        Public Sub ClearParameterList()
            Me.WorkingFieldDefinitionCollection.Clear()
            Me.PreviewList = Nothing
            Me.ShowAnyParameters = False
            Me.Parameters.Clear()
        End Sub

        Private Sub SetUpParameters(ByVal bc As BaseClass, ByVal cat As ReportCategory)
            If cat.DatasetParameterList IsNot Nothing Then

                For Each classDP In bc.DatasetParameterList
                    classDP.Include = False
                Next

                For Each x In From dp In cat.DatasetParameterList
                              Join classDP In bc.DatasetParameterList
                              On dp.ParameterKey Equals classDP.ParameterKey

                    x.classDP.Include = x.dp.Include
                Next

                Me.Parameters = New ObservableCollection(Of DatasetParameter)(bc.DatasetParameterList)

                ''YFC 20141020
                'Me.ReportParameters = New ObservableCollection(Of ReportParameter)(bc.ReportParameterList)

                Me.SelectedParameter = Aggregate dp In cat.DatasetParameterList
                                       Where dp.Include
                                       Into FirstOrDefault()

                Me.ShowAnyParameters = True
            End If
        End Sub

        Public Sub SetUpParameters(ByVal bc As BaseClass)
            If bc.DatasetParameterList IsNot Nothing Then
                Me.Parameters = New ObservableCollection(Of DatasetParameter)(bc.DatasetParameterList)

                ''YFC 20141020
                'Me.ReportParameters = New ObservableCollection(Of ReportParameter)(bc.ReportParameterList)

                Me.ShowAnyParameters = True
            End If
        End Sub

        Public Sub SetUpColumnHeaderWithUnit()
            '//ARS-Task999g - check here about unit for Post Drill TVDRT

            If Me.WorkingFieldDefinitionCollection IsNot Nothing Then
                For Each def As FieldDefinition In Me.WorkingFieldDefinitionCollection
                    If Not String.IsNullOrEmpty(def.LookupKey) Then
                        Dim label As String = Me.Window.Repository.Convertor.GetLabel(def.LookupKey, Me.Window.CurrentUOMType)
                        If Not String.IsNullOrEmpty(label) AndAlso label.Length <> 0 Then
                            def.Suffix = String.Format("({0})", label)
                        Else
                            def.Suffix = String.Empty
                        End If
                    End If
                Next
            End If
        End Sub

        Public Sub ShowPreview()
            If Me.WorkingFieldDefinitionCollection IsNot Nothing AndAlso Me.WorkingFieldDefinitionCollection.Any() Then
                Dim tmpTable = Me.SetUpListView(Me.WorkingFieldDefinitionCollection)
                Me.LoadPreviewData(Me.WorkingFieldDefinitionCollection(0).TableName, tmpTable)
            End If
        End Sub

        Private Function SetUpListView(ByVal list As IEnumerable(Of FieldDefinition)) As DataTable
            Dim columns = From item In list
                          Where item.Include
                          Select New DataColumn(item.ColumnName, GetType(String)) With {.Caption = item.DisplayColumnHeader}

            Dim tbl As New DataTable(list(0).TableName)
            For Each column In columns
                tbl.Columns.Add(column)
            Next
            Return tbl
        End Function

        Private Sub LoadPreviewData(ByVal tblName As String, ByVal tmpTable As DataTable)
            Application.Current.MainWindow.Cursor = Cursors.Wait

            Dim bc As BaseClass = Me.Window.Repository.CurrentWell.GetBaseList(tblName)

            ''//YFC 20120417
            Dim dblHornerTemp() As Double
            Dim dblWaterDepth() As Double
            Dim dblLoogersDepth() As Double
            Dim dblTemperature() As Double
            Dim dblHornerTempMod() As Double
            Dim dblShellTemp() As Double
            Dim dblGradHorner() As Double
            Dim dblGradHornerMod() As Double
            Dim dblGradShell() As Double

            If bc IsNot Nothing Then
                ReDim dblHornerTemp(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblWaterDepth(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblLoogersDepth(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblTemperature(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblHornerTempMod(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblShellTemp(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblGradHorner(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblGradHornerMod(bc.PropertyList(0).BaseValues.Count - 1)
                ReDim dblGradShell(bc.PropertyList(0).BaseValues.Count - 1)

                Const cHornerModTemp As String = "HornerModTemp"
                Const cAverageBHT As String = "AverageBHT"
                Const cGradHorderMod As String = "GradHorderMod"
                Const cWmAuto As String = "FilterKey"
                Const cAverageGrad As String = "AverageGrad"



                ''//YFC 20120417
                If tblName = "GeothermalGradient" Or tblName = "GeothermalGradientCorrection" Or tblName = "GeothermalGradientNormalize" Then
                    For intCount As Integer = 0 To bc.PropertyList(0).BaseValues.Count - 1
                        Dim dblValue As Double
                        If bc.PropertyList(0).BaseValues(intCount).BaseValue Is Nothing Then
                            dblHornerTemp(intCount) = 0
                            dblHornerTempMod(intCount) = 0
                        Else
                            dblValue = CDbl(bc.PropertyList(0).BaseValues(intCount).BaseValue)
                            Me.Window.Repository.Convertor.GetValue("Wireline_Pressure_Data_TableGauge_Temperature", dblValue, Me.Window.CurrentUOMType, dblHornerTemp(intCount))
                            dblHornerTempMod(intCount) = GeothermalGradient.getNewValue(cHornerModTemp, dblHornerTemp(intCount))
                        End If
                        If bc.PropertyList(2).BaseValues(intCount).BaseValue Is Nothing Then
                            dblShellTemp(intCount) = 0
                        Else
                            dblValue = CDbl(bc.PropertyList(2).BaseValues(intCount).BaseValue)
                            Me.Window.Repository.Convertor.GetValue("Wireline_Header_TableSea_Bed_Temp", dblValue, Me.Window.CurrentUOMType, dblShellTemp(intCount))
                        End If
                        dblValue = CDbl(bc.PropertyList(4).BaseValues(intCount).BaseValue)
                        Me.Window.Repository.Convertor.GetValue("Well_TableWater_Depth", dblValue, Me.Window.CurrentUOMType, dblWaterDepth(intCount))
                        dblValue = CDbl(bc.PropertyList(5).BaseValues(intCount).BaseValue)
                        Me.Window.Repository.Convertor.GetValue("Wireline_Header_TableLoggers_Depth", dblValue, Me.Window.CurrentUOMType, dblLoogersDepth(intCount))
                        dblValue = CDbl(bc.PropertyList(6).BaseValues(intCount).BaseValue)
                        Me.Window.Repository.Convertor.GetValue("Wireline_Header_TableSea_Bed_Temp", dblValue, Me.Window.CurrentUOMType, dblTemperature(intCount))

                        If bc.PropertyList(7).BaseValues(intCount).BaseValue Is Nothing Then
                            dblGradHorner(intCount) = 0
                            dblGradHornerMod(intCount) = 0
                        Else
                            dblValue = CDbl(bc.PropertyList(7).BaseValues(intCount).BaseValue)
                            Me.Window.Repository.Convertor.GetValue("Wireline_Header_TableGeoGradient", dblValue, Me.Window.CurrentUOMType, dblGradHorner(intCount))
                            dblGradHornerMod(intCount) = GeothermalGradient.getNewValue(cGradHorderMod, 0, dblWaterDepth(intCount), dblLoogersDepth(intCount), dblTemperature(intCount), dblHornerTempMod(intCount))
                        End If
                        If bc.PropertyList(9).BaseValues(intCount).BaseValue Is Nothing Then
                            dblGradShell(intCount) = 0
                        Else
                            dblValue = CDbl(bc.PropertyList(9).BaseValues(intCount).BaseValue)
                            Me.Window.Repository.Convertor.GetValue("Wireline_Header_TableGeoGradient", dblValue, Me.Window.CurrentUOMType, dblGradShell(intCount))
                        End If
                    Next
                End If
                ''//=================================

                Dim recordCount = bc.PropertyList(0).BaseValues.Count

                For i As Integer = 0 To recordCount - 1
                    Dim index = i

                    Dim r As DataRow = tmpTable.NewRow

                    Dim values = From item In Me.WorkingFieldDefinitionCollection
                                 Where item.Include
                                 Join bp In bc.PropertyList
                                 On item.ColumnName Equals bp.PropertyName
                                 Select LookupKey = bp.LookupKey,
                                        BaseValue = bp.BaseValues(index).BaseValue,
                                        BaseKey = bp.BaseValues(index).BaseKey,
                                        Item = item
                                 Where Me.ShouldApplyFilter(bc, BaseKey)

                    For Each x In values
                        If Not String.IsNullOrEmpty(x.LookupKey) Then
                            Dim newValue As Double
                            Me.Window.Repository.Convertor.GetValue(x.LookupKey, CDbl(x.BaseValue), Me.Window.CurrentUOMType, newValue)
                            If tblName = "GeothermalGradient" Or tblName = "GeothermalGradientCorrection" Or tblName = "GeothermalGradientNormalize" Then
                                ''//YFC 20120417
                                If x.Item.ColumnName = cHornerModTemp Then
                                    newValue = dblHornerTempMod(i)
                                ElseIf x.Item.ColumnName = cAverageBHT Then
                                    newValue = (dblHornerTemp(i) + dblHornerTempMod(i) + dblShellTemp(i)) / 3
                                ElseIf x.Item.ColumnName = cGradHorderMod Then
                                    newValue = dblGradHornerMod(i)
                                ElseIf x.Item.ColumnName = cAverageGrad Then
                                    newValue = (dblGradHorner(i) + dblGradHornerMod(i) + dblGradShell(i)) / 3
                                End If
                                ''//=================================
                                If x.BaseValue Is Nothing Then
                                    r(x.Item.ColumnName) = "N/A"
                                Else
                                    r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                End If


                            Else
                                If x.BaseValue Is Nothing Then
                                    r(x.Item.ColumnName) = x.Item.GetFormattedValue(x.BaseValue)
                                Else
                                    r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                End If

                            End If
                        Else
                            If tblName = "GeothermalGradient" Or tblName = "GeothermalGradientCorrection" Or tblName = "GeothermalGradientNormalize" Then
                                Dim newValue As Double
                                ''//YFC 20120417
                                If x.Item.ColumnName = cHornerModTemp Then
                                    newValue = dblHornerTempMod(i)
                                    If x.BaseValue Is Nothing Then
                                        r(x.Item.ColumnName) = "N/A"
                                    Else
                                        r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                    End If

                                ElseIf x.Item.ColumnName = cAverageBHT Then
                                    newValue = (dblHornerTemp(i) + dblHornerTempMod(i) + dblShellTemp(i)) / 3
                                    If x.BaseValue Is Nothing Then
                                        r(x.Item.ColumnName) = "N/A"
                                    Else
                                        r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                    End If

                                ElseIf x.Item.ColumnName = cGradHorderMod Then
                                    newValue = dblGradHornerMod(i)
                                    If x.BaseValue Is Nothing Then
                                        r(x.Item.ColumnName) = "N/A"
                                    Else
                                        r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                    End If
                                ElseIf x.Item.ColumnName = cAverageGrad Then
                                    newValue = (dblGradHorner(i) + dblGradHornerMod(i) + dblGradShell(i)) / 3
                                    If x.BaseValue Is Nothing Then
                                        r(x.Item.ColumnName) = "N/A"
                                    Else
                                        r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                    End If

                                ElseIf x.Item.ColumnName = cWmAuto Then
                                    r(x.Item.ColumnName) = x.Item.GetFormattedValue(x.BaseValue)
                                Else
                                    newValue = CDbl(x.BaseValue)
                                    If x.BaseValue Is Nothing Then
                                        r(x.Item.ColumnName) = "N/A"
                                    Else
                                        r(x.Item.ColumnName) = x.Item.GetFormattedValue(newValue)
                                    End If

                                End If
                                ''//=================================
                            Else
                                r(x.Item.ColumnName) = x.Item.GetFormattedValue(x.BaseValue)
                            End If
                        End If
                    Next

                    If values.Any() Then
                        tmpTable.Rows.Add(r)
                    End If
                Next
            End If
            Me.PreviewList = PreviewListViewModel.Create(tmpTable)
            Application.Current.MainWindow.Cursor = Cursors.Arrow
        End Sub

        Private Function ShouldApplyFilter(ByVal bc As BaseClass, ByVal inKey As String) As Boolean
            Return (bc.DatasetParameterList Is Nothing OrElse
                Not bc.DatasetParameterList.Any() OrElse
                Aggregate dp In bc.DatasetParameterList
                Into Any(dp.Include AndAlso dp.ParameterKey = inKey))
        End Function

        Private Sub _Window_CurrentEditorChanged(ByVal sender As Object, ByVal e As EventArgs) Handles _Window.CurrentEditorChanged
            Me.Editor = Me.Window.GetCurrentEditor()
        End Sub

        Private Sub DataExplorerViewModel_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles Me.PropertyChanged
            Select Case e.PropertyName
                Case "SelectedParameterIndex"
                    Me.NotifyPropertyChanged("SelectedParameter")
                    Me.OnSelectedParameterIndexChanged()
                Case "CurrentCategoryIsDgr"
                    Me.NotifyPropertyChanged("ShowSingleParameter")
                Case "Editor"
                    Me.NotifyPropertyChanged("ShowSingleParameter")
                Case "ShowSingleParameter"
                    Me.NotifyPropertyChanged("ShowParameterList")
                Case "Parameters"
                    Me.OnParametersChanged()
            End Select
        End Sub

        Private Sub OnSelectedParameterIndexChanged()
            If Me.SelectedParameter IsNot Nothing Then

                If Me.Editor IsNot Nothing Then
                    If Not Me.Editor.TemplateState Is Nothing AndAlso Me.Editor.TemplateState.MainDocumentState.DocType = ucBaseEditor.DocumentType.MasterTemplate Then
                        Me.Editor.DefaultDGRParameter = Me.SelectedParameter
                    End If
                End If

                Dim selectedDP As DatasetParameter = Me.SelectedParameter
                selectedDP.Include = True

                For Each dp In Me.Parameters
                    If dp.ParameterKey = selectedDP.ParameterKey Then
                        dp.Include = True
                    Else
                        dp.Include = False
                    End If
                Next

                If Not Me.WorkingFieldDefinitionCollection Is Nothing Then
                    Dim baseTableName As String = String.Empty
                    For Each item As FieldDefinition In Me.WorkingFieldDefinitionCollection
                        baseTableName = item.TableName
                        Exit For
                    Next
                    If Not String.IsNullOrEmpty(baseTableName) Then
                        Dim cat As ReportCategory = Me.Window.Repository.CurrentWell.GetCategory(baseTableName)
                        If Not cat Is Nothing Then
                            Dim msg As New UpdateParametersMessage
                            msg.SelectedCategory = cat
                            Dim plist As List(Of DatasetParameter) = Nothing
                            If Me.Parameters IsNot Nothing Then
                                plist = Me.Parameters.ToList()
                            End If
                            msg.ParameterList = plist
                            If Me.Parameters IsNot Nothing Then
                                RWebReporting.RWebReportingWindow.UpdateDocumentParametersCommand.Execute(msg, Application.Current.MainWindow)
                            End If
                        End If
                    End If

                    Me.ShowPreview()
                End If
            End If
        End Sub

        Private Sub OnParametersChanged()
            If Me.Parameters.Count = 1 Then
                Dim singleParameter = Me.Parameters.Single()
                singleParameter.Include = True
            End If
        End Sub

        Private Class ApplyDgrParameterToDocumentCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)

                If Not Me.Model.WorkingFieldDefinitionCollection Is Nothing AndAlso Me.Model.WorkingFieldDefinitionCollection.Count > 0 Then
                    Dim baseTableName As String = String.Empty
                    For Each item As FieldDefinition In Me.Model.WorkingFieldDefinitionCollection
                        baseTableName = item.TableName
                        Exit For
                    Next
                    If Not String.IsNullOrEmpty(baseTableName) Then
                        Dim cat As ReportCategory = Me.Model.Window.Repository.CurrentWell.GetCategory(baseTableName)
                        If Not cat Is Nothing Then

                            Dim msg As New UpdateParametersMessage
                            msg.SelectedCategory = cat

                            Dim plist As List(Of DatasetParameter) = Nothing
                            If Me.Model.Parameters IsNot Nothing Then
                                plist = Me.Model.Parameters.ToList()
                            End If
                            msg.ParameterList = plist

                            RWebReportingWindow.UpdateDocumentParametersCommand.Execute(msg, Application.Current.MainWindow)
                        End If
                    End If
                End If
            End Sub
        End Class
        Private Class InsertCountFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection Is Nothing OrElse Not Me.Model.WorkingFieldDefinitionCollection.Any() Then
                    Exit Sub
                End If

                Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)({Me.Model.WorkingFieldDefinitionCollection.FirstOrDefault(Function(item) item.Include)})

                If Not selectedFieldDefinitions.Any() Then
                    MsgBox("No field has been selected.")
                    Exit Sub
                End If

                Dim plist As List(Of DatasetParameter) = Nothing
                If Me.Model.Parameters IsNot Nothing Then
                    plist = Me.Model.Parameters.ToList()
                End If

                Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Field, selectedFieldDefinitions, plist) With {.IsCountField = True}

                RWebReportingWindow.InsertFieldItemCommand.Execute(msg, Application.Current.MainWindow)

                'reset the selected fields
                For Each item In Me.Model.WorkingFieldDefinitionCollection
                    item.Include = False
                Next

            End Sub
        End Class

        '//YFC 20120418
        Private Class InsertSumFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection Is Nothing OrElse Not Me.Model.WorkingFieldDefinitionCollection.Any() Then
                    Exit Sub
                End If

                Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)({Me.Model.WorkingFieldDefinitionCollection.FirstOrDefault(Function(item) item.Include)})

                If Not selectedFieldDefinitions.Any() Then
                    MsgBox("No field has been selected.")
                    Exit Sub
                End If

                Dim plist As List(Of DatasetParameter) = Nothing
                If Me.Model.Parameters IsNot Nothing Then
                    plist = Me.Model.Parameters.ToList()
                End If

                Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Field, selectedFieldDefinitions, plist) With {.IsSumField = True}

                RWebReportingWindow.InsertFieldItemCommand.Execute(msg, Application.Current.MainWindow)

                'reset the selected fields
                For Each item In Me.Model.WorkingFieldDefinitionCollection
                    item.Include = False
                Next

            End Sub
        End Class
        Private Class InsertFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection Is Nothing OrElse Not Me.Model.WorkingFieldDefinitionCollection.Any() Then
                    Exit Sub
                End If

                Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)({Me.Model.WorkingFieldDefinitionCollection.FirstOrDefault(Function(item) item.Include)})

                If Not selectedFieldDefinitions.Any() Then
                    MessageBox.Show("No field has been selected.")
                    Exit Sub
                End If

                Dim plist As List(Of DatasetParameter) = Nothing
                If Me.Model.Parameters IsNot Nothing Then
                    plist = Me.Model.Parameters.ToList()
                End If

                Dim msg As New InsertItemMessage(InsertItemMessage.ItemType.Field, selectedFieldDefinitions, plist)

                msg.IsDataLine = False

                RWebReporting.RWebReportingWindow.InsertFieldItemCommand.Execute(msg, Application.Current.MainWindow)

                'reset the selected fields
                For Each item In Me.Model.WorkingFieldDefinitionCollection
                    item.Include = False
                Next

            End Sub
        End Class

        Private Class InsertFieldDataLineCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection Is Nothing OrElse Not Me.Model.WorkingFieldDefinitionCollection.Any() Then
                    Exit Sub
                End If

                Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)({Me.Model.WorkingFieldDefinitionCollection.FirstOrDefault(Function(item) item.Include)})

                If Not selectedFieldDefinitions.Any() Then
                    MessageBox.Show("No field has been selected.")
                    Exit Sub
                End If

                Dim plist As List(Of DatasetParameter) = Nothing
                If Me.Model.Parameters IsNot Nothing Then
                    plist = Me.Model.Parameters.ToList()
                End If

                Dim msg As New InsertItemMessage(InsertItemMessage.ItemType.Field, selectedFieldDefinitions, plist)

                msg.IsDataLine = True

                RWebReporting.RWebReportingWindow.InsertFieldItemCommand.Execute(msg, Application.Current.MainWindow)

                'reset the selected fields
                For Each item In Me.Model.WorkingFieldDefinitionCollection
                    item.Include = False
                Next

            End Sub
        End Class

        '--------------------------------------------------------------------------------------------------------
        'Add YFC 20130701
        '--------------------------------------------------------------------------------------------------------
        Private Class InsertCustomCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Dim fieldDefinition = New FieldDefinition
                Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)

                With fieldDefinition
                    .AppendSuffix = False
                    .Position = 0
                    .ColumnHeader = "Custom Field"
                    .ColumnName = "CustomField"
                    .Include = True
                    .Mapped = True
                    .TableName = "CustomField"
                    .Text = "<<CustomField>>"
                End With

                selectedFieldDefinitions.Add(fieldDefinition)

                If Not selectedFieldDefinitions.Any() Then
                    MessageBox.Show("No field has been selected.")
                    Exit Sub
                End If

                Dim msg As New InsertItemMessage(InsertItemMessage.ItemType.CustomField, selectedFieldDefinitions, Nothing)

                RWebReportingWindow.InsertCustomFieldItemCommand.Execute(msg, Application.Current.MainWindow)
            End Sub
        End Class
        '--------------------------------------------------------------------------------------------------------

        Private Class InsertFormattedTableFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean


                '\\YFC 20120425
                If MyBase.Model.AllowInsertTable Then
                    Return True
                Else
                    Return False
                End If

            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.PreviewList IsNot Nothing Then
                    Dim colIndex As Integer
                    For Each col In Me.Model.PreviewList.Columns
                        Dim boundProperty As String = col.ColumnName

                        Dim definition = Aggregate def In Me.Model.WorkingFieldDefinitionCollection
                                         Where def.Include AndAlso def.ColumnName.Equals(boundProperty)
                                         Into FirstOrDefault()

                        If definition IsNot Nothing Then
                            definition.Position = colIndex
                        End If

                        colIndex += 1
                    Next

                    Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)(From td In Me.Model.WorkingFieldDefinitionCollection
                                                                                                Where td.Include
                                                                                                Order By td.Position)

                    If selectedFieldDefinitions.Count = 0 Then
                        MessageBox.Show("No columns have been selected.")
                        Return
                    End If


                    Dim groupWindow = New GroupDefinitionWindow()
                    groupWindow.Owner = Application.Current.MainWindow
                    groupWindow.cboSortBy.ItemsSource = Me.Model.WorkingFieldDefinitionCollection
                    groupWindow.txtGroupDesc.Visibility = Visibility.Collapsed
                    groupWindow.spGroup.Visibility = Visibility.Collapsed

                    If groupWindow.ShowDialog() Then
                        Dim plist As List(Of DatasetParameter) = Nothing
                        If Me.Model.Parameters IsNot Nothing Then
                            plist = Me.Model.Parameters.ToList()
                        End If

                        ''YFC 20141020
                        'Dim preportlist As List(Of ReportParameter) = Nothing
                        'If Me.Model.ReportParameters IsNot Nothing Then
                        '    preportlist = Me.Model.ReportParameters.ToList()
                        'End If

                        Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Table, selectedFieldDefinitions, plist) ', preportlist)
                        msg.RepeatingTable = True

                        If groupWindow.rbgroupYes.IsChecked Then
                            msg.GroupColumnName = "Grouped"
                        Else
                            msg.GroupColumnName = String.Empty
                        End If

                        msg.FormattedTable = True
                        'Add YFC 20100706
                        msg.TableType = MergeTableType.FormattedTable
                        msg.SortColumnName = groupWindow.txtSortDefinition.Text
                        msg.TableDatabaseName = selectedFieldDefinitions(0).TableName 'YFC 20130313
                        'If selectedFieldDefinitions.Count > 0 Then
                        '    msg.TableDatabaseName = selectedFieldDefinitions(0).TableName 'YFC 20130313
                        'End If

                        RWebReportingWindow.InsertTableItemCommand.Execute(msg, Application.Current.MainWindow)
                    End If
                End If
            End Sub
        End Class
        Private Class InsertGroupedTableFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean


                '\\YFC 20120425
                If MyBase.Model.AllowInsertTable Then
                    Return True
                Else
                    Return False
                End If
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection IsNot Nothing AndAlso Me.Model.WorkingFieldDefinitionCollection.Any() Then
                    If Me.Model.Editor.LivePreview = True Then
                        MessageBox.Show("You cannot insert a repeating table in live preview mode, switch live preview off prior to insert", "R-Web")
                        Exit Sub
                    End If


                    Dim groupWindow As New GroupDefinitionWindow()
                    groupWindow.Owner = Application.Current.MainWindow
                    groupWindow.cboSortBy.ItemsSource = Me.Model.WorkingFieldDefinitionCollection

                    If groupWindow.ShowDialog = True Then
                        Dim selectedFieldDefinitions As New ObservableCollection(Of FieldDefinition)()
                        Dim plist As List(Of DatasetParameter) = Nothing
                        If Me.Model.Parameters IsNot Nothing Then
                            plist = Me.Model.Parameters.ToList()
                        End If
                        Dim msg As New InsertItemMessage(InsertItemMessage.ItemType.Table, selectedFieldDefinitions, plist)
                        msg.RepeatingTable = True
                        'Add YFC 20100706
                        msg.TableType = MergeTableType.TemplatedType
                        If selectedFieldDefinitions.Count > 0 Then
                            msg.TableDatabaseName = selectedFieldDefinitions(0).TableName 'YFC 20130313
                        End If
                        
                        selectedFieldDefinitions.Add(Me.Model.WorkingFieldDefinitionCollection(0))
                        If groupWindow.rbgroupYes.IsChecked Then
                            msg.GroupColumnName = "Grouped"
                        Else
                            msg.GroupColumnName = String.Empty
                        End If

                        '//YFC 20120514 Add Check to footer group
                        If groupWindow.rbfooterYes.IsChecked Then
                            msg.FooterColumnName = "Footer"
                        Else
                            msg.FooterColumnName = String.Empty
                        End If

                        msg.SortColumnName = groupWindow.txtSortDefinition.Text

                        RWebReportingWindow.InsertTableItemCommand.Execute(msg, Application.Current.MainWindow)
                    End If

                End If
            End Sub
        End Class
        'Add YFC 20120702
        Public Class InsertTableCrossTabFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            'Public ReadOnly Property MModel As DataExplorerViewModel
            '    Get
            '        Return Me.Model
            '    End Get
            'End Property

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                If MyBase.Model.AllowInsertTable Then
                    Return True
                Else
                    Return False
                End If
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.PreviewList IsNot Nothing Then

                    'Dim a As ObservableCollection(Of RWebReporting.TextUtility.FieldDefinition) = Me.Model.WorkingFieldDefinitionCollection

                    Dim colIndex As Integer
                    For Each col In Me.Model.PreviewList.Columns
                        Dim boundProperty As String = col.ColumnName

                        Dim definition = Aggregate def In Me.Model.WorkingFieldDefinitionCollection
                                         Where def.Include AndAlso def.ColumnName.Equals(boundProperty)
                                         Into FirstOrDefault()

                        If definition IsNot Nothing Then
                            definition.Position = colIndex
                        End If

                        colIndex += 1
                    Next

                    Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)(From td In Me.Model.WorkingFieldDefinitionCollection
                                                                                                Where td.Include
                                                                                                Order By td.Position)

                    If selectedFieldDefinitions.Count = 0 Then
                        MessageBox.Show("No columns have been selected.")
                        Return
                    End If


                    'Dim groupWindow = New GroupDefinitionWindow()
                    'groupWindow.Owner = Application.Current.MainWindow
                    'groupWindow.cboSortBy.ItemsSource = Me.Model.WorkingFieldDefinitionCollection
                    'groupWindow.txtGroupDesc.Visibility = Visibility.Collapsed
                    'groupWindow.spGroup.Visibility = Visibility.Collapsed

                    Dim plist As List(Of DatasetParameter) = Nothing
                    If Me.Model.Parameters IsNot Nothing Then
                        plist = Me.Model.Parameters.ToList()
                    End If

                    Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Table, selectedFieldDefinitions, plist)
                    msg.RepeatingTable = True
                    msg.GroupColumnName = "Grouped"
                    msg.FormattedTable = True
                    'Add YFC 20100706
                    msg.TableType = MergeTableType.CrossTab
                    msg.TableDatabaseName = selectedFieldDefinitions(0).TableName 'YFC 20130313

                    RWebReportingWindow.InsertTableItemCommand.Execute(msg, Application.Current.MainWindow)
                End If

                'Dim tw As New InsertTableWindow
                'tw.Owner = Application.Current.MainWindow
                'If tw.ShowDialog = True Then
                '    Dim editor As TextUtility.ucBaseEditor = GetCurrentEditor()

                '    Dim defaultRows As Integer = 1
                '    Dim defaultcolumns As Integer = 1


                '    Integer.TryParse(tw.txtRows.Text, defaultRows)
                '    If defaultRows < 1 Then defaultRows = 1

                '    Integer.TryParse(tw.txtColumns.Text, defaultcolumns)
                '    If defaultcolumns < 1 Then defaultcolumns = 1



                '    If Not editor Is Nothing Then
                '        editor.txControl.Focus()
                '        editor.InsertUserTable(defaultRows, defaultcolumns)

                '    End If



                'End If


                'RWebReportingWindow.InsertTableItemCommand.Execute(msg, Application.Current.MainWindow)

                'RWebReportingWindow.InsertTableCommand.CanExecute(
            End Sub
        End Class

        'Add YFC 20120705
        Private Class InsertTableChartFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                If MyBase.Model.AllowInsertTable Then
                    Return True
                Else
                    Return False
                End If
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.PreviewList IsNot Nothing Then
                    Dim colIndex As Integer
                    For Each col In Me.Model.PreviewList.Columns
                        Dim boundProperty As String = col.ColumnName

                        Dim definition = Aggregate def In Me.Model.WorkingFieldDefinitionCollection
                                         Where def.Include AndAlso def.ColumnName.Equals(boundProperty)
                                         Into FirstOrDefault()

                        If definition IsNot Nothing Then
                            definition.Position = colIndex
                        End If

                        colIndex += 1
                    Next

                    Dim selectedFieldDefinitions = New ObservableCollection(Of FieldDefinition)(From td In Me.Model.WorkingFieldDefinitionCollection
                                                                                                Where td.Include
                                                                                                Order By td.Position)

                    If selectedFieldDefinitions.Count = 0 Then
                        MessageBox.Show("No columns have been selected.")
                        Return
                    End If


                    Dim plist As List(Of DatasetParameter) = Nothing
                    If Me.Model.Parameters IsNot Nothing Then
                        plist = Me.Model.Parameters.ToList()
                    End If

                    Dim msg = New InsertItemMessage(InsertItemMessage.ItemType.Table, selectedFieldDefinitions, plist)
                    msg.RepeatingTable = True
                    msg.GroupColumnName = "Grouped"
                    msg.FormattedTable = True
                    'Add YFC 20100706
                    msg.TableType = MergeTableType.Chart
                    msg.TableDatabaseName = selectedFieldDefinitions(0).TableName 'YFC 20130313

                    RWebReportingWindow.InsertTableItemCommand.Execute(msg, Application.Current.MainWindow)
                End If

            End Sub
        End Class
        Private Class InsertUnitFieldCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection Is Nothing OrElse Me.Model.WorkingFieldDefinitionCollection.Count = 0 Then
                    Exit Sub
                End If

                Dim selectedFieldDefinitions As New ObservableCollection(Of FieldDefinition)()

                'get first item
                For Each item As FieldDefinition In Me.Model.WorkingFieldDefinitionCollection
                    If item.Include Then
                        If String.IsNullOrEmpty(item.LookupKey) Then
                            MessageBox.Show(String.Format("No unit of measurement is defined for {0}.", item.ColumnName))
                            Return
                        Else
                            selectedFieldDefinitions.Add(item)
                        End If

                        Exit For
                    End If
                Next

                If selectedFieldDefinitions.Count = 0 Then
                    MessageBox.Show("No field has been selected")
                    Return
                End If

                Dim plist As List(Of DatasetParameter) = Nothing
                If Me.Model.Parameters IsNot Nothing Then
                    plist = Me.Model.Parameters.ToList()
                End If
                Dim msg As New InsertItemMessage(InsertItemMessage.ItemType.Field, selectedFieldDefinitions, plist)
                msg.IsUOMLabelField = True
                RWebReportingWindow.InsertFieldItemCommand.Execute(msg, Application.Current.MainWindow)

                'reset the selected fields
                'get first item
                For Each item As FieldDefinition In Me.Model.WorkingFieldDefinitionCollection
                    item.Include = False
                Next
            End Sub
        End Class
        Private Class PreviewDataCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                Me.Model.ShowPreview()
            End Sub
        End Class
        Private Class SelectAllFieldsCommand
            Inherits ViewModelCommandBase(Of DataExplorerViewModel)

            Public Sub New(ByVal model As DataExplorerViewModel)
                MyBase.New(model)
            End Sub

            Public Overrides Function CanExecute(ByVal parameter As Object) As Boolean
                Return True
            End Function

            Public Overrides Sub Execute(ByVal parameter As Object)
                If Me.Model.WorkingFieldDefinitionCollection IsNot Nothing Then
                    For Each item As FieldDefinition In Me.Model.WorkingFieldDefinitionCollection
                        item.Include = True
                    Next
                    Me.Model.ShowPreview()
                End If
            End Sub
        End Class
    End Class
End Namespace