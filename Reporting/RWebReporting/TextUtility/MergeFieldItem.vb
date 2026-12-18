Option Strict On

Imports RWebObjects
Imports RWebReporting.State
Imports System.ComponentModel

Namespace TextUtility
    Public Class MergeFieldItem
        Implements INotifyPropertyChanged

        Public Property DisplayParameters As Boolean = True

        Public Sub New()

        End Sub

        Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
        Private Sub OnPropertyChanged(ByVal propertyName As String)
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
        End Sub

        Public Sub New(ByVal fieldId As Integer, ByVal message As InsertItemMessage, ByVal isDgr As Boolean, Optional ByVal isCustomField As Boolean = False)
            Me.FieldId = fieldId
            If message.FieldDefCol IsNot Nothing Then
                Dim fieldDef = message.FieldDefCol.FirstOrDefault()
                If fieldDef IsNot Nothing Then
                    Me.FieldItemDef = fieldDef.ReturnCopy()
                    Me.FieldItemDef.TextFieldID = fieldId

                    'if its a UOM lable field update the column def
                    If message.IsUOMLabelField Then
                        Me.FieldItemDef.ColumnName &= "_UOM"
                    ElseIf message.IsCountField Then
                        Me.FieldItemDef.ColumnName &= "_Count"
                        '//YFC 20120418
                    ElseIf message.IsSumField Then
                        Me.FieldItemDef.ColumnName &= "_Sum"
                    End If
                End If
            End If
            Me.RecordParameterList(message.ParameterList)

            'YFC 20120806
            If message.SelectedCategory IsNot Nothing Then
                If message.SelectedCategory.CategoryName IsNot Nothing Then
                    If message.SelectedCategory.CategoryName = "Daily Geological Report" Then
                        Me.DisplayParameters = Not isDgr
                        'Else
                        '    Me.DisplayParameters = True
                    End If
                End If
            End If

            If isCustomField Then
                'YFC 20121203
                Me.CustomFieldDropdownTypeList = fillDTypeList()
                Me.CustomFieldTypeKey = "1"
                Me.CustomFieldDropdownObjectList = fillDObjectList()
                Me.CustomFieldObjectKey = "1"
                'Me.CustomFieldCustomParameterList = fillCustomParameterList()
                Me.CustomFieldCustomParameter = String.Empty
                Me.CustomFieldIsCheckedCustom = False
                Me.CustomFieldTableID = 0
            End If


        End Sub

        '--------------------------------------------------------------------------------------------------------------
        'Add YFC 20130701
        '--------------------------------------------------------------------------------------------------------------
        Private _customFieldDropdownTypeList As IList(Of DropdownTypeList) = New List(Of DropdownTypeList)
        Public Property CustomFieldDropdownTypeList() As IList(Of DropdownTypeList)
            Get
                Return _customFieldDropdownTypeList
            End Get
            Set(ByVal value As IList(Of DropdownTypeList))
                If value IsNot _customFieldDropdownTypeList Then
                    _customFieldDropdownTypeList = value
                    OnPropertyChanged("CustomFieldDropdownTypeList")
                End If
            End Set
        End Property

        Private _customFieldDropdownObjectList As IList(Of DropdownObjectList) = New List(Of DropdownObjectList)
        Public Property CustomFieldDropdownObjectList() As IList(Of DropdownObjectList)
            Get
                Return _customFieldDropdownObjectList
            End Get
            Set(ByVal value As IList(Of DropdownObjectList))
                If value IsNot _customFieldDropdownObjectList Then
                    _customFieldDropdownObjectList = value
                    OnPropertyChanged("DropdownObjectList")
                End If
            End Set
        End Property

        Private _customFieldCustomParameter As String
        Public Property CustomFieldCustomParameter() As String
            Get
                Return _customFieldCustomParameter
            End Get
            Set(ByVal value As String)
                _customFieldCustomParameter = value
                OnPropertyChanged("CustomFieldCustomParameter")
            End Set
        End Property

        Private _customFieldObjectKey As String
        Public Property CustomFieldObjectKey() As String
            Get
                Return _customFieldObjectKey
            End Get
            Set(ByVal value As String)
                _customFieldObjectKey = value
                OnPropertyChanged("CustomFieldObjectKey")

            End Set
        End Property

        Private _customFieldTypeKey As String
        Public Property CustomFieldTypeKey() As String
            Get
                Return _customFieldTypeKey
            End Get
            Set(ByVal value As String)
                _customFieldTypeKey = value
                OnPropertyChanged("CustomFieldTypeKey")
            End Set
        End Property

        Private _customFieldIsCheckedCustom As Boolean
        Public Property CustomFieldIsCheckedCustom As Boolean
            Get
                Return _customFieldIsCheckedCustom
            End Get
            Set(ByVal value As Boolean)
                _customFieldIsCheckedCustom = value
                OnPropertyChanged("CustomFieldIsCheckedCustom")
            End Set
        End Property

        Private _customFieldTableID As Integer
        Public Property CustomFieldTableID As Integer
            Get
                Return _customFieldTableID
            End Get
            Set(ByVal value As Integer)
                _customFieldTableID = value
                OnPropertyChanged("CustomFieldDropdownTableID")
            End Set
        End Property

        Private Function fillDObjectList() As List(Of DropdownObjectList)
            Dim pdobjectlist As New List(Of DropdownObjectList)

            'Object
            pdobjectlist.Add(New DropdownObjectList("1", "1", "Well sketch"))
            pdobjectlist.Add(New DropdownObjectList("2", "1", "Time vs Depth"))
            pdobjectlist.Add(New DropdownObjectList("3", "1", "Platform"))
            pdobjectlist.Add(New DropdownObjectList("4", "1", "Survey"))
            pdobjectlist.Add(New DropdownObjectList("5", "1", "Pressure"))
            pdobjectlist.Add(New DropdownObjectList("6", "1", "Horner"))

            pdobjectlist.Add(New DropdownObjectList("7", "1", "Mineralogy Chart"))
            'pdobjectlist.Add(New DropdownObjectList("8", "1", "Organic Chart"))
            pdobjectlist.Add(New DropdownObjectList("9", "1", "Mineralogy Plots"))
            'pdobjectlist.Add(New DropdownObjectList("10", "1", "Organic Plots"))

            pdobjectlist.Add(New DropdownObjectList("11", "1", "TDC"))

            pdobjectlist.Add(New DropdownObjectList("12", "1", "LWD Pie Chart"))
            pdobjectlist.Add(New DropdownObjectList("13", "1", "Wireline Pressure Pie Chart"))
            pdobjectlist.Add(New DropdownObjectList("14", "1", "Wireline Logging Pie Chart"))

            'Add YFC20230905 === Add Company Logo ========================
            pdobjectlist.Add(New DropdownObjectList("15", "1", "Company Logo Header"))
            pdobjectlist.Add(New DropdownObjectList("16", "1", "Company Logo Footer"))
            'Add YFC20230905 === Add Company Logo ========================


            Return pdobjectlist
        End Function

        Private Function fillDTypeList() As List(Of DropdownTypeList)
            Dim pdtypelist As New List(Of DropdownTypeList)

            'Type
            pdtypelist.Add(New DropdownTypeList("1", "Graphic"))

            Return pdtypelist
        End Function
        '--------------------------------------------------------------------------------------------------------------


        Public Sub New(ByVal fieldId As Integer, ByVal fieldDefinition As FieldDefinition, ByVal isDgr As Boolean)
            Me.FieldId = fieldId
            If fieldDefinition IsNot Nothing Then
                Me.FieldItemDef = fieldDefinition.ReturnCopy()
                Me.FieldItemDef.TextFieldID = fieldId
            End If

            'YFC 20120531
            Me.DisplayParameters = Not isDgr AndAlso Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any()

        End Sub

        Public Sub New(ByVal fieldId As Integer, ByVal currentState As State.TableState, ByVal isDgr As Boolean)
            Debug.Assert(currentState IsNot Nothing)

            Me.FieldId = fieldId

            If currentState.FieldDefinitionList IsNot Nothing Then
                Me.FieldItemDef = Aggregate fs In currentState.FieldDefinitionList
                                  Select New FieldDefinition(fs)
                                  Into FirstOrDefault()
            End If

            If currentState.ParameterList IsNot Nothing Then
                Me.ParameterList = Aggregate ps In currentState.ParameterList
                                   Select New DatasetParameter(ps.ParameterKey, ps.ParameterDescription, ps.Include)
                                   Into ToList()
            End If

            'YFC 20120531
            Me.DisplayParameters = Not isDgr AndAlso Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any()


            '------------------------------------------------------------------------------------------------------
            'Add YFC 20130701
            '------------------------------------------------------------------------------------------------------
            Me.CustomFieldDropdownTypeList = fillDTypeList()
            Me.CustomFieldTypeKey = currentState.DTypeKey


            Me.CustomFieldDropdownObjectList = fillDObjectList()
            Me.CustomFieldObjectKey = currentState.DObjectKey
            
            Me.CustomFieldCustomParameter = currentState.DCustomParameter
            Me.CustomFieldIsCheckedCustom = currentState.DIsCheckedCustom
            Me.CustomFieldTableID = currentState.DTableID
            '------------------------------------------------------------------------------------------------------

        End Sub

        Public Function State() As String
            Dim t As New State.TableState(Me)
            Return StateHelper.Serialize(t)
        End Function

        Public Function XMLTableState() As TableState
            Dim t As New State.TableState(Me)
            Return t
        End Function

        Public Property FieldItemDef() As FieldDefinition
        Public Property FieldId() As Integer

        Private Sub RecordParameterList(ByVal plist As IList(Of DatasetParameter))
            If plist IsNot Nothing AndAlso plist.Any() Then
                Me.RefreshParameterList(plist, False)
            Else
                Me.DisplayParameters = False
            End If
        End Sub

        Public ReadOnly Property FieldName() As String
            Get
                If Me.FieldItemDef IsNot Nothing Then
                    Return Me.FieldItemDef.ColumnName
                Else
                    Return ""
                End If
            End Get
        End Property

        Public ReadOnly Property DisplayName() As String
            Get
                If Me.FieldItemDef IsNot Nothing Then
                    Return Me.FieldItemDef.ColumnHeader
                Else
                    Return ""
                End If
            End Get
        End Property

        Private _parameterList As IList(Of DatasetParameter) = New List(Of DatasetParameter)
        Public Property ParameterList() As IList(Of DatasetParameter)
            Get
                Return _parameterList
            End Get
            Set(ByVal value As IList(Of DatasetParameter))
                If value IsNot _parameterList Then
                    _parameterList = value
                    OnPropertyChanged("ParameterList")
                End If
            End Set
        End Property

        Public Sub RefreshParameterList(ByVal plist As IList(Of DatasetParameter), ByVal dgr As Boolean)
            Me.ParameterList = plist.Select(Function(ps) New DatasetParameter(ps.ParameterKey, ps.ParameterDescription, ps.Include)).ToList

            Me.DisplayParameters = Me.ParameterList IsNot Nothing AndAlso Me.ParameterList.Any() AndAlso Not dgr

        End Sub
    End Class
End Namespace