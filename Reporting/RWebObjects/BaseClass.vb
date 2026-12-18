Imports RWebObjects.Conversion
Imports System.Reflection
Imports RWebObjects.BaseProperty

<CLSCompliant(True)>
Public MustInherit Class BaseClass
    Protected Sub New(ByVal repository As DataRepository)
        Me.Repository = repository
    End Sub

    Protected Sub New(ByVal repository As DataRepository, ByVal parameterList As List(Of DatasetParameter))
        Me.Repository = repository
        Me.RecordParameterList(parameterList)
    End Sub

    Protected Sub New()

    End Sub

    Public MustOverride ReadOnly Property BaseTableName() As String
    Public MustOverride ReadOnly Property Category() As String
    Public Property DatasetParameterList As New List(Of DatasetParameter)

    Public Property FirstReportParameterList As New List(Of ReportParameter) 'YFC 20141020
    Public MustOverride ReadOnly Property Description() As String
    Public MustOverride ReadOnly Property InternalName() As String
    Public MustOverride ReadOnly Property Lable() As String
    Public Property PropertyList As New List(Of BaseProperty)
    Public Property Repository As DataRepository
    Public Property SQL As String

    'Add YFC 20130903
    'Jaga Convert Agar Tidak Null Value
    '------------------------------------------------------------------------------
    Public Shared Function CToString(ByVal obj As Object) As String
        If obj Is Nothing Then
            Return ""
        End If

        If obj Is DBNull.Value Then
            Return ""
        End If

        Return obj.ToString()
    End Function

    Public Shared Function CToInteger(ByVal obj As Object) As Integer
        If obj Is Nothing Then
            Return 0
        End If

        If obj Is DBNull.Value Then
            Return 0
        End If

        Return CInt(obj)
    End Function

    Public Shared Function CToDouble(ByVal obj As Object) As Double
        If obj Is Nothing Then
            Return 0
        End If

        If obj Is DBNull.Value Then
            Return 0
        End If

        Return CDbl(obj)
    End Function
    '------------------------------------------------------------------------------

    Public Shared Function SqlGUID(ByVal idStr As String) As String
        Dim idTxt As String
        idTxt = Replace(idStr, "{", "")
        idTxt = "'" & Replace(idStr, "}", "") & "'"
        Return idTxt
    End Function

    Public Sub RecordParameterList(ByVal plist As List(Of DatasetParameter))
        Debug.Assert(plist IsNot Nothing)

        Me.DatasetParameterList = Aggregate dp In plist
                                  Select New DatasetParameter(dp.ParameterKey, dp.ParameterDescription)
                                  Into ToList()
    End Sub

    Public Sub RecordReportParameterList(ByVal preportlist As List(Of ReportParameter))
        Debug.Assert(preportlist IsNot Nothing)

        Me.FirstReportParameterList = Aggregate dp In preportlist
                                  Select New ReportParameter(dp.HoleIdKey, dp.OrganicTable, dp.OrganicChart, dp.OrganicPlot,
                                                             dp.MineralogyTable, dp.MineralogyChart, dp.MineralogyPlot,
                                                             dp.BrittlenessTable, dp.BrittlenessChart, dp.BrittlenessPlot)
                                  Into ToList()
    End Sub

    Public Sub LoadData(ByVal dt As DataTable)

        If dt.Rows.Count > 0 Then
            For Each row As DataRow In dt.Rows
                Dim key As String = String.Empty
                If dt.Columns("FilterKey") IsNot Nothing Then
                    key = row.Item("FilterKey").ToString
                End If

                For Each prop As BaseProperty In PropertyList
                    If dt.Columns.Contains(prop.PropertyName) Then
                        If IsDBNull(row.Item(dt.Columns(prop.PropertyName))) Then
                            prop.RecordValue(Nothing, True, key)
                        Else
                            prop.RecordValue(row.Item(dt.Columns(prop.PropertyName)), False, key)
                        End If
                    End If
                Next
            Next
        End If
    End Sub


    Public Sub GenerateDefaultProperties(ByVal dt As DataTable)
        If dt.Columns.Count > 0 Then
            For Each col As DataColumn In dt.Columns
                Dim internalUnitID As Integer = Repository.Convertor.GetInternalUnitID(BaseTableName + col.ColumnName)

                Dim lookupKey As String
                If internalUnitID > 0 Then
                    lookupKey = BaseTableName + col.ColumnName
                Else
                    lookupKey = String.Empty
                End If

                Select Case col.DataType.FullName
                    Case GetType(System.String).FullName
                        Dim newProperty = New StringProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        PropertyList.Add(newProperty)

                    Case GetType(System.Double).FullName
                        Dim newProperty = New DoubleProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "0"
                        PropertyList.Add(newProperty)

                        'YFC Add Type Decimal 20120627
                    Case GetType(System.Decimal).FullName
                        Dim newProperty = New DoubleProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "0"
                        PropertyList.Add(newProperty)

                    Case GetType(System.Int32).FullName, GetType(System.Int16).FullName
                        Dim newProperty = New IntegerProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "0"
                        PropertyList.Add(newProperty)

                    Case GetType(System.Boolean).FullName
                        Dim newProperty = New BooleanProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        PropertyList.Add(newProperty)

                    Case GetType(System.DateTime).FullName
                        Dim newProperty = New DateTimeProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "dd MMM yyyy"
                        PropertyList.Add(newProperty)

                    Case GetType(System.Guid).FullName
                        'just ignore guids for now

                    Case GetType(System.Byte()).FullName
                        'just ignore timestamps for now

                    Case Else

                End Select
            Next
        End If
    End Sub

    Public Sub GenerateFormationsIntervalDefaultProperties(ByVal dt As DataTable)
        If dt.Columns.Count > 0 Then
            For Each col As DataColumn In dt.Columns
                Dim internalUnitID As Integer = Repository.Convertor.GetInternalUnitID(BaseTableName + col.ColumnName)

                Dim lookupKey As String
                If internalUnitID > 0 Then
                    lookupKey = BaseTableName + col.ColumnName
                Else
                    lookupKey = String.Empty
                End If

                Select Case col.DataType.FullName
                    Case GetType(System.String).FullName
                        Dim newProperty = New StringProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        PropertyList.Add(newProperty)

                    Case GetType(System.Double).FullName
                        Dim newProperty = New DoubleProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "0"
                        PropertyList.Add(newProperty)

                        'YFC Add Type Decimal 20120627
                    Case GetType(System.Decimal).FullName
                        Dim newProperty = New DoubleProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "0"
                        PropertyList.Add(newProperty)

                    Case GetType(System.Int32).FullName, GetType(System.Int16).FullName
                        'just ignore userset for now

                    Case GetType(System.Boolean).FullName
                        Dim newProperty = New BooleanProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        PropertyList.Add(newProperty)

                    Case GetType(System.DateTime).FullName
                        Dim newProperty = New DateTimeProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                        newProperty.LookupKey = lookupKey
                        newProperty.ReportFormat = "dd MMM yyyy"
                        PropertyList.Add(newProperty)

                    Case GetType(System.Guid).FullName
                        If col.ColumnName = "MRAuto" Then
                            Dim newProperty = New StringProperty(col.ColumnName, createDisplayName(col.ColumnName), Me)
                            newProperty.LookupKey = lookupKey
                            PropertyList.Add(newProperty)
                        End If
                        'just ignore guids for now

                    Case GetType(System.Byte()).FullName
                        'just ignore timestamps for now

                    Case Else

                End Select
            Next
        End If
    End Sub

    Protected Sub AddDoubleProperty(ByVal propertyName As String, ByVal displayName As String, ByVal dataTable As DataTable)
        Dim column = dataTable.Columns(propertyName)

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = row(column)
                     Select New BaseProperty.ValueObject(value, IsDBNull(value))
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, displayName, Me, values))
        Me.SetLookupKey(propertyName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Protected Sub AddFilteredDoubleProperty(ByVal propertyName As String, ByVal displayName As String, ByVal dataTable As DataTable)
        Dim column = dataTable.Columns(propertyName)

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = row(column), key = row("FilterKey").ToString()
                     Select New BaseProperty.ValueObject(value, IsDBNull(value), key)
                     Into ToList()

        Me.PropertyList.Add(New DoubleProperty(propertyName, displayName, Me, values))
        Me.SetLookupKey(propertyName)
        Me.SetReportFormat(propertyName, "0.0")
    End Sub

    Public Function GenerateCustomDoubleProperty(ByVal targetField As String, ByVal propName As String, ByVal dt As DataTable) As DoubleProperty
        Dim propList As New List(Of BaseProperty.ValueObject)

        If dt.Rows.Count > 0 Then
            For Each r As DataRow In dt.Rows

                Dim key As String = String.Empty
                If Not dt.Columns("FilterKey") Is Nothing Then
                    key = r.Item("FilterKey").ToString
                End If


                If Not IsDBNull(r.Item(dt.Columns(targetField))) Then
                    propList.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(targetField)), False, key))
                Else
                    propList.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(targetField)), True, key))
                End If
            Next


        End If
        Return New DoubleProperty(targetField, propName, Me, propList)

    End Function

    Public Function GenerateCustomDateProperty(ByVal targetField As String, ByVal propName As String, ByVal dt As DataTable) As DateTimeProperty
        Dim propList As New List(Of BaseProperty.ValueObject)

        If dt.Rows.Count > 0 Then
            For Each r As DataRow In dt.Rows

                Dim key As String = String.Empty
                If Not dt.Columns("FilterKey") Is Nothing Then
                    key = r.Item("FilterKey").ToString
                End If


                If Not IsDBNull(r.Item(dt.Columns(targetField))) Then
                    propList.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(targetField)), False, key))
                Else
                    propList.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(targetField)), True, key))
                End If
            Next


        End If
        Return New DateTimeProperty(targetField, propName, Me, propList)

    End Function

    Public Function GenerateCustomDateProperty(ByVal targetField As String, ByVal propName As String, ByVal lstKey As List(Of BaseProperty.ValueObject), ByVal lstValue As List(Of BaseProperty.ValueObject)) As DateTimeProperty
        Dim dt As New DataTable()
        dt.Columns.Add(targetField)
        dt.Columns.Add("FilterKey")

        For intI As Integer = 0 To lstKey.Count - 1
            Dim r As DataRow = dt.NewRow

            r.Item(targetField) = lstValue(intI).BaseValue
            r.Item("FilterKey") = lstKey(intI).BaseValue

            dt.Rows.Add(r)

        Next
        dt.AcceptChanges()
        Return GenerateCustomDateProperty(targetField, propName, dt)
    End Function

    Public Function GenerateCustomIntegerProperty(ByVal targetField As String, ByVal propName As String, ByVal dt As DataTable) As IntegerProperty
        Dim propList As New List(Of BaseProperty.ValueObject)

        If dt.Rows.Count > 0 Then
            For Each r As DataRow In dt.Rows

                Dim key As String = String.Empty
                If Not dt.Columns("FilterKey") Is Nothing Then
                    key = r.Item("FilterKey").ToString
                End If


                If Not IsDBNull(r.Item(dt.Columns(targetField))) Then
                    propList.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(targetField)), False, key))
                Else
                    propList.Add(New BaseProperty.ValueObject(r.Item(dt.Columns(targetField)), True, key))
                End If
            Next


        End If
        Return New IntegerProperty(targetField, propName, Me, propList)

    End Function

    Protected Sub AddStringProperty(ByVal propertyName As String, ByVal displayName As String, ByVal dataTable As DataTable)
        Dim column = dataTable.Columns(propertyName)

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = SafeToString(row(column))
                     Select New BaseProperty.ValueObject(value, value Is Nothing)
                     Into ToList()

        Me.PropertyList.Add(New StringProperty(propertyName, displayName, Me, values))
        Me.SetLookupKey(propertyName)
        Me.SetReportFormat(propertyName, "")
    End Sub

    Protected Sub AddFilteredStringProperty(ByVal propertyName As String, ByVal displayName As String, ByVal dataTable As DataTable)
        Dim column = dataTable.Columns(propertyName)

        Dim values = Aggregate row In dataTable.Rows.Cast(Of DataRow)()
                     Select value = SafeToString(row(column)), key = row("FilterKey").ToString()
                     Select New BaseProperty.ValueObject(value, value Is Nothing, key)
                     Into ToList()

        Me.PropertyList.Add(New StringProperty(propertyName, displayName, Me, values))
        Me.SetLookupKey(propertyName)
        Me.SetReportFormat(propertyName, "")
    End Sub

    Public Function GenerateCustomStringProperty(ByVal targetField As String, ByVal propName As String, ByVal dt As DataTable) As StringProperty
        Dim propList As New List(Of BaseProperty.ValueObject)

        If dt.Rows.Count > 0 Then
            For Each row In dt.Rows.Cast(Of DataRow)()

                Dim key As String = String.Empty
                If Not dt.Columns("FilterKey") Is Nothing Then
                    key = row.Item("FilterKey").ToString
                End If


                If Not IsDBNull(row.Item(dt.Columns(targetField))) Then
                    propList.Add(New BaseProperty.ValueObject(row.Item(dt.Columns(targetField)), False, key))
                Else
                    propList.Add(New BaseProperty.ValueObject(row.Item(dt.Columns(targetField)), True, key))
                End If
            Next


        End If
        Return New StringProperty(targetField, propName, Me, propList)

    End Function

    Public Function GetProperty(ByVal propName As String) As BaseProperty
        Return Aggregate bp In Me.PropertyList
               Into FirstOrDefault(bp.PropertyName.ToLower() = propName.ToLower())
    End Function

    Public Sub SetReportFormat(ByVal propName As String, ByVal format As String)
        Dim bp As BaseProperty = GetProperty(propName)
        If Not bp Is Nothing Then
            bp.ReportFormat = format

        End If
    End Sub

    Public Sub SetColumnHeader(ByVal propName As String, ByVal format As String)
        Dim bp As BaseProperty = GetProperty(propName)
        If Not bp Is Nothing Then
            bp.DisplayName = format

        End If
    End Sub

    Public Sub SetLookupKey(ByVal propName As String, Optional ByVal realPropName As String = "")
        Dim bp As BaseProperty = GetProperty(propName)
        Dim lookupPropertyName As String = propName
        If Not String.IsNullOrEmpty(realPropName) Then
            lookupPropertyName = realPropName
        End If
        If Not bp Is Nothing Then
            Dim internalUnitID As Integer = Repository.Convertor.GetInternalUnitID(BaseTableName + lookupPropertyName)
            If internalUnitID > 0 Then
                bp.LookupKey = BaseTableName + lookupPropertyName
            Else
                bp.LookupKey = String.Empty
            End If
        End If


    End Sub

    Public Sub SetLookupKeyFull(ByVal propName As String, ByVal fortableName As String)
        Dim bp As BaseProperty = GetProperty(propName)
        Dim lookupPropertyName As String = propName

        If Not bp Is Nothing Then
            Dim internalUnitID As Integer = Repository.Convertor.GetInternalUnitID(fortableName + lookupPropertyName)
            If internalUnitID > 0 Then
                bp.LookupKey = fortableName + lookupPropertyName
            Else
                bp.LookupKey = String.Empty
            End If
        End If


    End Sub

    Public Sub SetKeyOverride(ByVal propName As String, ByVal forlookupkey As String)
        Dim bp As BaseProperty = GetProperty(propName)

        If Not bp Is Nothing Then
            Dim internalUnitID As Integer = Repository.Convertor.GetInternalUnitID(forlookupkey)
            If internalUnitID > 0 Then
                bp.LookupKey = forlookupkey
            Else
                bp.LookupKey = String.Empty
            End If
        End If


    End Sub



    Private Function createDisplayName(ByVal colName As String) As String
        Return colName.Replace("_", " ")
    End Function

    'Update YFC 20130108
    'Add Flag Value
    Public Function createSQLFilter(ByVal columnName As String, Optional ByVal flagFill As Boolean = False) As String
        If flagFill Then
            If Me.DatasetParameterList IsNot Nothing AndAlso Me.DatasetParameterList.Any() Then
                Return String.Format("({0})", String.Join(", ", Me.DatasetParameterList.Select(Function(p) BaseClass.SqlGUID(p.ParameterKey)).ToArray()))
            Else
                Return String.Format("({0})", vbNull)
            End If
        Else
            If Me.DatasetParameterList IsNot Nothing AndAlso Me.DatasetParameterList.Any() Then
                Return String.Format("{0} IN ({1})", columnName, String.Join(", ", Me.DatasetParameterList.Select(Function(p) BaseClass.SqlGUID(p.ParameterKey)).ToArray()))
            Else
                Return String.Format("{0} IN ({1})", columnName, "'00000000-0000-0000-0000-000000000000'")

                'Return "1 = 1"
            End If
        End If
        
    End Function

    Public Function createSQLFilterMulti(ByVal columnName As String, ByVal wellDefn As WellDefinition) As String
        Dim arlString() As String = Nothing
        ReDim arlString(wellDefn.HoleIdMulti.Count - 1)
        For intI As Integer = 0 To wellDefn.HoleIdMulti.Count - 1
            arlString(intI) = "'{" + wellDefn.HoleIdMulti(intI).ToString + "}'"
        Next

        If wellDefn.HoleIdMulti.Count = 0 Then
            Return String.Format("{0} IN ({1})", columnName, String.Join(", ", "'00000000-0000-0000-0000-000000000000'"))
        Else
            Return String.Format("{0} IN ({1})", columnName, String.Join(", ", arlString))
        End If

    End Function

    Public Function createSQLFilterForProperty(ByVal bp As BaseProperty) As String
        Dim tempList As New List(Of String)
        Dim keyString As String = "('')"
        If bp Is Nothing OrElse bp.BaseValues.Count = 0 Then
            Return keyString
        End If

        keyString = "("
        For Each p As ValueObject In bp.BaseValues
            If Not tempList.Contains(p.BaseKey) Then
                tempList.Add(p.BaseKey)

                If keyString.Length > 1 Then
                    keyString += ", "
                End If
                keyString += BaseClass.SqlGUID(p.BaseKey)
            End If



        Next
        keyString += ")"
        Return keyString

    End Function

    Public Function GetBatchDrilling(ByVal rep As RWebObjects.DataRepository, ByVal wellId As String) As Boolean
        Dim result As Boolean = False
        Dim sql = <temp>
                      select 
                            IsBatchDrilling 
                      from Well_Table 
                      where Seq = <%= SqlGUID(wellId) %>
                  </temp>.Value

        Dim dt = rep.GetDataTable(sql)
        If dt.Rows.Count > 0 Then
            For i As Integer = 0 To dt.Rows.Count - 1
                result = CBool(dt.Rows(i)("IsBatchDrilling"))
            Next
        End If

        Return result
    End Function

    Public Function GetDateOnLocation(ByVal rep As RWebObjects.DataRepository, ByVal holeId As String) As Object
        Dim result As Object = Nothing
        Dim sql = <temp>
                        select top 1 
                            Date_Time_On_Location  as Date_on_Location 
                        from Drilling_Rig 
                        where HoleId = <%= SqlGUID(holeId) %> and not Date_Time_On_Location is null Order By Phase DESC
                    </temp>.Value

        Dim dt = rep.GetDataTable(sql)
        If dt.Rows.Count > 0 Then
            For i As Integer = 0 To dt.Rows.Count - 1
                result = dt.Rows(i)("Date_on_Location")
            Next
        End If

        Return result
    End Function

    Public Function GetDateOnSpud(ByVal rep As RWebObjects.DataRepository, ByVal holeId As String) As Object
        Dim result As Object = Nothing
        Dim sql = <temp>
                        select Top 1 
                            Start_Section_Date as 'Spud_Date' 
                        from Drilling_Phase where HoleId = <%= SqlGUID(holeId) %> And IsSpud = 1 
                        Order By Start_Section_Date DESC
                    </temp>.Value

        Dim dt = rep.GetDataTable(sql)
        If dt.Rows.Count > 0 Then
            For i As Integer = 0 To dt.Rows.Count - 1
                result = dt.Rows(i)("Spud_Date")
            Next
        End If

        Return result
    End Function

    Public Function GetDate(ByVal wellDefn As WellDefinition, ByVal sql As String) As DataTable
        Dim dt = Me.Repository.GetDataTable(sql)

        'Generate default properties based on the data table schema
        GenerateDefaultProperties(dt)

        'loop thru and populate data for the default properties
        LoadData(dt)

        Return dt
        
    End Function
End Class
