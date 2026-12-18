Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Wordprocessing
Imports RWebObjects
Imports RWebReporting.TextUtility
Imports System.Data
Imports System.Windows.Forms
Imports TextControlWrapper
Imports TXTextControl
Imports System.Text
Imports <xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
Imports System.IO



Namespace TextUtility
    Public Module Utilities

        Private ReadOnly Property MainWindow As RWebReportingWindow
            Get
                Return CType(Application.Current.MainWindow, RWebReportingWindow)
            End Get
        End Property

        ''---------------- For Advanced Table Only -------------------
        'Public Sub GetHeaderDetailDocWord(ByVal txControl As TextControl, ByVal dataTbl As DataTable, ByVal mergeTbl As MergeTable, ByVal rawDataRows As IEnumerable(Of DataRow))
        '    Dim wordMLStream = Utilities.SaveSelectionAsWordprocessingML(txControl)
        '    Dim totalDoc = WordprocessingDocument.Open(wordMLStream, True)

        '    Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
        '    Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

        '    Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
        '    If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
        '        originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
        '        ndTable.RemoveChild(originalHeaderRowNode)
        '    End If

        '    Dim originalDataRowNode As Wordprocessing.TableRow = Nothing
        '    originalDataRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Single()
        '    ndTable.RemoveChild(originalDataRowNode)


        '    Dim createDataTable As DataTable = New DataTable()
        '    Dim dataType As Type = Nothing
        '    For intI As Integer = 0 To mergeTbl.GroupFieldList.Count - 1
        '        For intK As Integer = 0 To dataTbl.Columns.Count - 1
        '            If dataTbl.Columns(intK).ColumnName.Trim = mergeTbl.GroupFieldList(intI).DisplayName.Trim Then
        '                dataType = dataTbl.Columns(intK).DataType
        '                Exit For
        '            End If
        '        Next

        '        createDataTable.Columns.Add(mergeTbl.GroupFieldList(intI).DisplayName, dataType)

        '        '    dt.Columns.Add(dataTbl.Columns(intI).Caption, dataTbl.Columns(intI).DataType)
        '    Next

        '    'For Each rawDataRow In rawDataRows

        '    '    'Replace field names in XML with data from this row
        '    '    Dim currDataRowXML = originalDataRowNode.InnerXml

        '    '    If MergeTable.GroupFieldList IsNot Nothing AndAlso MergeTable.GroupFieldList.Any() Then
        '    '        For Each fieldDef In From mfi In MergeTable.GroupFieldList
        '    '                             Select mfi.FieldItemDef


        '    '            currDataRowXML = Utilities.XMLReplace(currDataRowXML, fieldDef.ColumnName, Utilities.GetFormattedTableValue(fieldDef, DataTable, rawDataRow))
        '    '        Next
        '    '    End If

        '    '    dataRowXml.Add(Utilities.SplitXmlLines(currDataRowXML))
        '    'Next






        'End Sub
        ''---------------- For Advanced Table Only -------------------

        Public Sub PreviewTable(ByVal txControl As TextControl, ByVal currentTable As TXTextControl.Table, ByVal mergeTbl As MergeTable, ByVal dataTbl As DataTable, ByVal rawDataRows As IEnumerable(Of DataRow))
            'currentTable.Select()
            Dim tblAdded As Boolean = False
            Dim colRow As Integer = 0
            Dim colCol As Integer = 0

            Dim newTableId = Wrapper.FindUnusedTableID(txControl) + 1
            'txControl.Selection.Start = txControl.Selection.Start + 1
            'txControl.Selection.Start = 1
            'txControl.Selection.Text = vbVerticalTab

            For Each rawDataRow In rawDataRows
                colRow = colRow + 1
                If mergeTbl.GroupFieldList IsNot Nothing AndAlso mergeTbl.GroupFieldList.Any() Then
                    If colRow = 1 Then
                        tblAdded = txControl.Tables.Add(colRow, mergeTbl.GroupFieldList.Count, newTableId)
                        If tblAdded Then
                            Dim createdTable As TXTextControl.Table = txControl.Tables.GetItem(newTableId)

                            colCol = 1
                            For Each fieldDef In From mfi In mergeTbl.GroupFieldList
                                         Select mfi.FieldItemDef

                                createdTable.Cells.GetItem(colRow, colCol).Text = Utilities.GetFormattedTableValue(fieldDef, dataTbl, rawDataRow)
                                colCol += 1
                            Next
                        End If
                    Else
                        Dim table As TXTextControl.Table = txControl.Tables.GetItem(newTableId)
                        txControl.Selection.Start = table.Cells.GetItem(colRow - 1, 1).Start - 1
                        txControl.Tables.GetItem().Rows.Add(TXTextControl.TableAddPosition.After, 1)
                        'table.Cells.GetItem(colRow, 1).Text = "Page header "
                    End If
                End If
            Next
        End Sub

        Public Sub AppendPreviewTable(ByVal txControl As TextControl, ByVal currentTable As TXTextControl.Table, ByVal mergeTbl As MergeTable, ByVal dataTbl As DataTable, ByVal rawDataRows As IEnumerable(Of DataRow), Optional ByRef intPosition As Integer = 0)
            Try
                currentTable.Select()
                Dim dt As New DataTable()

                Using wordMLStream = Utilities.SaveSelectionAsWordprocessingML(txControl)

                    Using totalDoc = WordprocessingDocument.Open(wordMLStream, True)
                        'dt = RemoveRepeatedRows(totalDoc, dataTbl)

                        Utilities.BuildPreviewTable(totalDoc, mergeTbl, dataTbl, rawDataRows)
                        'Utilities.BuildPreviewTableMethod(totalDoc, mergeTbl, dataTbl, rawDataRows)

                    End Using


                    Tables.MoveSelectionOutOfTable(txControl, currentTable)

                    txControl.Selection.Text = " "

                    txControl.Selection = New Selection(txControl.Selection.Start, 0)

                    txControl.Selection.Load(wordMLStream.ToArray(), TXTextControl.BinaryStreamType.WordprocessingML)



                    intPosition = txControl.Selection.Start - 1
                End Using

            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try


        End Sub

        Private Function SaveSelectionAsWordprocessingML(ByVal txControl As TextControl) As IO.MemoryStream
            Dim rowData As Byte() = Nothing
            txControl.Selection.Save(rowData, BinaryStreamType.WordprocessingML)

            'Write to Memory
            Dim wordMLStream = New IO.MemoryStream()
            wordMLStream.Write(rowData, 0, rowData.Length)
            wordMLStream.Position = 0

            Return wordMLStream
        End Function

        'Add YFC 20130306
        Private Function getConstructDataView(ByVal dataTbl As DataTable, ByVal rawDataRows As IEnumerable(Of DataRow), ByVal fieldDef As FieldDefinition, ByVal intCountColoumn As Integer) As DataView
            Dim dv As DataView = New DataView()
            Dim dt As DataTable = New DataTable()
            For intI As Integer = intCountColoumn To dataTbl.Columns.Count - 1
                dt.Columns.Add(dataTbl.Columns(intI).Caption, dataTbl.Columns(intI).DataType)
            Next

            For Each rawDataRow In rawDataRows
                Dim dr As DataRow = dt.Rows.Add()
                For intK As Integer = 0 To dt.Columns.Count - 1

                    If dt.Columns(intK).DataType.FullName = "System.Double" Then
                        dr(intK) = CDbl(BaseClass.CToDouble(rawDataRow(intK)))
                    Else
                        dr(intK) = rawDataRow(intK)
                    End If


                Next
            Next

            dt.AcceptChanges()

            dv = dt.DefaultView

            Return dv
        End Function

        'Add YFC 20120823
        Private Function getConstructDataView(ByVal dataTbl As DataTable, ByVal rawDataRows As IEnumerable(Of DataRow), ByVal fieldDef As FieldDefinition) As DataView
            Dim dv As DataView = New DataView()
            Dim dt As DataTable = New DataTable()
            For intI As Integer = 0 To dataTbl.Columns.Count - 1
                dt.Columns.Add(dataTbl.Columns(intI).Caption, dataTbl.Columns(intI).DataType)
            Next

            For Each rawDataRow In rawDataRows
                Dim dr As DataRow = dt.Rows.Add()
                For intK As Integer = 0 To dt.Columns.Count - 1
                    If dt.Columns(intK).DataType.FullName = "System.Double" Then
                        Dim newValue As Double
                        MainWindow.Repository.Convertor.GetValue(fieldDef.LookupKey, CDbl(rawDataRow(intK)), MainWindow.CurrentUOMType, newValue)
                        rawDataRow(intK) = newValue
                    End If

                    dr(intK) = rawDataRow(intK)
                Next
            Next

            dt.AcceptChanges()

            dv = dt.DefaultView

            Return dv
        End Function

        'YFC 20130227
        Private Function UpdateGroupingHeaderXML(ByVal xmlHeader As String, ByVal intJmlColoumnHeader As Integer, ByVal strFieldValues() As String) As String
            Dim xml = XElement.Parse("<root>" & xmlHeader & "</root>")
            Dim intCountColoumn As Integer
            Dim XmlReplace As String = String.Empty
            Dim UpdateXml As String = String.Empty

            For Each element In xml.Elements
                intCountColoumn = 0

                For Each tcElement In element.Elements
                    If tcElement.Value.ToString() <> String.Empty Then

                        For intJ As Integer = 0 To intJmlColoumnHeader - 1
                            If intCountColoumn = intJ Then
                                If String.IsNullOrEmpty(strFieldValues(intJ)) Or strFieldValues(intJ) <> tcElement.Value.ToString() Then
                                    If intCountColoumn = 0 Then
                                        For intK As Integer = 0 To intJmlColoumnHeader - 2
                                            strFieldValues(intJ + intK) = Nothing
                                        Next
                                    End If

                                    strFieldValues(intJ) = tcElement.Value.ToString()


                                Else
                                    tcElement.RemoveNodes()
                                End If
                                Exit For
                            End If
                        Next

                        intCountColoumn += 1
                    End If
                Next
            Next

            XmlReplace = xml.ToString.Replace("<w:p />", "")
            UpdateXml = Replace(Replace(XmlReplace, "<root>", ""), "</root>", "")

            Return UpdateXml
        End Function

        '--- YFC 20130527 (Update Advanced Table Method) -----------------------------------------
        Private Sub BuildPreviewTableMethod(ByVal totalDoc As WordprocessingDocument, ByVal mergeTbl As MergeTable, ByVal dataTbl As DataTable, ByVal rawDataRows As IEnumerable(Of DataRow))
            Dim strFieldValues() As String = Nothing
            Dim intJmlColoumnHeader As Integer = 0
            Dim blnUpdateXmlGroupHeader As Boolean = False

            If dataTbl.TableName = "LessonLearnedByCategory" Or dataTbl.TableName = "LinkedDocuments" Or dataTbl.TableName = "LessonLearnedByFormation" Then
                intJmlColoumnHeader = GetJmlColoumnHeader(totalDoc)
                ReDim strFieldValues(intJmlColoumnHeader - 1)
                blnUpdateXmlGroupHeader = True

                rawDataRows = GetSortColoumHeader(totalDoc, dataTbl)
            End If

            Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
            Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

            'If there are two rows in the selected table then we copy the top one as a grouping row template and then remove it
            Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
            Dim originalFooterRowNode As Wordprocessing.TableRow = Nothing
            Dim originalChartRowNode As Wordprocessing.TableRow = Nothing

            Dim originalCountCrossTabRowNode As Wordprocessing.TableRow = Nothing
            If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
                originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
                ndTable.RemoveChild(originalHeaderRowNode)


            ElseIf ndTable.Elements(Of Wordprocessing.TableRow)().Count = 3 Then
                originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
                ndTable.RemoveChild(originalHeaderRowNode)

                If mergeTbl.TableType = MergeTableType.CrossTab Then
                    originalCountCrossTabRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Last()
                    ndTable.RemoveChild(originalCountCrossTabRowNode)
                Else
                    originalFooterRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Last()
                    ndTable.RemoveChild(originalFooterRowNode)
                End If
            End If

            'Now the table should have just one row - it either started with two and one has been removed or there was only a data template row to start with
            Dim originalDataRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Single()
            originalChartRowNode = originalDataRowNode
            ndTable.RemoveChild(originalDataRowNode)


            Dim headerRowXml = Utilities.GetHeaderRow(rawDataRows, originalHeaderRowNode, dataTbl, mergeTbl)
            Dim dataRowXml = Utilities.GetDataRowXml(rawDataRows, originalDataRowNode, dataTbl, mergeTbl)


            'Add YFC 20120823
            Dim headerGroup As String = String.Empty ' Replace(Replace(headerNormal, ">>", ""), "<<", "").Trim
            Dim headerGroupArray() As String
            Dim intPos As Integer = 0
            Dim headerGet As String = String.Empty
            Dim headerGetField As String = String.Empty
            Dim headerInnerText As String = String.Empty
            If originalFooterRowNode IsNot Nothing Then
                headerInnerText = originalHeaderRowNode.InnerText

                For intR As Integer = 1 To Len(headerInnerText)
                    If Mid(headerInnerText, intR, 2) = "<<" Then
                        headerGetField = Mid(headerInnerText, intR, Len(headerInnerText))
                        intPos = InStr(headerGetField, ">>") + 1
                        headerGet = Mid(headerInnerText, intR, intPos)
                        headerGroup = headerGroup + " " + headerGet
                    End If
                Next


                headerGroup = Replace(Replace(headerGroup, ">>", ""), "<<", "").Trim

                headerGroupArray = Split(headerGroup, " ")
            End If
            '======================================================



            Dim groupedRowXml = From i In Enumerable.Range(0, rawDataRows.Count())
                            Select header = headerRowXml(i), data = dataRowXml(i)
                            Group data By header Into body = Group

            'Add YFC 20120823
            Dim indexCount As Integer = 0
            Dim columnSum(groupedRowXml.Count - 1) As Double
            Dim strSum As String
            Dim dataView As DataView = New DataView
            Dim blnFirstData As Boolean = True
            '=========================================================

            'For Each group In groupedRowXml

            '    If originalHeaderRowNode IsNot Nothing Then
            '        Dim currHeaderRowNode = originalHeaderRowNode.CloneNode(False)
            '        ndTable.AppendChild(currHeaderRowNode)
            '        'YFC 20130227
            '        If blnUpdateXmlGroupHeader Then
            '            currHeaderRowNode.InnerXml = UpdateGroupingHeaderXML(group.header, intJmlColoumnHeader, strFieldValues)
            '        Else
            '            currHeaderRowNode.InnerXml = group.header
            '        End If
            '        'currHeaderRowNode.InnerXml = UpdateGroupingHeaderXML(group.header, intJmlColoumnHeader, strFieldValues) ' group.header 'strHeaderGroup 'group.header
            '    End If

            '    For Each d In group.body
            '        Dim currDataRowNode = originalDataRowNode.CloneNode(False)
            '        ndTable.AppendChild(currDataRowNode)
            '        currDataRowNode.InnerXml = d
            '    Next


            '    'YFC 20130306
            '    If originalCountCrossTabRowNode IsNot Nothing Then
            '        Dim currCountCrossTabRowXML = originalCountCrossTabRowNode.InnerXml
            '        Dim currCountCrossTabRowNode = originalCountCrossTabRowNode.CloneNode(False)

            '        If mergeTbl.GroupFieldList IsNot Nothing AndAlso mergeTbl.GroupFieldList.Any() Then
            '            For Each fieldDef In From mfi In mergeTbl.GroupFieldList
            '                Select mfi.FieldItemDef

            '                If UCase(Left(fieldDef.ColumnName.Trim, 5)) = "COUNT" Then
            '                    If blnFirstData = True Then
            '                        dataView = getConstructDataView(dataTbl, rawDataRows, fieldDef, 0)
            '                        blnFirstData = False
            '                    End If

            '                    Dim dblCountColoumn As Double = getColunmCountCrossTab(dataView, fieldDef)
            '                    If dataTbl.TableName = "LessonByCategoryCrosstab" Or dataTbl.TableName = "LessonByFormationCrosstab" Then
            '                        strSum = dblCountColoumn.ToString()
            '                    Else
            '                        If dblCountColoumn = 0 Then
            '                            strSum = "0.00"
            '                        Else
            '                            strSum = dblCountColoumn.ToString("#.#0") ' getColunmCountCrossTab(dataView, fieldDef).ToString("#.#0")
            '                        End If
            '                    End If

            '                    currCountCrossTabRowXML = Utilities.XMLReplace(currCountCrossTabRowXML, fieldDef.ColumnName, strSum)
            '                End If
            '            Next


            '        End If

            '        ndTable.AppendChild(currCountCrossTabRowNode)
            '        currCountCrossTabRowNode.InnerXml = currCountCrossTabRowXML
            '    End If

            '    'Add YFC 20120823
            '    If originalFooterRowNode IsNot Nothing Then
            '        Dim currFooterCountRowXML = originalFooterRowNode.InnerXml
            '        Dim currFooterRowNode = originalFooterRowNode.CloneNode(False)

            '        If mergeTbl.GroupFieldList IsNot Nothing AndAlso mergeTbl.GroupFieldList.Any() Then
            '            For Each fieldDef In From mfi In mergeTbl.GroupFieldList
            '                Select mfi.FieldItemDef

            '                If fieldDef.ColumnName.EndsWith("_Count") Then
            '                    currFooterCountRowXML = Utilities.XMLReplace(currFooterCountRowXML, fieldDef.ColumnName, CStr(group.body.Count()))
            '                End If

            '                If fieldDef.ColumnName.EndsWith("_Sum") Then
            '                    If blnFirstData = True Then
            '                        dataView = getConstructDataView(dataTbl, rawDataRows, fieldDef)
            '                        blnFirstData = False
            '                    End If

            '                    columnSum = getColumnSum(dataView, headerGroupArray, fieldDef)
            '                    strSum = Replace(FormatCurrency(columnSum(indexCount), 2), "$", "")
            '                    currFooterCountRowXML = Utilities.XMLReplace(currFooterCountRowXML, fieldDef.ColumnName, strSum)
            '                End If


            '            Next

            '        End If
            '        '===================================================================

            '        ndTable.AppendChild(currFooterRowNode)
            '        currFooterRowNode.InnerXml = currFooterCountRowXML

            '        indexCount += 1
            '    End If
            'Next
        End Sub
        '--- YFC 20130527 ------------------------------------------------------------------------

        Private Sub BuildPreviewTable(ByVal totalDoc As WordprocessingDocument, ByVal mergeTbl As MergeTable, ByVal dataTbl As DataTable, ByVal rawDataRows As IEnumerable(Of DataRow))
            Try
                'YFC 20130227
                Dim strFieldValues() As String = Nothing
                Dim intJmlColoumnHeader As Integer = 0
                Dim blnUpdateXmlGroupHeader As Boolean = False

                'YFC 20130227
                If dataTbl.TableName = "LessonLearnedByCategory" Or dataTbl.TableName = "LinkedDocuments" Or dataTbl.TableName = "LessonLearnedByFormation" Then
                    intJmlColoumnHeader = GetJmlColoumnHeader(totalDoc)
                    ReDim strFieldValues(intJmlColoumnHeader - 1)
                    blnUpdateXmlGroupHeader = True

                    rawDataRows = GetSortColoumHeader(totalDoc, dataTbl)
                End If

                Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
                Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

                'If there are two rows in the selected table then we copy the top one as a grouping row template and then remove it
                Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
                Dim originalFooterRowNode As Wordprocessing.TableRow = Nothing
                Dim originalChartRowNode As Wordprocessing.TableRow = Nothing

                'YFC 20130306
                Dim originalCountCrossTabRowNode As Wordprocessing.TableRow = Nothing
                If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
                    originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
                    ndTable.RemoveChild(originalHeaderRowNode)

                    'Add YFC 20120823
                    'ElseIf ndTable.Elements(Of Wordprocessing.TableRow)().Count = 1 Then
                    '    originalChartRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
                    '    ndTable.RemoveChild(originalChartRowNode)

                ElseIf ndTable.Elements(Of Wordprocessing.TableRow)().Count = 3 Then
                    originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
                    ndTable.RemoveChild(originalHeaderRowNode)

                    'YFC 20130306
                    If mergeTbl.TableType = MergeTableType.CrossTab Then
                        originalCountCrossTabRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Last()
                        ndTable.RemoveChild(originalCountCrossTabRowNode)
                    Else
                        originalFooterRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Last()
                        ndTable.RemoveChild(originalFooterRowNode)
                    End If

                    'originalFooterRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Last()
                    'ndTable.RemoveChild(originalFooterRowNode)
                End If

                'Now the table should have just one row - it either started with two and one has been removed or there was only a data template row to start with
                Dim originalDataRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().Single()
                originalChartRowNode = originalDataRowNode
                ndTable.RemoveChild(originalDataRowNode)

                If dataTbl.Columns(0).ColumnName.EndsWith("Chart") Then
                    Dim grafik As String
                    ''grafik = "<w:trPr xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">    <w:trHeight w:val=""0"" w:hRule=""atLeast"" />  </w:trPr> <w:tc xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">    <w:tcPr>      <w:tcW w:w=""9964"" w:type=""dxa"" />      <w:shd w:val=""clear"" w:fill=""auto"" />      <w:vAlign w:val=""top"" />    </w:tcPr>    <w:p xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">      <w:pPr>        <w:pStyle w:val=""[Normal]"" />        <w:rPr>          <w:sz w:val=""20"" />        </w:rPr>      </w:pPr>      <w:r xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">        <w:rPr>          <w:sz w:val=""20"" />        </w:rPr>        <w:t xml:space=""preserve""> </w:t>      </w:r>    </w:p>  </w:tc>"
                    Dim currDataRowNode = originalChartRowNode.CloneNode(False)
                    ndTable.AppendChild(currDataRowNode)
                    grafik = Utilities.XMLReplace(originalChartRowNode.InnerXml, "GrafikChart", " ")
                    currDataRowNode.InnerXml = grafik
                Else
                    Dim headerRowXml = Utilities.GetHeaderRowXml(rawDataRows, originalHeaderRowNode, dataTbl, mergeTbl)
                    Dim dataRowXml = Utilities.GetDataRowXml(rawDataRows, originalDataRowNode, dataTbl, mergeTbl)


                    'Add YFC 20120823
                    Dim headerGroup As String = String.Empty ' Replace(Replace(headerNormal, ">>", ""), "<<", "").Trim
                    Dim headerGroupArray() As String
                    Dim intPos As Integer = 0
                    Dim headerGet As String = String.Empty
                    Dim headerGetField As String = String.Empty
                    Dim headerInnerText As String = String.Empty
                    If originalFooterRowNode IsNot Nothing Then
                        headerInnerText = originalHeaderRowNode.InnerText

                        For intR As Integer = 1 To Len(headerInnerText)
                            If Mid(headerInnerText, intR, 2) = "<<" Then
                                headerGetField = Mid(headerInnerText, intR, Len(headerInnerText))
                                intPos = InStr(headerGetField, ">>") + 1
                                headerGet = Mid(headerInnerText, intR, intPos)
                                headerGroup = headerGroup + " " + headerGet
                            End If
                        Next


                        headerGroup = Replace(Replace(headerGroup, ">>", ""), "<<", "").Trim

                        headerGroupArray = Split(headerGroup, " ")
                    End If
                    '======================================================



                    Dim groupedRowXml = From i In Enumerable.Range(0, rawDataRows.Count())
                                    Select header = headerRowXml(i), data = dataRowXml(i)
                                    Group data By header Into body = Group

                    'Add YFC 20120823
                    Dim indexCount As Integer = 0
                    Dim columnSum(groupedRowXml.Count - 1) As Double
                    Dim strSum As String
                    Dim dataView As DataView = New DataView
                    Dim blnFirstData As Boolean = True
                    '=========================================================

                    Dim test As DocumentFormat.OpenXml.OpenXmlElement = Nothing

                    For Each group In groupedRowXml

                        If originalHeaderRowNode IsNot Nothing Then
                            Dim currHeaderRowNode = originalHeaderRowNode.CloneNode(False)
                            ndTable.AppendChild(currHeaderRowNode)
                            test = currHeaderRowNode

                            'YFC 20130227
                            If blnUpdateXmlGroupHeader Then
                                currHeaderRowNode.InnerXml = UpdateGroupingHeaderXML(group.header, intJmlColoumnHeader, strFieldValues)
                            Else
                                currHeaderRowNode.InnerXml = group.header
                            End If
                            'currHeaderRowNode.InnerXml = UpdateGroupingHeaderXML(group.header, intJmlColoumnHeader, strFieldValues) ' group.header 'strHeaderGroup 'group.header
                        End If

                        For Each d In group.body
                            Dim currDataRowNode = originalDataRowNode.CloneNode(False)
                            ndTable.AppendChild(currDataRowNode)
                            currDataRowNode.InnerXml = d
                        Next


                        'YFC 20130306
                        If originalCountCrossTabRowNode IsNot Nothing Then
                            Dim currCountCrossTabRowXML = originalCountCrossTabRowNode.InnerXml
                            Dim currCountCrossTabRowNode = originalCountCrossTabRowNode.CloneNode(False)

                            If mergeTbl.GroupFieldList IsNot Nothing AndAlso mergeTbl.GroupFieldList.Any() Then
                                For Each fieldDef In From mfi In mergeTbl.GroupFieldList
                                    Select mfi.FieldItemDef

                                    If UCase(Left(fieldDef.ColumnName.Trim, 5)) = "COUNT" Then
                                        If blnFirstData = True Then
                                            dataView = getConstructDataView(dataTbl, rawDataRows, fieldDef, 0)
                                            blnFirstData = False
                                        End If

                                        Dim dblCountColoumn As Double = getColunmCountCrossTab(dataView, fieldDef)
                                        If dataTbl.TableName = "LessonByCategoryCrossTab" Or dataTbl.TableName = "LessonByFormationCrossTab" Then
                                            strSum = dblCountColoumn.ToString()
                                        Else
                                            If dblCountColoumn = 0 Then
                                                strSum = "0.00"
                                            Else
                                                strSum = dblCountColoumn.ToString("#.#0") ' getColunmCountCrossTab(dataView, fieldDef).ToString("#.#0")
                                            End If
                                        End If

                                        currCountCrossTabRowXML = Utilities.XMLReplace(currCountCrossTabRowXML, fieldDef.ColumnName, strSum)
                                    End If
                                Next


                            End If

                            ndTable.AppendChild(currCountCrossTabRowNode)
                            currCountCrossTabRowNode.InnerXml = currCountCrossTabRowXML
                        End If

                        'Add YFC 20120823
                        If originalFooterRowNode IsNot Nothing Then
                            Dim currFooterCountRowXML = originalFooterRowNode.InnerXml
                            Dim currFooterRowNode = originalFooterRowNode.CloneNode(False)

                            If mergeTbl.GroupFieldList IsNot Nothing AndAlso mergeTbl.GroupFieldList.Any() Then
                                For Each fieldDef In From mfi In mergeTbl.GroupFieldList
                                    Select mfi.FieldItemDef

                                    If fieldDef.ColumnName.EndsWith("_Count") Then
                                        currFooterCountRowXML = Utilities.XMLReplace(currFooterCountRowXML, fieldDef.ColumnName, CStr(group.body.Count()))
                                    End If

                                    If fieldDef.ColumnName.EndsWith("_Sum") Then
                                        If blnFirstData = True Then
                                            dataView = getConstructDataView(dataTbl, rawDataRows, fieldDef)
                                            blnFirstData = False
                                        End If

                                        columnSum = getColumnSum(dataView, headerGroupArray, fieldDef)
                                        strSum = Replace(FormatCurrency(columnSum(indexCount), 2), "$", "")
                                        currFooterCountRowXML = Utilities.XMLReplace(currFooterCountRowXML, fieldDef.ColumnName, strSum)
                                    End If


                                Next

                            End If
                            '===================================================================

                            ndTable.AppendChild(currFooterRowNode)
                            currFooterRowNode.InnerXml = currFooterCountRowXML

                            indexCount += 1
                        End If
                    Next


                    'ndTable.Append(test)
                    'test.InnerText = Nothing

                End If
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
                'Throw New Exception("There was problem when creating report, table is not valid, please cek design template.", ex)
            End Try

        End Sub

        Private Function getColunmCountCrossTab(ByVal dataView As DataView, _
                    ByVal fieldDef As FieldDefinition) As Double

            Dim colName As String = Replace(fieldDef.ColumnName, "Count", "")
            Dim CountValue As Double = 0
            Dim TotalCountValue As Double = 0
            Dim dataTable As DataTable = CType(dataView.ToTable, DataTable)
            Dim blnFlagTotal As Boolean = False

            For intI As Integer = 0 To dataTable.Rows.Count - 1
                CountValue += CDbl(dataTable.Rows(intI)(colName))

                If dataTable.Rows(intI)(0).ToString.Trim = "Total" Then
                    blnFlagTotal = True
                    TotalCountValue += CDbl(dataTable.Rows(intI)(colName))
                End If

            Next

            If blnFlagTotal Then
                Return TotalCountValue
            Else
                Return CountValue
            End If

            'Return CountValue
        End Function

        'Add YFC 20120823
        Private Function getColumnSum(ByVal dataView As DataView, _
                    ByVal headerGroup() As String, ByVal fieldDef As FieldDefinition) As Double()

            Dim colName As String = Replace(fieldDef.ColumnName, "_Sum", "")

            Dim dataTable As DataTable = CType(dataView.ToTable, DataTable)


            If headerGroup.Length - 1 = 0 Then
                Dim query = From dataGroup In dataTable.AsEnumerable() _
                Select run = dataGroup.Field(Of String)(headerGroup(0).Trim), value = dataGroup.Field(Of Double)(colName)
                Group value By run
                Into data = Sum()

                Dim dblArray(query.Count - 1) As Double
                For intI As Integer = 0 To query.Count - 1
                    dblArray(intI) = query(intI).data
                Next

                Return dblArray
            ElseIf headerGroup.Length - 1 = 1 Then
                Dim query = From dataGroup In dataTable.AsEnumerable() _
                Select run1 = dataGroup.Field(Of String)(headerGroup(0).Trim), run2 = dataGroup.Field(Of String)(headerGroup(1).Trim), value = dataGroup.Field(Of Double)(colName)
                Group value By run1, run2
                Into data = Sum()

                Dim dblArray(query.Count - 1) As Double
                For intI As Integer = 0 To query.Count - 1
                    dblArray(intI) = query(intI).data
                Next

                Return dblArray

            ElseIf headerGroup.Length - 1 = 2 Then
                Dim query = From dataGroup In dataTable.AsEnumerable() _
                Select run1 = dataGroup.Field(Of String)(headerGroup(0).Trim), run2 = dataGroup.Field(Of String)(headerGroup(1).Trim), run3 = dataGroup.Field(Of String)(headerGroup(2).Trim), value = dataGroup.Field(Of Double)(colName)
                Group value By run1, run2, run3
                Into data = Sum()

                Dim dblArray(query.Count - 1) As Double
                For intI As Integer = 0 To query.Count - 1
                    dblArray(intI) = query(intI).data
                Next

                Return dblArray

            ElseIf headerGroup.Length - 1 = 3 Then
                Dim query = From dataGroup In dataTable.AsEnumerable() _
                Select run1 = dataGroup.Field(Of String)(headerGroup(0).Trim), run2 = dataGroup.Field(Of String)(headerGroup(1).Trim), run3 = dataGroup.Field(Of String)(headerGroup(2).Trim), run4 = dataGroup.Field(Of String)(headerGroup(3).Trim), value = dataGroup.Field(Of Double)(colName)
                Group value By run1, run2, run3, run4
                Into data = Sum()

                Dim dblArray(query.Count - 1) As Double
                For intI As Integer = 0 To query.Count - 1
                    dblArray(intI) = query(intI).data
                Next

                Return dblArray

            ElseIf headerGroup.Length - 1 = 4 Then
                Dim query = From dataGroup In dataTable.AsEnumerable() _
                Select run1 = dataGroup.Field(Of String)(headerGroup(0).Trim), run2 = dataGroup.Field(Of String)(headerGroup(1).Trim), run3 = dataGroup.Field(Of String)(headerGroup(2).Trim), run4 = dataGroup.Field(Of String)(headerGroup(3).Trim), run5 = dataGroup.Field(Of String)(headerGroup(4).Trim), value = dataGroup.Field(Of Double)(colName)
                Group value By run1, run2, run3, run4, run5
                Into data = Sum()

                Dim dblArray(query.Count - 1) As Double
                For intI As Integer = 0 To query.Count - 1
                    dblArray(intI) = query(intI).data
                Next

                Return dblArray

            ElseIf headerGroup.Length - 1 = 5 Then
                Dim query = From dataGroup In dataTable.AsEnumerable() _
                Select run1 = dataGroup.Field(Of String)(headerGroup(0).Trim), run2 = dataGroup.Field(Of String)(headerGroup(1).Trim), run3 = dataGroup.Field(Of String)(headerGroup(2).Trim), run4 = dataGroup.Field(Of String)(headerGroup(3).Trim), run5 = dataGroup.Field(Of String)(headerGroup(4).Trim), run6 = dataGroup.Field(Of String)(headerGroup(5).Trim), value = dataGroup.Field(Of Double)(colName)
                Group value By run1, run2, run3, run4, run5, run6
                Into data = Sum()

                Dim dblArray(query.Count - 1) As Double
                For intI As Integer = 0 To query.Count - 1
                    dblArray(intI) = query(intI).data
                Next

                Return dblArray

            End If


        End Function



        Private Function GetDataRowXml(ByVal rawDataRows As IEnumerable(Of DataRow), ByVal originalDataRowNode As DocumentFormat.OpenXml.OpenXmlElement, ByVal dataTable As DataTable, ByVal mergeTable As MergeTable) As IEnumerable(Of String)
            Dim dataRowXml = New List(Of String)

            For Each rawDataRow In rawDataRows

                'Replace field names in XML with data from this row
                Dim currDataRowXML = originalDataRowNode.InnerXml

                If mergeTable.GroupFieldList IsNot Nothing AndAlso mergeTable.GroupFieldList.Any() Then
                    For Each fieldDef In From mfi In mergeTable.GroupFieldList
                                         Select mfi.FieldItemDef


                        currDataRowXML = Utilities.XMLReplace(currDataRowXML, fieldDef.ColumnName, Utilities.GetFormattedTableValue(fieldDef, dataTable, rawDataRow))
                    Next
                End If

                dataRowXml.Add(Utilities.SplitXmlLines(currDataRowXML))
            Next

            Return dataRowXml
        End Function

        'Add YFC 20131023
        '------------------------------------------------------------------------------------------------------------
        Private Function XmlParagrafUpdate(ByVal xmlElement As XElement) As List(Of XElement)

            Dim psOut = New List(Of XElement)

            Dim pPr = xmlElement.<w:pPr>.SingleOrDefault()
            Dim pOut = <w:p>
                           <%= pPr %>
                       </w:p>
            For Each pElement In xmlElement.Elements.SkipWhile(Function(e) e.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")
                If pElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r" Then
                    Dim runs = SplitRunByLines(pElement)
                    Dim array = pElement.Value.Split(vbCrLf.ToCharArray())
                    If runs.Count > 1 Then
                        pOut.Add(runs.First)
                        For Each run In runs.Skip(1)
                            psOut.Add(pOut)
                            'psOut.Add(<w:p><%= pPr %></w:p>) ' Add an extra line for appearance
                            pOut = <w:p>
                                       <%= pPr %>
                                   </w:p>
                            pOut.Add(run)
                        Next
                    Else
                        pOut.Add(runs)
                    End If
                Else
                    pOut.Add(pElement)
                End If
            Next
            psOut.Add(pOut)

            Return psOut
        End Function
        '------------------------------------------------------------------------------------------------------------


        'Update YFC 20131023
        '------------------------------------------------------------------------------------------------------------
        Private Function SplitXmlLines(ByVal xml As String) As String
            Dim x = XElement.Parse("<root>" & xml & "</root>")
            Dim y = <root></root>
            For Each element In x.Elements
                If element.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc" Then
                    Dim tc = <w:tc></w:tc>
                    For Each tcElement In element.Elements
                        If tcElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p" Then
                            tc.Add(XmlParagrafUpdate(tcElement))
                        Else
                            If tcElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tbl" Then
                                Dim tb = <w:tbl></w:tbl>

                                For Each tbElement In tcElement.Elements
                                    If tbElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tr" Then
                                        Dim tr = <w:tr></w:tr>
                                        For Each trElement In tbElement.Elements
                                            If trElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc" Then
                                                Dim tcc = <w:tc></w:tc>
                                                For Each tccElement In trElement.Elements
                                                    If tccElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p" Then
                                                        tcc.Add(XmlParagrafUpdate(tccElement))
                                                    Else
                                                        tcc.Add(tccElement)
                                                    End If
                                                Next
                                                tr.Add(tcc)
                                            Else
                                                tr.Add(trElement)
                                            End If
                                        Next
                                        tb.Add(tr)
                                    Else
                                        tb.Add(tbElement)
                                    End If
                                Next

                                tc.Add(tb)
                            Else
                                tc.Add(tcElement)
                            End If
                        End If
                    Next
                    y.Add(tc)
                Else
                    y.Add(element)
                End If
            Next

            Return String.Join(vbLf, y.Elements.Select(Function(z) z.ToString()).ToArray)
        End Function
        '------------------------------------------------------------------------------------------------------------

        'Remark YFC Original sebelum di update
        'Private Function SplitXmlLines(ByVal xml As String) As String
        '    Dim x = XElement.Parse("<root>" & xml & "</root>")
        '    Dim y = <root></root>
        '    For Each element In x.Elements
        '        If element.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc" Then
        '            Dim tc = <w:tc></w:tc>
        '            For Each tcElement In element.Elements
        '                If tcElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p" Then
        '                    Dim psOut = New List(Of XElement)

        '                    Dim pPr = tcElement.<w:pPr>.SingleOrDefault()
        '                    Dim pOut = <w:p>
        '                                   <%= pPr %>
        '                               </w:p>
        '                    For Each pElement In tcElement.Elements.SkipWhile(Function(e) e.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")
        '                        If pElement.Name = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r" Then
        '                            Dim runs = SplitRunByLines(pElement)
        '                            If runs.Count > 1 Then
        '                                pOut.Add(runs.First)
        '                                For Each run In runs.Skip(1)
        '                                    psOut.Add(pOut)
        '                                    psOut.Add(<w:p><%= pPr %></w:p>) ' Add an extra line for appearance
        '                                    pOut = <w:p>
        '                                               <%= pPr %>
        '                                           </w:p>
        '                                    pOut.Add(run)
        '                                Next
        '                            Else
        '                                pOut.Add(runs)
        '                            End If
        '                        Else
        '                            pOut.Add(pElement)
        '                        End If
        '                    Next
        '                    psOut.Add(pOut)

        '                    tc.Add(psOut)
        '                Else
        '                    tc.Add(tcElement)
        '                End If
        '            Next
        '            y.Add(tc)
        '        Else
        '            y.Add(element)
        '        End If
        '    Next

        '    Return String.Join(vbLf, y.Elements.Select(Function(z) z.ToString()).ToArray)
        'End Function


        Private Function SplitRunByLines(ByVal r As XElement) As IEnumerable(Of XElement)
            Dim rPr = r.<w:rPr>.SingleOrDefault()
            If r.<w:t>.Any Then
                'Return r.<w:t>.SelectMany(Function(t) t.Value.Split(vbLf.ToCharArray())).Where(Function(l) Not String.IsNullOrEmpty(l)).Select(Function(l) <w:r><%= rPr %><w:t xml:space="preserve"><%= l %></w:t></w:r>)
                Return r.<w:t>.SelectMany(Function(t) t.Value.Split(vbLf.ToCharArray())).Select(Function(l) <w:r><%= rPr %><w:t xml:space="preserve"><%= l %></w:t></w:r>) 'Update menjadi tanpa filter
            Else
                Return New List(Of XElement) From {r}
            End If
        End Function

        'Public Function IsHeader(ByVal totalDoc As WordprocessingDocument, ByVal FieldName As String) As Boolean
        '    Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
        '    Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()
        '    Dim blnIsHeader As Boolean = False

        '    Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
        '    If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
        '        originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
        '    End If

        '    Dim arlField() As String = originalHeaderRowNode.InnerText.Split(New [Char]() {" "c})

        '    For intI As Integer = 0 To arlField.Count - 1
        '        If arlField(intI).Trim = "<<" & FieldName & ">>" Then
        '            blnIsHeader = True
        '            Exit For
        '        End If
        '    Next

        '    Return blnIsHeader
        'End Function

        'YFC 20130227
        Public Function GetJmlColoumnHeader(ByVal totalDoc As WordprocessingDocument) As Integer
            Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
            Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

            Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
            If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
                originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
            End If

            Dim arlField() As String = originalHeaderRowNode.InnerText.Split(New [Char]() {" "c})
            Dim intJmlColoumn As Integer

            intJmlColoumn = 0

            For intI As Integer = 0 To arlField.Count - 1
                If Left(arlField(intI), 1).Trim = "<" Then
                    intJmlColoumn += 1
                End If
            Next

            Return intJmlColoumn
        End Function

        Private Function strReverseKalimat(ByVal pKalimat As String) As String
            Dim KalReverse As String = StrReverse(pKalimat.ToString())
            Dim IntKalPotong As Integer = 1

            For intO As Integer = 0 To Len(KalReverse)
                If Mid(KalReverse, intO + 1, 1) = ">" Then
                    Exit For
                End If
                IntKalPotong += 1
            Next

            KalReverse = Mid(KalReverse, IntKalPotong, Len(KalReverse))

            Return StrReverse(KalReverse)
        End Function

        Private Function splitFields(ByVal s As String) As String()
            Dim ret As List(Of String) = New List(Of String)()

            If s.ToString() = String.Empty Then
                Return ret.ToArray()
            End If

            If String.IsNullOrEmpty(s) Then
                Return ret.ToArray()
            End If

            Dim start As Integer = 0
            Dim done As Boolean = False

            While Not (done)
                Dim awal As Integer = s.IndexOf("<<", start)
                If awal = -1 Then
                    Exit While
                End If

                Dim akhir As Integer = s.IndexOf(">>", awal + 2)
                If akhir = -1 Then
                    Exit While
                End If

                Dim field As String = s.Substring(awal, akhir + 2 - awal)
                ret.Add(field)

                start = akhir + 2
                If start >= s.Length Then
                    Exit While
                End If
            End While

            Return ret.ToArray()
        End Function

        Public Function GetSortColoumHeader(ByVal totalDoc As WordprocessingDocument, ByVal dataTbl As DataTable) As IEnumerable(Of DataRow)
            Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
            Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

            Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
            If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
                originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
            End If

            Dim arlField() As String = splitFields(originalHeaderRowNode.InnerText)  'originalHeaderRowNode.InnerText.Split(New [Char]() {" "c})
            Dim strColoumHeader As String

            strColoumHeader = String.Empty

            If arlField.Count > 0 Then
                For intJ As Integer = 0 To arlField.Count - 1
                    If Replace(Replace(arlField(intJ), "<<", ""), ">>", "") = "CatName" And dataTbl.TableName = "LinkedDocuments" Then
                        strColoumHeader = strColoumHeader + "[CatSeqNo] ASC, "
                    Else
                        strColoumHeader = strColoumHeader + "[" + Replace(Replace(arlField(intJ), "<<", ""), ">>", "") + "] ASC, "
                    End If
                Next
            End If

            If strColoumHeader <> String.Empty Then
                If dataTbl.TableName = "LessonLearnedByCategory" Or dataTbl.TableName = "LessonLearnedByFormation" Then 'Or dataTbl.TableName = "LinkedDocuments" Then
                    strColoumHeader = strColoumHeader + " [Well] ASC, [Date] ASC, [Depth] ASC"
                Else
                    strColoumHeader = Left(strColoumHeader, Len(strColoumHeader) - 2)
                End If
            End If

            If dataTbl.Rows.Cast(Of DataRow).Any() Then
                Dim sortString As String = String.Format("{0}", strColoumHeader)
                Return dataTbl.Select("", sortString)
            Else
                Return Enumerable.Empty(Of DataRow)()
            End If
        End Function

        'Public Function GetSortColoumHeader(ByVal totalDoc As WordprocessingDocument, ByVal dataTbl As DataTable) As IEnumerable(Of DataRow)
        '    Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
        '    Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

        '    Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
        '    If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
        '        originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
        '    End If

        '    Dim arlField() As String = originalHeaderRowNode.InnerText.Split(New [Char]() {" "c})
        '    Dim strColoumHeader As String

        '    strColoumHeader = String.Empty

        '    For intI As Integer = 0 To arlField.Count - 1
        '        If Left(arlField(intI), 1).Trim = "<" Then
        '            If Left(StrReverse(arlField(intI).ToString()), 1) = ">" Then
        '                If Replace(Replace(arlField(intI), "<<", ""), ">>", "") = "CatName" And dataTbl.TableName = "LinkedDocuments" Then
        '                    strColoumHeader = strColoumHeader + "[CatSeqNo] ASC, "
        '                Else
        '                    strColoumHeader = strColoumHeader + "[" + Replace(Replace(arlField(intI), "<<", ""), ">>", "") + "] ASC, "
        '                End If
        '            Else
        '                arlField(intI) = strReverseKalimat(arlField(intI).ToString())
        '                strColoumHeader = strColoumHeader + "[" + Replace(Replace(arlField(intI), "<<", ""), ">>", "") + "] ASC, "

        '                Exit For
        '            End If
        '        End If
        '    Next

        '    If dataTbl.TableName = "LessonLearnedByCategory" Or dataTbl.TableName = "LessonLearnedByFormation" Then 'Or dataTbl.TableName = "LinkedDocuments" Then
        '        strColoumHeader = strColoumHeader + " [Well] ASC, [Date] ASC, [Depth] ASC"
        '    Else
        '        strColoumHeader = Left(strColoumHeader, Len(strColoumHeader) - 2)
        '    End If

        '    'strColoumHeader = Left(strColoumHeader, Len(strColoumHeader) - 2)
        '    'strColoumHeader = strColoumHeader + " [Well] ASC, [Date] ASC, [Depth] ASC"

        '    If dataTbl.Rows.Cast(Of DataRow).Any() Then
        '        Dim sortString As String = String.Format("{0} ", strColoumHeader)
        '        Return dataTbl.Select("", sortString)
        '    Else
        '        Return Enumerable.Empty(Of DataRow)()
        '    End If


        'End Function

        'Public Function GetHeaderFields(ByVal totalDoc As WordprocessingDocument) As String()
        '    Dim ndMainXML = CType(totalDoc.MainDocumentPart.RootElement, Document)
        '    Dim ndTable = ndMainXML.Body.Elements(Of Wordprocessing.Table)().First()

        '    Dim originalHeaderRowNode As Wordprocessing.TableRow = Nothing
        '    If ndTable.Elements(Of Wordprocessing.TableRow)().Count = 2 Then
        '        originalHeaderRowNode = ndTable.Elements(Of Wordprocessing.TableRow)().First()
        '    End If

        '    Dim arlField() As String = originalHeaderRowNode.InnerText.Split(New [Char]() {" "c})
        '    Dim arlFieldHsl() As String = Nothing
        '    Dim intCount As Integer = 0

        '    For intI As Integer = 0 To arlField.Count - 1
        '        If Left(arlField(intI), 1).Trim = "<" Then
        '            intCount += 1
        '        End If
        '    Next

        '    ReDim arlFieldHsl(intCount - 1)
        '    intCount = 0
        '    For intI As Integer = 0 To arlField.Count - 1
        '        If Left(arlField(intI), 1).Trim = "<" Then
        '            arlFieldHsl(intCount) = Replace(Replace(arlField(intI).ToString.Trim, "<<", ""), ">>", "")
        '            intCount += 1
        '        End If
        '    Next

        '    Return arlFieldHsl
        'End Function

        'Private Function RemoveRepeatedRows(ByVal totalDoc As WordprocessingDocument, ByVal dataTable As DataTable) As DataTable
        '    Dim dt As DataTable = New DataTable()
        '    Dim Field() As String
        '    Dim strField() As String

        '    Field = GetHeaderFields(totalDoc)

        '    ReDim strField(Field.Count - 1)
        '    For intI As Integer = 0 To dataTable.Rows.Count - 1
        '        Dim dr As DataRow = dataTable.Rows(intI)

        '        For intJ As Integer = 0 To Field.Count - 1
        '            If String.IsNullOrEmpty(strField(intJ)) Then
        '                strField(intJ) = dr(Field(intJ).ToString.Trim()).ToString()
        '            ElseIf strField(intJ) = dr(Field(intJ).ToString.Trim()).ToString() Then
        '                dr(Field(intJ).ToString.Trim()) = String.Empty
        '            Else
        '                strField(intJ) = dr(Field(intJ).ToString.Trim()).ToString()
        '                If intJ = 0 Then
        '                    Dim intJml As Integer = 1
        '                    For intK As Integer = 0 To Field.Count - 2
        '                        strField(intJ + intJml) = Nothing
        '                        intJml += 1
        '                    Next

        '                End If
        '            End If
        '        Next
        '    Next

        '    dt = dataTable
        '    Return dt
        'End Function

        Private Function GetHeaderRowXml(ByVal rawDataRows As IEnumerable(Of DataRow), ByVal originalHeaderRowNode As DocumentFormat.OpenXml.OpenXmlElement, ByVal dataTable As DataTable, ByVal mergeTable As MergeTable) As IEnumerable(Of String)
            Dim originalHeaderRowXml = If(originalHeaderRowNode IsNot Nothing, originalHeaderRowNode.InnerXml, "")

            Dim headerRowXml = New List(Of String)

            For Each rawDataRow In rawDataRows

                'This will be empty string if there is no header in the table
                Dim currHeaderRowXML = originalHeaderRowXml

                If mergeTable.GroupFieldList IsNot Nothing AndAlso mergeTable.GroupFieldList.Any() Then
                    For Each fieldDef In From mfi In mergeTable.GroupFieldList
                                         Select mfi.FieldItemDef
                        currHeaderRowXML = Utilities.XMLReplace(currHeaderRowXML, fieldDef.ColumnName, Utilities.GetFormattedTableValue(fieldDef, dataTable, rawDataRow))
                    Next
                End If

                headerRowXml.Add(currHeaderRowXML)
            Next

            Return headerRowXml
        End Function


        '--- YFC 20130527 ----------------------
        Private Function GetHeaderRow(ByVal rawDataRows As IEnumerable(Of DataRow), ByVal originalHeaderRowNode As DocumentFormat.OpenXml.OpenXmlElement, ByVal dataTable As DataTable, ByVal mergeTable As MergeTable) As DataTable
            Dim HeaderRowList() As String = Split(originalHeaderRowNode.InnerText.ToString.Trim, "<<")
            Dim dtHeaderRow As DataTable = New DataTable()
            Dim dataType As Type = Nothing

            For intK As Integer = 0 To HeaderRowList.Count - 1
                Dim HeaderRow As String = Replace(HeaderRowList(intK).ToString.Trim, ">>", "")
                If Not HeaderRow Is Nothing Then
                    For intI As Integer = 0 To dataTable.Columns.Count - 1
                        If dataTable.Columns(intI).ColumnName.Trim = HeaderRow Then
                            dataType = dataTable.Columns(intI).DataType
                            Exit For
                        End If
                    Next
                    dtHeaderRow.Columns.Add(HeaderRow.Trim, dataType)
                End If
            Next

            Dim intCount As Integer = 0

            For Each rawDataRow In rawDataRows
                If mergeTable.GroupFieldList IsNot Nothing AndAlso mergeTable.GroupFieldList.Any() Then
                    intCount = 0
                    For Each fieldDef In From mfi In mergeTable.GroupFieldList
                                         Select mfi.FieldItemDef

                        If dtHeaderRow.Columns(intCount).ToString.Trim = fieldDef.ColumnName.Trim Then
                            Dim drRow As DataRow = dtHeaderRow.Rows.Add()
                            drRow(fieldDef.ColumnName.Trim) = Utilities.GetFormattedTableValue(fieldDef, dataTable, rawDataRow)
                            intCount += 1
                        End If
                        dtHeaderRow.AcceptChanges()

                    Next
                End If
            Next



            Return dtHeaderRow
        End Function
        '--- YFC 20130527 ----------------------

        ''\\YFC 20120502
        Private Function GetFooterRowXml(ByVal rawDataRows As IEnumerable(Of DataRow), ByVal originalFooterRowNode As DocumentFormat.OpenXml.OpenXmlElement, ByVal dataTable As DataTable, ByVal mergeTable As MergeTable) As IEnumerable(Of String)
            Dim originalFooterRowXml = If(originalFooterRowNode IsNot Nothing, originalFooterRowNode.InnerXml, "")

            Dim footerRowXml = New List(Of String)

            For Each rawDataRow In rawDataRows

                'This will be empty string if there is no header in the table
                Dim currFooterRowXML = originalFooterRowXml

                If mergeTable.GroupFieldList IsNot Nothing AndAlso mergeTable.GroupFieldList.Any() Then
                    For Each fieldDef In From mfi In mergeTable.GroupFieldList
                                         Select mfi.FieldItemDef

                        currFooterRowXML = Utilities.XMLReplace(currFooterRowXML, fieldDef.ColumnName, CStr(Utilities.GetFormattedTableValue(fieldDef, dataTable, rawDataRow).Count))
                    Next
                End If

                footerRowXml.Add(currFooterRowXML)
            Next

            Return footerRowXml
        End Function

        Private Function XMLReplace(ByVal original As String, ByVal fieldName As String, ByVal replaceString As String) As String
            Return original.Replace(Encode(fieldName, True), Encode(replaceString))
        End Function

        Private Function Encode(ByVal original As String, Optional ByVal asField As Boolean = False) As String
            Static node As System.Xml.XmlElement
            If node Is Nothing Then
                node = New System.Xml.XmlDocument().CreateElement("convertNode")
            End If

            If asField Then
                node.InnerText = "<<" + original + ">>"
            Else
                node.InnerText = original


            End If

            Return node.InnerXml
        End Function

        Public Function GetFormattedDoubleValue(ByVal fd As FieldDefinition, ByVal newValue As Double) As String
            If fd.ColumnName.EndsWith("_UOM") Then
                Return MainWindow.Repository.Convertor.GetLabel(fd.LookupKey, MainWindow.CurrentUOMType)
            Else
                If fd.AppendSuffix AndAlso Not String.IsNullOrEmpty(fd.LookupKey) Then
                    Dim lbl As String = MainWindow.Repository.Convertor.GetLabel(fd.LookupKey, MainWindow.CurrentUOMType)
                    fd.Suffix = "(" + lbl + ")"
                End If

                Return fd.GetFormattedValue(newValue)
            End If
        End Function


        '//YFC 20120417
        Public Function geothermalGradientCalculation(ByVal fieldDef As FieldDefinition, ByVal dataTbl As String, _
                                                      ByVal row As Double, ByVal targetType As UnitConvertor.UnitMeasurmentType, _
                                                      ByVal currentRow As Integer, _
                                                      ByRef statusNull As String) As Double

            Try
                Dim dblValue As Double
                Dim dblHornerTemp As Double
                Dim dblWaterDepth As Double
                Dim dblLoogersDepth As Double
                Dim dblTemperature As Double
                Dim dblHornerTempMod As Double
                Dim dblShellTemp As Double
                Dim dblGradHornerTemp As Double
                Dim dblGradHornerModTemp As Double
                Dim dblGradShellTemp As Double
                Dim newValue As Double


                Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList(dataTbl)

                Dim barisRow As Integer = currentRow


                Const cHornerTemp As String = "HornerTemp"
                Const cHornerModTemp As String = "HornerModTemp"
                Const cAverageBHT As String = "AverageBHT"
                Const cGradHorner As String = "GradHorner"
                Const cGradHorderMod As String = "GradHorderMod"
                Const cAverageGrad As String = "AverageGrad"

                statusNull = ""

                If fieldDef.ColumnName = cHornerTemp Then
                    If bc.PropertyList(0).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblHornerTemp = 0
                        '    statusNull = "Y"
                    Else
                        dblValue = CDbl(bc.PropertyList(0).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Pressure_Data_TableGauge_Temperature", dblValue, targetType, dblHornerTemp)
                    End If
                    newValue = dblHornerTemp

                ElseIf fieldDef.ColumnName = cHornerModTemp Then
                    If bc.PropertyList(0).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblHornerTemp = 0
                        dblHornerTempMod = 0
                        '   statusNull = "Y"
                    Else
                        dblValue = CDbl(bc.PropertyList(0).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Pressure_Data_TableGauge_Temperature", dblValue, targetType, dblHornerTemp)
                        dblHornerTempMod = GeothermalGradient.getNewValue(cHornerModTemp, dblHornerTemp)
                    End If
                    newValue = dblHornerTempMod

                ElseIf fieldDef.ColumnName = cAverageBHT Then
                    If bc.PropertyList(0).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblHornerTemp = 0
                        dblHornerTempMod = 0
                        '    statusNull = "Y"
                    Else
                        dblValue = CDbl(bc.PropertyList(0).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Pressure_Data_TableGauge_Temperature", dblValue, targetType, dblHornerTemp)
                        dblHornerTempMod = GeothermalGradient.getNewValue(cHornerModTemp, dblHornerTemp)
                    End If
                    If bc.PropertyList(2).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblShellTemp = 0
                    Else
                        dblValue = CDbl(bc.PropertyList(2).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableSea_Bed_Temp", dblValue, targetType, dblShellTemp)
                    End If
                    newValue = (dblHornerTemp + dblHornerTempMod + dblShellTemp) / 3

                ElseIf fieldDef.ColumnName = cGradHorner Then
                    If bc.PropertyList(7).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblGradHornerTemp = 0
                        ' statusNull = "Y"
                    Else
                        dblValue = CDbl(bc.PropertyList(7).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableGeoGradient", dblValue, targetType, dblGradHornerTemp)
                    End If
                    newValue = dblGradHornerTemp

                ElseIf fieldDef.ColumnName = cGradHorderMod Then
                    If bc.PropertyList(0).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblHornerTemp = 0
                        dblHornerTempMod = 0
                        dblGradHornerModTemp = 0
                        '    statusNull = "Y"
                    Else
                        dblValue = CDbl(bc.PropertyList(0).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Pressure_Data_TableGauge_Temperature", dblValue, targetType, dblHornerTemp)
                        dblHornerTempMod = GeothermalGradient.getNewValue(cHornerModTemp, dblHornerTemp)

                        dblValue = CDbl(bc.PropertyList(4).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Well_TableWater_Depth", dblValue, targetType, dblWaterDepth)
                        dblValue = CDbl(bc.PropertyList(5).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableLoggers_Depth", dblValue, targetType, dblLoogersDepth)
                        dblValue = CDbl(bc.PropertyList(6).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableSea_Bed_Temp", dblValue, targetType, dblTemperature)
                        dblGradHornerModTemp = GeothermalGradient.getNewValue(cGradHorderMod, 0, dblWaterDepth, dblLoogersDepth, dblTemperature, dblHornerTempMod)
                    End If
                    newValue = dblGradHornerModTemp

                ElseIf fieldDef.ColumnName = cAverageGrad Then
                    If bc.PropertyList(0).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblHornerTemp = 0
                        dblHornerTempMod = 0
                        '    statusNull = "Y"
                    Else
                        dblValue = CDbl(bc.PropertyList(0).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Pressure_Data_TableGauge_Temperature", dblValue, targetType, dblHornerTemp)
                        dblHornerTempMod = GeothermalGradient.getNewValue(cHornerModTemp, dblHornerTemp)
                    End If
                    dblValue = CDbl(bc.PropertyList(4).BaseValues(barisRow).BaseValue)
                    MainWindow.Repository.Convertor.GetValue("Well_TableWater_Depth", dblValue, targetType, dblWaterDepth)
                    dblValue = CDbl(bc.PropertyList(5).BaseValues(barisRow).BaseValue)
                    MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableLoggers_Depth", dblValue, targetType, dblLoogersDepth)
                    dblValue = CDbl(bc.PropertyList(6).BaseValues(barisRow).BaseValue)
                    MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableSea_Bed_Temp", dblValue, targetType, dblTemperature)
                    dblGradHornerModTemp = GeothermalGradient.getNewValue(cGradHorderMod, 0, dblWaterDepth, dblLoogersDepth, dblTemperature, dblHornerTempMod)

                    If bc.PropertyList(7).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblGradHornerTemp = 0
                    Else
                        dblValue = CDbl(bc.PropertyList(7).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableGeoGradient", dblValue, targetType, dblGradHornerTemp)
                    End If
                    If bc.PropertyList(9).BaseValues(barisRow).BaseValue Is Nothing Then
                        dblGradShellTemp = 0
                    Else
                        dblValue = CDbl(bc.PropertyList(9).BaseValues(barisRow).BaseValue)
                        MainWindow.Repository.Convertor.GetValue("Wireline_Header_TableGeoGradient", dblValue, targetType, dblGradShellTemp)
                    End If
                    newValue = (dblGradHornerTemp + dblGradHornerModTemp + dblGradShellTemp) / 3

                Else
                    MainWindow.Repository.Convertor.GetValue(fieldDef.LookupKey, row, targetType, newValue)
                End If



                Return newValue
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Function

        Public Function geothermalGradientCalculation(ByVal fieldDef As FieldDefinition, ByVal dataTbl As String, _
                                                      ByVal row As Double, ByVal targetType As UnitConvertor.UnitMeasurmentType, _
                                                      ByVal currentKey As String, _
                                                      ByRef statusNull As String) As Double

            Try
                Dim bc As BaseClass = MainWindow.Repository.CurrentWell.GetBaseList(dataTbl)

                Dim barisRow As Integer = 0

                For Each dp As DatasetParameter In bc.DatasetParameterList
                    If (dp.ParameterKey = currentKey) Then
                        Exit For
                    End If
                    barisRow = barisRow + 1
                Next

                Return geothermalGradientCalculation(fieldDef, dataTbl, row, targetType, barisRow, statusNull)
            Catch ex As Exception
                'Logger.Log(ex)

                Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try
        End Function

        '\\YFC 20120502
        Public Function GetFormattedTableValue(ByVal fieldDef As FieldDefinition, ByVal dataTbl As DataTable, ByVal row As DataRow) As String
            Dim textData As String = ""
            If fieldDef IsNot Nothing Then
                If fieldDef.ColumnName.EndsWith("_UOM") Then
                    textData = MainWindow.Repository.Convertor.GetLabel(fieldDef.LookupKey, MainWindow.CurrentUOMType)
                Else


                    If dataTbl.Columns.Contains(fieldDef.ColumnName) Then
                        'YFC 20130304
                        If fieldDef.ColumnName = "Depth" Then
                            fieldDef.LookupKey = "Lessons_LearntLLDepth"
                        End If

                        If Not IsDBNull(row.Item(fieldDef.ColumnName)) Then
                            'do the conversion and possible formatting
                            If Not String.IsNullOrEmpty(fieldDef.LookupKey) Then
                                If (fieldDef.ColumnName = "Cuml_Time") Then
                                    textData = fieldDef.GetFormattedValue(CDbl(row.Item(fieldDef.ColumnName))) ' CDbl(row.Item(fieldDef.ColumnName)).ToString("0.00")
                                Else
                                    Dim newValue As Double
                                    Dim targetType As UnitConvertor.UnitMeasurmentType = MainWindow.CurrentUOMType
                                    MainWindow.Repository.Convertor.GetValue(fieldDef.LookupKey, CDbl(row.Item(fieldDef.ColumnName)), targetType, newValue)
                                    textData = GetFormattedDoubleValue(fieldDef, newValue)
                                End If
                                
                            Else
                                'If textData = "SubTotal" Then
                                '    MessageBox.Show("Uiiii")
                                'End If
                                textData = fieldDef.GetFormattedValue(row.Item(fieldDef.ColumnName))

                                If textData.StartsWith("{\rtf") OrElse textData.Contains("{\f") Then
                                    textData = GetFormattedText(textData)
                                End If

                            End If
                        Else
                            textData = ""
                        End If
                    End If
                End If
            End If
            Return textData
        End Function

        Public Function GetFormattedText(ByVal rtf As String) As String
            Static txTempControl As TextControl = Nothing
            If txTempControl Is Nothing Then
                txTempControl = New TextControl()
                txTempControl.CreateControl()
                txTempControl.FormattingPrinter = Nothing '"Display"
            End If
            'use the temp tx control to preload the rtf to get the text value
            txTempControl.ResetContents()
            txTempControl.Load(rtf, TXTextControl.StringStreamType.RichTextFormat)
            txTempControl.SelectAll()
            Return txTempControl.Selection.Text
        End Function

        'Public Sub RemoveAllPreviewTables(ByVal txControl As TextControl)
        '    Wrapper.RemoveAllTablesWithoutIds(txControl)
        'End Sub

        Public Sub RevertMergeTable(ByVal txControl As TextControl, ByVal mergeTbl As MergeTable)
            If mergeTbl.CurrentTableDefinitionState = MergeTable.TableDefinitionState.Definition Then
                Exit Sub
            End If

            Dim targetTable = Tables.GetTableByID(txControl, mergeTbl.DataTableID)
            If targetTable Is Nothing Then
                Exit Sub
            End If

            targetTable.Select()

            If mergeTbl.IsRepeatingTable Then

                For Each textField In From tf In txControl.TextFields.Cast(Of TextField)()
                                      Where tf.Name.StartsWith("<<")

                    textField.Text = textField.Name
                Next

            End If

            mergeTbl.FormatTable(txControl, targetTable, False)

            mergeTbl.CurrentTableDefinitionState = MergeTable.TableDefinitionState.Definition
        End Sub

        Private Sub RemovePreviewTableWithHeaders(ByVal txControl As TextControl, ByVal targetTable As TXTextControl.Table)
            Try
                Tables.MoveSelectionIntoNextTable(txControl, targetTable)
                Dim currentTable = txControl.Tables.GetItem()
                If currentTable.OuterMostTable IsNot Nothing Then
                    currentTable.OuterMostTable.Select()
                Else
                    currentTable.Select()
                End If
                Tables.RemoveTable(txControl, txControl.Tables.GetItem())
            Catch ex As ConditionNotMetException
                'Logger.Log(ex)
                Throw New CouldNotFindPreviewTableException("Could not find the preview table.", ex)
            Catch ex As CannotMoveFurtherException
                'Logger.Log(ex)
                Throw New CouldNotFindPreviewTableException("The text control disallowed further cursor movement while attempting to find the preview table.", ex)
            Catch ex As CouldNotRemoveTableException
                'Logger.Log(ex)
                Throw New CouldNotRemovePreviewTableException("Could not delete the preview table or one of its subtables.", ex)
            End Try
        End Sub

        Private Sub RemovePreviewTable(ByVal txControl As TextControl, ByVal targetTable As TXTextControl.Table)
            Try
                Tables.MoveSelectionIntoNextTable(txControl, targetTable)
                If Not txControl.Tables.Remove() Then
                    Throw New CouldNotRemovePreviewTableException("Could not delete the preview table")
                End If
            Catch ex As ConditionNotMetException
                'Logger.Log(ex)
                Throw New CouldNotFindPreviewTableException("Could not find the preview table", ex)
            End Try
        End Sub

        Public Sub EnsureAllTablesHaveIDs(ByVal textControl As TextControl)
            ' We are zipping tables without IDs to unused IDs here.
            ' When we upgrade to .NET 4 there is a Zip method for this.
            Using unusedIdEnumerator = Wrapper.FindUnusedTableIDs(textControl).GetEnumerator()
                For Each table In Aggregate t In textControl.GetTables()
                                  Where t.ID = 0
                                  Into ToList()

                    unusedIdEnumerator.MoveNext()
                    table.ID = unusedIdEnumerator.Current
                Next
            End Using
        End Sub
    End Module

    Public Class CouldNotFindPreviewTableException
        Inherits Exception

        Public Sub New()
        End Sub

        Public Sub New(ByVal message As String)
            MyBase.New(message)
        End Sub

        Public Sub New(ByVal message As String, ByVal innerException As Exception)
            MyBase.New(message, innerException)
        End Sub
    End Class

    Public Class CouldNotRemovePreviewTableException
        Inherits Exception

        Public Sub New()
        End Sub

        Public Sub New(ByVal message As String)
            MyBase.New(message)
        End Sub

        Public Sub New(ByVal message As String, ByVal innerException As Exception)
            MyBase.New(message, innerException)
        End Sub
    End Class
End Namespace
