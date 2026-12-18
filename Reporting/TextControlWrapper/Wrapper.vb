Imports TXTextControl
Imports System.Runtime.CompilerServices

Public Module Wrapper
    Public Sub MoveSelectionUntil(ByVal txControl As TextControl, ByVal condition As Func(Of Boolean), Optional ByVal moveUp As Boolean = False, Optional ByVal alwaysIterateOnce As Boolean = False)
        Dim reachedTheEnd As Func(Of TextControl, Boolean)
        If moveUp Then
            reachedTheEnd = AddressOf Wrapper.SelectionIsAtBeginningOfDocument
        Else
            reachedTheEnd = AddressOf Wrapper.SelectionIsAtEndOfDocument
        End If

        If alwaysIterateOnce Then
            Do
                Wrapper.MoveSelectionUntilInner(txControl, moveUp, reachedTheEnd)
            Loop Until condition()
        Else
            Do Until condition()
                Wrapper.MoveSelectionUntilInner(txControl, moveUp, reachedTheEnd)
            Loop
        End If
    End Sub

    Public Function SelectionIsAtBeginningOfDocument(ByVal txControl As TextControl) As Boolean
        Return txControl.Selection.Start = 0
    End Function

    Public Function SelectionIsAtEndOfDocument(ByVal txControl As TextControl) As Boolean
        Return txControl.Selection.Start = txControl.Text.Length
    End Function

    Private Sub MoveSelectionUntilInner(ByVal txControl As TextControl, ByVal moveUp As Boolean, ByVal reachedTheEnd As Func(Of TextControl, Boolean))
        Try
            Wrapper.MoveSelectionOneStep(txControl, moveUp)
        Catch ex As CannotMoveFurtherException
            If reachedTheEnd(txControl) Then
                Throw New ConditionNotMetException("The end of the document was reached before the required condition was met.", ex)
            Else
                Throw New CannotMoveFurtherException("The text control disallowed further movement before the required condition was met.", ex)
            End If
        End Try
    End Sub

    Private Sub MoveSelectionOneStep(ByVal txControl As TextControl, ByVal moveUp As Boolean)
        Dim oldPosition = txControl.Selection.Start

        If moveUp Then
            txControl.Selection.Start -= 1
        Else
            txControl.Selection.Start += 1
        End If

        If txControl.Selection.Start = oldPosition Then
            Throw New CannotMoveFurtherException("Text control will not allow further cursor movement.", Nothing)
        End If
    End Sub

    Public Sub RemoveAllTablesWithoutIds(ByVal txControl As TextControl)
        Do Until txControl.Tables.GetItem(0) Is Nothing
            txControl.Tables.Remove(0)

            Dim objLine As TXTextControl.Line
            objLine = txControl.Lines.GetItem(txControl.Selection.Start)
            txControl.Selection.Length = objLine.Length
            txControl.Clear()
        Loop
    End Sub

    <Extension()>
    Public Function GetSections(ByVal txControl As TextControl) As IEnumerable(Of Section)
        Return txControl.Sections.Cast(Of Section)()
    End Function

    <Extension()>
    Public Function GetTables(ByVal txControl As TextControl) As IEnumerable(Of Table)
        Return txControl.Tables.Cast(Of Table)()
    End Function

    <Extension()>
    Public Function GetHeadersAndFooters(ByVal section As Section) As IEnumerable(Of HeaderFooter)
        Return section.HeadersAndFooters.Cast(Of HeaderFooter)()
    End Function

    <Extension()>
    Public Function GetPageNumberFields(ByVal headerFooter As HeaderFooter) As IEnumerable(Of PageNumberField)
        Return headerFooter.PageNumberFields.Cast(Of PageNumberField)()
    End Function

    Public Function FindUnusedTableIDs(ByVal textControl As TextControl) As IEnumerable(Of Integer)
        Return From i In Enumerable.Range(10, Short.MaxValue)
               Where textControl.Tables.GetItem(i) Is Nothing

    End Function

    Public Function FindUnusedTableID(ByVal textControl As TextControl) As Integer
        ' Table IDs must be between 10 and Short.MaxValue:
        ' http://www.textcontrol.com/en_US/support/documentation/dotnet/n_table.id.htm
        'Static previousHighest As Integer = 9
        Dim previousHighest As Integer = getLargestTableId(textControl)

        ' Start at previousHighest + 1 and then loop back around to 10
        Dim indices = Enumerable.Concat(Enumerable.Range(previousHighest + 1, Short.MaxValue - previousHighest),
                                        Enumerable.Range(10, previousHighest - 10 + 1))

        For Each i In indices
            If textControl.Tables.GetItem(i) Is Nothing Then
                previousHighest = i
                Return i
            End If
        Next

        Throw New Exception("Couldn't find an unused table ID")
    End Function

    ''' <summary>
    ''' '//ARS-20111111-a
    ''' this function will return the highest value of tableID that exist in document
    ''' we ignore the skipped numbers that have not been used as table Id
    ''' so the newly created table always has a biggest value of id.
    ''' To assign a new Id, always add this returned value with 1, because the returned number is already used by another table
    ''' </summary>
    ''' <param name="textControl"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' this function is to replace the FindUnusedTableID function
    ''' Table IDs must be between 10 and Short.MaxValue:
    ''' http://www.textcontrol.com/en_US/support/documentation/dotnet/n_table.id.htm
    ''' </remarks>
    Private Function getLargestTableId(ByVal textControl As TextControl) As Integer

        Dim largest As Integer = 9
        For Each tbl As TXTextControl.Table In textControl.Tables
            largest = IIf(tbl.ID > largest, tbl.ID, largest)
        Next
        Return largest
    End Function
End Module