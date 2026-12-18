Option Strict On

Imports RWebObjects
Imports RWebReporting.TextUtility
Imports TextControlWrapper
Imports System.Collections.ObjectModel


Namespace State
    Public Class DocumentState
        Public Sub New()

        End Sub

        Public Sub New(ByVal forDocType As ucBaseEditor.DocumentType, ByVal forWellDefn As WellDefinition, ByVal dailyTemplate As Boolean) ', Optional ByVal forWellDefnMulti As ObservableCollection(Of WellDefinition) = Nothing)
            Me.DocType = forDocType
            If forWellDefn IsNot Nothing Then
                Me.UomType = forWellDefn.WellUomType
                Me.WellId = forWellDefn.WellId
                Me.HoleID = forWellDefn.HoleId
                'Me.ReportVersion = forWellDefn.ReportVersion
                Me.QueryLessonLearned = forWellDefn.QueryLessonLearned 'YFC 20130521
                'YFC 20120825
                If forDocType = ucBaseEditor.DocumentType.MasterTemplate And dailyTemplate = True Then
                    forWellDefn.DGRDate = Nothing
                    forWellDefn.DGRDateKey = Nothing 'YFC 20130107
                End If
                Me.DGRDate = forWellDefn.DGRDate
                Me.DGRDateKey = forWellDefn.DGRDateKey 'YFC 20130107

                'For intI As Integer = 0 To forWellDefnMulti.Count - 1
                '    Me.HoleIDMulti.Add(forWellDefnMulti(intI).HoleId)
                '    Me.WellNameMulti.Add(forWellDefnMulti(intI).WellName)
                'Next

            End If

            Me.DGRTemplate = dailyTemplate
        End Sub

        Public Property DGRTemplate As Boolean
        Public Property DocType As ucBaseEditor.DocumentType
        Public Property HoleID As String
        Public Property Sections As New SerializableDictionary(Of Integer, SectionState)
        Public Property UomType As UnitConvertor.UnitMeasurmentType
        Public Property WellId As String
        Public Property QueryLessonLearned As String 'YFC 20130521
        'add YFC 20120721
        Public Property DGRDate As String
        Public Property DGRDateKey As String 'YFC 20130107
        'Public Property ReportVersion As String 'YFC 20130522

        Public Property HoleIDMulti As New ObservableCollection(Of String)
        Public Property WellNameMulti As New ObservableCollection(Of String)




        Public Function SafeGetSectionState(ByVal sectionNumber As Integer) As SectionState
            Dim sectionState As SectionState = Nothing
            If Not Me.Sections.TryGetValue(sectionNumber, sectionState) Then
                sectionState = New SectionState()
                Me.Sections(sectionNumber) = sectionState
            End If
            Return sectionState
        End Function

        Public Sub SetSectionState(ByVal sectionNumber As Integer, ByVal value As SectionState)
            Me.Sections(sectionNumber) = value
        End Sub

        Public Sub InsertSectionStateAfter(ByVal sectionNumber As Integer)
            ' Move every section below this one down by one
            For Each key In From k In Me.Sections.Keys
                            Where k > sectionNumber
                            Order By k Descending

                Me.Sections.Add(key + 1, Me.Sections(key))
                Me.Sections.Remove(key)
            Next

            Dim numberFormat = (From kvp In Me.Sections
                                Where kvp.Key <= sectionNumber
                                Order By kvp.Key Descending
                                Select nf = kvp.Value.NumberFormat).FirstOrDefault()

            Me.Sections.Add(sectionNumber + 1, New SectionState(Nothing, numberFormat))
        End Sub

        Public Sub PopulateSections(ByVal txControl As TXTextControl.TextControl)
            For Each section In txControl.GetSections()
                If Not Me.Sections.ContainsKey(section.Number) Then
                    Dim firstPageNumberField = Aggregate hf In section.GetHeadersAndFooters()
                                               From pageNumberField In hf.GetPageNumberFields()
                                               Select pageNumberField
                                               Into FirstOrDefault()

                    If firstPageNumberField IsNot Nothing Then
                        Me.Sections(section.Number) = New SectionState(Nothing, firstPageNumberField.NumberFormat)
                    Else
                        Me.Sections(section.Number) = New SectionState(Nothing, TXTextControl.NumberFormat.ArabicNumbers)
                    End If
                End If
            Next
        End Sub

    End Class
End Namespace