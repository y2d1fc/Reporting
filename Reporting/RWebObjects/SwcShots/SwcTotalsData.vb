Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class SwcTotalsData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120427 add filter hole id
            Dim sql = <temp>
                    SELECT 
                        S.WRAuto AS 'FilterKey', 
                        Count(Shot_Number) AS Total_Cores_Attempted 
                    FROM 
                        SWC_Shot_Table AS S  
                        INNER JOIN Wireline_Run_Table AS R ON S.WRAuto = R.WRAuto
                        INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto 
                        INNER JOIN tblSideTrack AS ST ON B.HoleID = ST.HoleID
                    WHERE
                        <%= createSQLFilter("S.WRAuto") %> AND ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                    GROUP BY 
                        S.WRAuto
                </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            Dim boughtProp As BaseProperty = New IntegerProperty("Bought", "Bought", Me)
            Dim emptyProp As BaseProperty = New IntegerProperty("Empty", "Empty", Me)
            Dim lostInHoleProp As BaseProperty = New IntegerProperty("LostInHole", "Lost In Hole", Me)
            Dim misfireProp As BaseProperty = New IntegerProperty("Misfire", "Misfire", Me)
            Dim rejectedProp As BaseProperty = New IntegerProperty("Rejected", "Rejected", Me)

            'Dim boughtBool As Boolean = False
            'Dim emptyBool As Boolean = False
            'Dim lostInHoleBool As Boolean = False
            'Dim misfireBool As Boolean = False
            'Dim rejectedBool As Boolean = False


            PropertyList.Add(boughtProp)
            PropertyList.Add(emptyProp)
            PropertyList.Add(lostInHoleProp)
            PropertyList.Add(misfireProp)
            PropertyList.Add(rejectedProp)

            '//YFC 20120427 add filter hole id
            Dim sql3 = <temp>
                                SELECT DISTINCT
                                    S.WRAuto AS WRAuto
                                FROM SWC_Shot_Table AS S  
                                    INNER JOIN Wireline_Run_Table AS R ON S.WRAuto = R.WRAuto
                                    INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto
                                WHERE <%= createSQLFilter("S.WRAuto") %> AND B.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                                GROUP BY 
                                    S.WRAuto, 
                                    Result</temp>.Value

            Dim dt3 = Me.Repository.GetDataTable(sql3)

            If dt3.Rows.Count > 0 Then
                For i = 0 To dt3.Rows.Count - 1
                    Dim sql2 = <temp>
                                SELECT 
                                    S.WRAuto as 'FilterKey', 
                                    Count(Result) AS ThisTotal, 
                                    Result   
                                FROM SWC_Shot_Table AS S  
                                    INNER JOIN Wireline_Run_Table AS R ON S.WRAuto = R.WRAuto
                                    INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto
                                WHERE S.WRAuto = <%= SqlGUID(dt3.Rows(i)("WRAuto").ToString) %>
                                GROUP BY 
                                    S.WRAuto, 
                                    Result</temp>.Value

                    Dim dt2 = Me.Repository.GetDataTable(sql2)

                    If dt2.Rows.Count > 0 Then

                        Dim boughtBool As Boolean = False
                        Dim emptyBool As Boolean = False
                        Dim lostInHoleBool As Boolean = False
                        Dim misfireBool As Boolean = False
                        Dim rejectedBool As Boolean = False

                        For Each r As DataRow In dt2.Rows
                            If Not IsDBNull(r.Item("Result")) Then
                                Select Case r.Item("Result").ToString.ToLower
                                    Case "bought"
                                        boughtProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
                                        boughtBool = True
                                    Case "empty"
                                        emptyProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
                                        emptyBool = True
                                    Case "lost in hole"
                                        lostInHoleProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
                                        lostInHoleBool = True
                                    Case "misfire"
                                        misfireProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
                                        misfireBool = True
                                    Case "rejected"
                                        rejectedProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
                                        misfireBool = True
                                End Select
                            End If
                        Next

                        If boughtBool = False Then
                            boughtProp.RecordValue(0, False, "")
                        End If

                        If emptyBool = False Then
                            emptyProp.RecordValue(0, False, "")
                        End If

                        If lostInHoleBool = False Then
                            lostInHoleProp.RecordValue(0, False, "")
                        End If

                        If misfireBool = False Then
                            misfireProp.RecordValue(0, False, "")
                        End If

                        If rejectedBool = False Then
                            rejectedProp.RecordValue(0, False, "")
                        End If

                    End If
                Next
            End If


            ''//YFC 20120427 add filter hole id
            'Dim sql2 = <temp>
            '                    SELECT 
            '                        S.WRAuto as 'FilterKey', 
            '                        Count(Result) AS ThisTotal, 
            '                        Result   
            '                    FROM SWC_Shot_Table AS S  
            '                        INNER JOIN Wireline_Run_Table AS R ON S.WRAuto = R.WRAuto
            '                        INNER JOIN Wireline_Header_Table B on R.WHAuto = B.WHAuto
            '                    WHERE <%= createSQLFilter("S.WRAuto") %> AND B.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
            '                    GROUP BY 
            '                        S.WRAuto, 
            '                        Result</temp>.Value

            'Dim dt2 = Me.Repository.GetDataTable(sql2)

            'Dim boughtProp As BaseProperty = New IntegerProperty("Bought", "Bought", Me)
            'Dim emptyProp As BaseProperty = New IntegerProperty("Empty", "Empty", Me)
            'Dim lostInHoleProp As BaseProperty = New IntegerProperty("LostInHole", "Lost In Hole", Me)
            'Dim misfireProp As BaseProperty = New IntegerProperty("Misfire", "Misfire", Me)
            'Dim rejectedProp As BaseProperty = New IntegerProperty("Rejected", "Rejected", Me)

            'PropertyList.Add(boughtProp)
            'PropertyList.Add(emptyProp)
            'PropertyList.Add(lostInHoleProp)
            'PropertyList.Add(misfireProp)
            'PropertyList.Add(rejectedProp)

            'If dt2.Rows.Count > 0 Then
            '    For Each r As DataRow In dt2.Rows
            '        If Not IsDBNull(r.Item("Result")) Then
            '            Select Case r.Item("Result").ToString.ToLower
            '                Case "bought"
            '                    boughtProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
            '                Case "empty"
            '                    emptyProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
            '                Case "lost in hole"
            '                    lostInHoleProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
            '                Case "misfire"
            '                    misfireProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
            '                Case "rejected"
            '                    rejectedProp.RecordValue(r.Item("ThisTotal"), False, r.Item("FilterKey").ToString)
            '            End Select
            '        End If
            '    Next

            '    '\\YFC 20120427 Set 0 jika tidak ada datanya 
            '    If boughtProp.BaseValues.Count = 0 Then
            '        boughtProp.RecordValue(0, False, "")
            '    End If

            '    If emptyProp.BaseValues.Count = 0 Then
            '        emptyProp.RecordValue(0, False, "")
            '    End If

            '    If lostInHoleProp.BaseValues.Count = 0 Then
            '        lostInHoleProp.RecordValue(0, False, "")
            '    End If

            '    If misfireProp.BaseValues.Count = 0 Then
            '        misfireProp.RecordValue(0, False, "")
            '    End If

            '    If rejectedProp.BaseValues.Count = 0 Then
            '        rejectedProp.RecordValue(0, False, "")
            '    End If

            'End If

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "SWC Shots Totals Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "SWCShotsTotalsData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "SWC_Shot_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "SWC Shots"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the SWC Shots total data for a well"
        End Get
    End Property
End Class
