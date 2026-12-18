Imports System.Data.SqlClient

Public Class LithologyIntervals
    Inherits BaseClass

    Private _formationsList As New List(Of FormationData)

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        recordFormationData(wellDefn.HoleId)

        Try
            Dim sql = <temp>
                        SELECT 
                            ST.HoleID,
                            Top_Depth, 
                            Bottom_Depth, 
                            ROP_Min, 
                            ROP_Max, 
                            ROP_Average, 
                            Descriptions, 
                            Comments 
                        FROM 
                            tblSidetrack AS ST,
                            Morning_Report_Table AS MR, 
                            Interval_Table AS I 
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND
                            ST.HoleID = MR.HoleID AND
                            MR.MRAuto = I.MRAuto
                        ORDER BY 
                            I.Top_Depth
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'Custom properties

            Dim formationNames As New List(Of BaseProperty.ValueObject)
            If dt.Rows.Count > 0 Then
                For Each r As DataRow In dt.Rows
                    Dim foundFormation As FormationData = Nothing
                    For Each f As FormationData In _formationsList
                        If Not IsDBNull(r.Item("Top_Depth")) AndAlso CDbl(r.Item("Top_Depth")) > f.ActualMd AndAlso r.Item("HoleID").ToString = f.HoleId Then
                            'bFound = True
                            foundFormation = f
                        End If
                    Next
                    If Not foundFormation Is Nothing Then
                        formationNames.Add(New BaseProperty.ValueObject(foundFormation.FormationName, False))
                    Else
                        formationNames.Add(New BaseProperty.ValueObject(String.Empty, True))
                    End If

                Next

            End If
            PropertyList.Add(New StringProperty("Formation_Name", "Formation Name", Me, formationNames))


            'Set default report format if required
            SetReportFormat("Top_Depth", "0.0")
            SetReportFormat("Bottom_Depth", "0.0")

            SetReportFormat("ROP_Min", "0.0")
            SetReportFormat("ROP_Max", "0.0")
            SetReportFormat("ROP_Average", "0.0")



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Private Sub recordFormationData(ByVal holeId As String)
        'Requires some preprocessing

        Dim sql = <temp>
                    SELECT 
                        Actual_Prognosis_MD,
                        Formation_Name,
                        FTAuto,
                        ST.HoleID
                    FROM 
                        tblSidetrack AS ST,
                        Well_Formation_Tops_Table AS WFT,
                        LU_Formations AS F 
                    WHERE 
                        ST.HoleID = <%= SqlGUID(holeId) %> 
                        AND WFT.HoleID = ST.HoleID 
                        AND F.FormationID = WFT.FormationID 
                        AND Actual_Prognosis_MD IS NOT NULL 
                    ORDER BY 
                        Actual_Prognosis_MD
                  </temp>.Value

        Dim dt = Me.Repository.GetDataTable(sql)

        If dt.Rows.Count > 0 Then
            For Each r As DataRow In dt.Rows
                Dim fm As New FormationData
                If Not IsDBNull(r.Item("FTAuto")) Then
                    fm.FtAuto = r.Item("FTAuto").ToString
                End If
                If Not IsDBNull(r.Item("Formation_Name")) Then
                    fm.FormationName = CStr(r.Item("Formation_Name"))
                End If
                If Not IsDBNull(r.Item("Actual_Prognosis_MD")) Then
                    fm.ActualMd = CDbl(r.Item("Actual_Prognosis_MD"))
                End If
                fm.HoleId = r.Item("HoleID").ToString
                _formationsList.Add(fm)
            Next
        End If

    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Lithology Intervals"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LithologyIntervals"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Interval_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the well lithology intervals"
        End Get
    End Property

    Public Class FormationData
        Private _formationName As String
        Private _actualMD As Double
        Private _holeID As String
        Private _ftAuto As String



        Public Sub New()

        End Sub

        Public Property FormationName() As String
            Get
                Return _formationName
            End Get
            Set(ByVal value As String)
                _formationName = value
            End Set
        End Property

        Public Property ActualMd() As Double
            Get
                Return _actualMD
            End Get
            Set(ByVal value As Double)
                _actualMD = value
            End Set
        End Property

        Public Property HoleId() As String
            Get
                Return _holeID
            End Get
            Set(ByVal value As String)
                _holeID = value
            End Set
        End Property

        Public Property FtAuto() As String
            Get
                Return _ftAuto
            End Get
            Set(ByVal value As String)
                _ftAuto = value
            End Set
        End Property
    End Class
End Class
