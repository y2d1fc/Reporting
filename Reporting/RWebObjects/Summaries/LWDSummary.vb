Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LWDSummary
    Inherits BaseClass

#Region "Original query"
    'Dim sql = <temp>
    '                    SELECT 
    '                        tblSideTrack.WellID,
    '                        tblSideTrack.WellType,
    '                        LWD_HEADER.RunNo,
    '                        LWD_HEADER.ToolString_Desc, 
    '                        LWD_HEADER.Comments, 
    '                        BitRunData.DepthIn, 
    '                        BitRunData.DepthOut
    '                    FROM 
    '                        tblSideTrack 
    '                        INNER JOIN LWD_HEADER ON LWD_HEADER.Hole_ID=tblSideTrack.HoleID
    '                        INNER JOIN BitRunData ON LWD_HEADER.BitRun_ID=BitRunData.BitRun_ID 
    '                    WHERE 
    '                        tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
    '                    ORDER BY 
    '                        tblSidetrack.Sidetrack,
    '                        WellType,
    '                        DepthIn
    '                  </temp>.Value
#End Region

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)


        '//ARS-20111129
        'add new field:
        '- BitSize
        Try
            Dim sql = <temp>
                        SELECT 
                            tblSideTrack.WellID,
                            tblSideTrack.WellType,
                            LWD_HEADER.RunNo,
                            LWD_HEADER.ToolString_Desc, 
                            LWD_HEADER.Comments, 
                            BitRunData.DepthIn, 
                            BitRunData.DepthOut,
                            BitRunData.BitSize
                        FROM 
                            tblSideTrack 
                            INNER JOIN LWD_HEADER ON LWD_HEADER.Hole_ID=tblSideTrack.HoleID
                            INNER JOIN BitRunData ON LWD_HEADER.BitRun_ID=BitRunData.BitRun_ID 
                        WHERE 
                            tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            tblSidetrack.Sidetrack,
                            WellType,
                            DepthIn
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("DepthIn", "0.00")
            SetReportFormat("DepthOut", "0.00")
            SetReportFormat("BitSize", "0.0")  '//ARS-20111129

            ''Custom properties
            Dim depthIn As BaseProperty = GetProperty("DepthIn")
            Dim depthOut As BaseProperty = GetProperty("DepthOut")


            Dim intervalPropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim depIn As Double = 0
                    Dim depOut As Double = 0
                    Dim interval As Double = 0
                    If Not depthIn.BaseValues(i).ValueIsNull And Not depthOut.BaseValues(i).ValueIsNull Then
                        interval = CDbl(depthOut.BaseValues(i).BaseValue) - CDbl(depthIn.BaseValues(i).BaseValue)
                        intervalPropList.Add(New BaseProperty.ValueObject(interval, False))
                    Else
                        intervalPropList.Add(New BaseProperty.ValueObject(interval, True))
                    End If



                Next
                PropertyList.Add(New DoubleProperty("Interval", "Interval", Me, intervalPropList))

            End If

            SetReportFormat("Interval", "0.0")
            SetKeyOverride("Interval", "BitRunDataDepthIn")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "RunNo"
                        bp.DisplayName = "Run #"

                    Case "ToolString Desc"
                        bp.DisplayName = "Tool String"

                    Case "DepthIn"
                        bp.DisplayName = "Depth In"

                    Case "DepthOut"
                        bp.DisplayName = "Depth Out"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "MWD / FEWD Interval Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "MWDFEWDIntervalSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "BitRunData"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the MWD / FEWD Interval Summary for a well"
        End Get
    End Property
End Class
