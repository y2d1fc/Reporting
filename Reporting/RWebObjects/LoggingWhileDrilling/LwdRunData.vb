Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdRunData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            'Dim sql = <temp>
            '            SELECT 
            '                LWDHeader_ID AS 'FilterKey', 
            '                RunNo,
            '                SCRunNo,
            '                Engineers, 
            '                LU_MasterContractors.ContractorName 
            '            FROM 
            '                LWD_HEADER 
            '                LEFT OUTER JOIN LU_MasterContractors ON LWD_HEADER.ServiceCo_ID = LU_MasterContractors.ContractorID 
            '            WHERE 
            '                <%= createSQLFilter("LWDHeader_ID") %>
            '            ORDER BY
            '                RunNo
            '          </temp>.Value

            Dim sql = <temp>
                        SELECT 
	                        LWDHeader_ID AS 'FilterKey', 
                            RunNo,
                            SCRunNo,
                            Engineers, 
                            LU_MasterContractors.ContractorName,
                            LWD_HEADER.ToolString_Desc,
                            LWD_HEADER.Comments as Comments,
	                        BitSize,
	                        DepthIn,
	                        DepthOut	 
                        FROM 
                            LWD_HEADER 
                            LEFT OUTER JOIN LU_MasterContractors ON LWD_HEADER.ServiceCo_ID = LU_MasterContractors.ContractorID 
                            INNER JOIN BitRunData ON LWD_HEADER.BitRun_ID = BitRunData.BitRun_ID 
		                        AND  BitRunData.Well_ID = LWD_HEADER.Well_ID 
		                        AND BitRunData.Hole_ID = LWD_HEADER.Hole_ID
                        WHERE 
                            <%= createSQLFilter("LWDHeader_ID") %>
                        ORDER BY
                            RunNo
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("DepthIn", "0.00")
            SetKeyOverride("DepthIn", "BitRunDataDepthIn")

            SetReportFormat("DepthOut", "0.00")
            SetKeyOverride("DepthOut", "BitRunDataDepthOut")

            SetReportFormat("BitSize", "0.0")
            SetKeyOverride("BitSize", "BitRunDataBitSize")

            ''Custom properties
            Dim depthIn As BaseProperty = GetProperty("DepthIn")
            Dim depthOut As BaseProperty = GetProperty("DepthOut")


            Dim intervalPropList As New List(Of BaseProperty.ValueObject)

            '//ARS-20111223
            'note:
            'while counting Drilled field (= interval between depOut and depIn),
            'do not manually convert depthOut and depthIn using rep.Convertor,
            'we count the interval as it is in their current unit and
            'we will attach the same unit into Drilled field, so the Drilled field will be converted automaticaly based on template's unit system

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim depIn As Double = 0
                    Dim depOut As Double = 0
                    Dim drilled As Double = 0
                    If Not depthIn.BaseValues(i).ValueIsNull Then
                        'rep.Convertor.GetValue(depthIn.LookupKey, CDbl(depthIn.BaseValues(i).BaseValue), wellDefn.WellUomType, depIn)  '//ARS-20111223
                        depIn = CDbl(depthIn.BaseValues(i).BaseValue)   '//ARS-20111223
                        If Not depthOut.BaseValues(i).ValueIsNull Then
                            'rep.Convertor.GetValue(depthOut.LookupKey, CDbl(depthOut.BaseValues(i).BaseValue), wellDefn.WellUomType, depOut)   '//ARS-20111223
                            depOut = CDbl(depthOut.BaseValues(i).BaseValue)   '//ARS-20111223
                            drilled = Math.Abs(depOut - depIn)
                        End If
                    End If

                    intervalPropList.Add(New BaseProperty.ValueObject(drilled, False, depthIn.BaseValues(i).BaseKey))

                Next
                PropertyList.Add(New DoubleProperty("Interval", "Interval", Me, intervalPropList))

            End If

            SetReportFormat("Interval", "0.00")
            SetKeyOverride("Interval", "BitRunDatadepthIn")    '//ARS-20111223

            
            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "SCRunNo"
                        bp.DisplayName = "Service Co Run #"

                    Case "ContractorName"
                        bp.DisplayName = "Contractor Name"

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
            Return "LWD Run Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDRunData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_HEADER"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD Run Data for a well"
        End Get
    End Property
End Class
