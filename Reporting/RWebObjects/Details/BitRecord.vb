Imports System.Data.SqlClient

Public Class BitRecord
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            * 
                        FROM 
                            BitRunData 
                        WHERE 
                            Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            DateIn
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "BitRunNo"
                        bp.DisplayName = "Bit Run #"
                    Case "BitSize"
                        bp.DisplayName = "Bit Size"

                    Case "DateIn"
                        bp.DisplayName = "Date Bit In"

                    Case "DateOut"
                        bp.DisplayName = "Date Bit Out"

                    Case "BitName"
                        bp.DisplayName = "Bit Name"
                    Case "BitMaker"
                        bp.DisplayName = "Bit Maker"
                    Case "BitCode"
                        bp.DisplayName = "IADC Bit Code"
                    Case "BitType"
                        bp.DisplayName = "Bit Type"
                    Case "DepthIn"
                        bp.DisplayName = "Depth Bit In "
                    Case "DepthOut"
                        bp.DisplayName = "Depth Bit Out"
                    Case "No Jets"
                        bp.DisplayName = "# Jets"
                    Case "Min FlowRate"
                        bp.DisplayName = "Min Flow Rate"
                    Case "Max FlowRate"
                        bp.DisplayName = "Max Flow Rate"
                    Case "Avg FlowRate"
                        bp.DisplayName = "Avg Flow Rate"
                    Case "IADC BitGrade"
                        bp.DisplayName = "IADC Bit Grade"

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Bit Record"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "BitRecord"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "BitRunData"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Bit record list for a well"
        End Get
    End Property


End Class
