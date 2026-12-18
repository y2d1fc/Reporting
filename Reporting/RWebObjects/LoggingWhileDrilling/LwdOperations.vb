Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdOperations
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
                            O.LWDHeader_ID AS 'FilterKey', 
                            LWD_HEADER.RunNo, 
                            LWD_HEADER.SCRunNo as 'Service Co Run#',
                            C.Class_Name, 
                            SC.SubClass_Name, 
                            O.DateTimeStart, 
                            O.DateTimeEnd, 
                            O.Description
                        FROM 
                            LU_LWD_SUBCLASS AS SC 
                            INNER JOIN LU_LWD_CLASS AS C ON SC.Class_ID = C.Class_ID
                            INNER JOIN LWD_OPS AS O ON SC.SubClass_ID = O.SubClass_ID
                            INNER JOIN LWD_HEADER ON LWD_HEADER.LWDHeader_ID = O.LWDHeader_ID 
                        WHERE 
                            <%= createSQLFilter("O.LWDHeader_ID") %>
                        ORDER BY  
                            O.DateTimeStart ASC
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            '//ARS-20111223
            'adding Ellapsed field (= interval between DateTimeStart and DateTimeEnd)
            'its value in hh:mm format
            Dim bpStart As BaseProperty = GetProperty("DateTimeStart")
            Dim bpEnd As BaseProperty = GetProperty("DateTimeEnd")
            Dim bpEllapsed As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim dtStart As DateTime
                    Dim dtEnd As DateTime
                    Dim dtEllapsed As TimeSpan
                    Dim strEllapsed As String = String.Empty

                    If Not bpStart.BaseValues(i).ValueIsNull Then
                        dtStart = CType(bpStart.BaseValues(i).BaseValue, DateTime)
                        If Not bpEnd.BaseValues(i).ValueIsNull Then
                            dtEnd = CType(bpEnd.BaseValues(i).BaseValue, DateTime)
                            dtEllapsed = dtEnd.Subtract(dtStart)

                            Dim h As Integer = dtEllapsed.Hours
                            Dim m As Integer = dtEllapsed.Minutes


                            'strEllapsed = String.Format("{0:00}:{1:00}", CInt(dtEllapsed.TotalMinutes / 60), dtEllapsed.Minutes)

                            'Perhitungan dalam format hh:MM, crostab dalam Jam (Hours) hh. YFC 20230418
                            strEllapsed = Format(h, "00") + ":" + Format(m, "00")
                        End If
                    End If


                    bpEllapsed.Add(New BaseProperty.ValueObject(strEllapsed, False, bpStart.BaseValues(i).BaseKey))

                Next
                PropertyList.Add(New StringProperty("Ellapsed", "Ellapsed", Me, bpEllapsed))

            End If

            SetReportFormat("Ellapsed", "hh:mm")

            '//end of ARS-20111223

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "Class Name"
                        bp.DisplayName = "Class"

                    Case "SubClass Name"
                        bp.DisplayName = "Sub class"

                    Case "DateTimeStart"
                        bp.DisplayName = "Date Start"

                    Case "DateTimeEnd"
                        bp.DisplayName = "Date End"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Operations"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDOperations"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_OPS"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD operations data for a well"
        End Get
    End Property
End Class
