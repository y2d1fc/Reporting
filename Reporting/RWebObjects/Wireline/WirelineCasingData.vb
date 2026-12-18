Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WirelineCasingData
    Inherits BaseClass

    Private Function createDT() As DataTable
        Dim dt As DataTable = New DataTable()
        Dim dc As DataColumn
        'Dim dr As DataRow

        dc = New DataColumn("FilterKey")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        dc = New DataColumn("Suite")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("String")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        dc = New DataColumn("Casing_Id")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Shoe")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Weight")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Casing_OD")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Hole_Size")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Shoe_Depth_TVDRT")
        dc.DataType = System.Type.GetType("System.Decimal")
        dt.Columns.Add(dc)

        dc = New DataColumn("Seq")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        Return dt
    End Function

    Private Function addRow(ByVal intI As Integer, ByVal dtRows As DataTable, ByVal intJ As Integer, ByVal dtCasingData As DataTable, ByVal dt As DataTable) As DataTable

        Dim dr As DataRow
        dr = dt.NewRow()
        dr("FilterKey") = dtRows.Rows(intI)("FilterKey")
        dr("Suite") = dtRows.Rows(intI)("Suite")
        dr("String") = dtCasingData.Rows(intJ)("String")
        dr("Casing_Id") = dtCasingData.Rows(intJ)("Casing_Id")
        dr("Shoe") = dtCasingData.Rows(intJ)("Shoe")
        dr("Weight") = dtCasingData.Rows(intJ)("Weight")
        dr("Casing_OD") = dtCasingData.Rows(intJ)("Casing_OD")
        dr("Hole_Size") = dtCasingData.Rows(intJ)("Hole_Size")
        dr("Shoe_Depth_TVDRT") = dtCasingData.Rows(intJ)("Shoe_Depth_TVDRT")
        dr("Seq") = dtRows.Rows(intI)("Seq")

        dt.Rows.Add(dr)

        Return dt
    End Function



    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql As String
            Dim dtCreateDT As DataTable = createDT()
            Dim dtHasil As DataTable = New DataTable()

            sql = <temp>
                        SELECT
                            Wireline_Header_Table.WHAuto AS 'FilterKey',
                            Wireline_Header_Table.Suite, 
                            Well_Casing_Table.String, 
                            Well_Casing_Table.Shoe, 
                            Well_Casing_Table.Weight, 
                            Well_Casing_Table.Casing_ID, 
                            Well_Casing_Table.Casing_OD, 
                            Well_Casing_Table.Hole_Size, 
                            Well_Casing_Table.Shoe_Depth_TVDRT, 
                            Well_Table.Seq 
                        FROM 
                            Well_Casing_Table 
                            INNER JOIN tblSideTrack AS tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID  And Wireline_Header_Table.Seq = Well_Casing_Table.Seq
                            INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq
                        WHERE 
                            tblSideTrack.HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> AND 
                            <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> AND 
                            Well_Casing_Table.Shoe &lt;= ISNULL(Wireline_Header_Table.Drillers_Shoe_Depth, 0)  
                          ORDER BY
                            Well_Casing_Table.Shoe DESC
                      </temp>.Value

            Dim dtRows = Me.Repository.GetDataTable(sql)
            'Dim whAuto As BaseProperty = GetProperty("FilterKey")

            For intI As Integer = 0 To dtRows.Rows.Count - 1
                sql = <temp>
                      SELECT
                        Drillers_Shoe_Depth 
                      FROM 
                        Wireline_Header_Table
                      WHERE 
                        HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> AND 
                        WHAuto =  <%= BaseClass.SqlGUID(dtRows.Rows(intI)("FilterKey").ToString()) %>  AND
                        Drillers_Shoe_Depth &lt;= ISNULL(Drillers_Shoe_Depth, 0)
                      ORDER BY Loggers_Shoe_Depth ASC
                  </temp>.Value

                Dim dtLoggersShoe = Me.Repository.GetDataTable(sql)
                Const tanda As String = "<="
                'Dim dtLoggersShoeProp As BaseProperty = GetProperty("Loggers_Shoe_Depth")

                sql = <temp>
                        SELECT  
                            String, 
                            Shoe, 
                            Weight, 
                            Casing_ID, 
                            Casing_OD, 
                            Hole_Size, 
                            Shoe_Depth_TVDRT
                        FROM 
                            Well_Casing_Table 
                        WHERE 
                            Shoe <%= tanda %><%= dtLoggersShoe.Rows(0)("Drillers_Shoe_Depth") %>  AND
                            HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>  
                        ORDER BY
                            Shoe DESC
                      </temp>.Value

                Dim dtCasingData = Me.Repository.GetDataTable(sql)

                If dtCasingData.Rows.Count > 0 Then
                    For intJ As Integer = 0 To dtCasingData.Rows.Count - 1
                        dtCreateDT = addRow(intI, dtRows, intJ, dtCasingData, dtCreateDT)
                    Next
                End If
            Next



            'sql = <temp>
            '          SELECT
            '            WHAuto AS 'FilterKey',  
            '            Loggers_Shoe_Depth 
            '          FROM 
            '            Wireline_Header_Table
            '          WHERE 
            '            HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> AND 
            '            <%= createSQLFilter("WHAuto") %>  AND
            '            Loggers_Shoe_Depth &lt;= ISNULL(Loggers_Shoe_Depth, 0)
            '          ORDER BY Loggers_Shoe_Depth ASC
            '      </temp>.Value

            'Dim dtLoggersShoe = Me.Repository.GetDataTable(sql)
            'Const tanda As String = "<="
            'Dim dtHasil As DataTable = New DataTable()

            'Dim loggerTable As BaseProperty = GetProperty("Loggers_Shoe_Depth")
            '    For Each bv As BaseProperty.ValueObject In loggerTable.BaseValues
            '        sql = <temp>
            '            SELECT TOP 1
            '                Wireline_Header_Table.WHAuto AS 'FilterKey',
            '                Wireline_Header_Table.Suite, 
            '                Well_Casing_Table.String, 
            '                Well_Casing_Table.Shoe, 
            '                Well_Casing_Table.Weight, 
            '                Well_Casing_Table.Casing_ID, 
            '                Well_Casing_Table.Casing_OD, 
            '                Well_Casing_Table.Hole_Size, 
            '                Well_Casing_Table.Shoe_Depth_TVDRT, 
            '                Well_Table.Seq 
            '            FROM 
            '                Well_Casing_Table 
            '                INNER JOIN tblSideTrack AS tblSideTrack ON Well_Casing_Table.HoleID = tblSideTrack.HoleID
            '                INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID  And Wireline_Header_Table.Seq = Well_Casing_Table.Seq
            '                INNER JOIN Well_Table ON tblSideTrack.WellID = Well_Table.Seq
            '            WHERE 
            '                tblSideTrack.HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %> AND 
            '                <%= createSQLFilter("Wireline_Header_Table.WHAuto") %> AND 
            '                Well_Casing_Table.Shoe &lt;= ISNULL(Wireline_Header_Table.Drillers_Shoe_Depth, 0) AND 
            '                Well_Casing_Table.Shoe <%= tanda %><%= bv.BaseValue %>
            '              ORDER BY
            '                Well_Casing_Table.Shoe DESC
            '          </temp>.Value

            '        Dim dt = Me.Repository.GetDataTable(sql)

            '        dtHasil = addRow(dt, dtHasil)
            '    Next
            

            
            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dtCreateDT)

            'loop thru and populate data for the default properties
            LoadData(dtCreateDT)



            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            SetReportFormat("Shoe", "0.0")
            SetReportFormat("Shoe_Depth_TVDRT", "0.0")
            SetReportFormat("Casing_OD", "0.000")
            SetReportFormat("Casing_ID", "0.0000")
            SetReportFormat("Weight", "0.00")
            SetReportFormat("Hole_Size", "0.0000")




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
            Return "Wireline Casing Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineCasingData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Casing_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline casing data for a well"
        End Get
    End Property
End Class
