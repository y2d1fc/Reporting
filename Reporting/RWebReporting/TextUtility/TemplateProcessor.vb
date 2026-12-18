Imports System.Data
Imports TXTextControl

Namespace TextUtility
    Public Class TemplateProcessor
        Private components As System.ComponentModel.IContainer
        Private WithEvents mailMerge As TXTextControl.DocumentServer.MailMerge
        Private WithEvents serverTextControl As TXTextControl.ServerTextControl

        Private CustomerData As New DataTable
        Private ConnectionData As DataSet

        Public Sub New()

            Me.components = New System.ComponentModel.Container
            Me.mailMerge = New TXTextControl.DocumentServer.MailMerge(Me.components)
            Me.serverTextControl = New TXTextControl.ServerTextControl
            '
            'mailMerge1
            '
            Me.mailMerge.RemoveEmptyFields = True
            Me.mailMerge.TextComponent = Me.serverTextControl
            Me.mailMerge.UseTemplateFormat = True
        End Sub

        Public Sub Generate(ByVal templateFileName As String)
            'Create DataSet


            ' load the template
            mailMerge.LoadTemplate(templateFileName, TXTextControl.DocumentServer.FileFormat.WordprocessingML)

            createData()
            'Build the report dataset
            BuildBusinessObject(0)
            'BuildBusinessObject(0)

            ' merge the template
            mailMerge.Merge(CustomerData, False)

            'save
            ' save the content in the byte array and pass it to the browser
           
            
        End Sub

        Private Sub createData()
            CustomerData.Columns.AddRange(New DataColumn() {New DataColumn("title"), _
                                         New DataColumn("last_name"), _
                                         New DataColumn("address_line_1"), _
                                         New DataColumn("state")})

            ' add the data rows
            CustomerData.Rows.Add(New String() {"Mr.", "Jackson", "23 Pineville-Matthews-Rd.", "NC"})
            CustomerData.Rows.Add(New String() {"Mr.", "Magee", "23 Pineville-Matthews-Rd.", "NC"})



            ConnectionData = New DataSet()
            Dim wellTable As New DataTable("wells")

            wellTable.Columns.AddRange(New DataColumn() {New DataColumn("Amount"), _
                                          New DataColumn("credit"), _
                                          New DataColumn("addressline_1"), _
                                          New DataColumn("state1")})

            wellTable.Rows.Add(New String() {"100", "5000", "23 Pineville-Matthews-Rd.", "NC"})
            wellTable.Rows.Add(New String() {"200", "10000", "23 Pineville-Matthews-Rd.", "NC"})

            ConnectionData.Tables.Add(wellTable)
        End Sub


        Private Sub BuildBusinessObject(ByVal row As Integer)

            mailMerge.MergeBlocks(ConnectionData)
        End Sub


        Private Sub mailMerge_BlockRowMerged(ByVal sender As System.Object, ByVal e As TXTextControl.DocumentServer.MailMerge.BlockRowMergedEventArgs) Handles mailMerge.BlockRowMerged
            ' this event is fired for all rows in connections data
            ' retrieve and change the block row data to realize an alternate row color
            'If e.DataRowNumber Mod 2 = 0 Then
            '    Dim tempServer As New TXTextControl.ServerTextControl()
            '    tempServer.Create()

            '    tempServer.Load(e.MergedBlockRow, TXTextControl.BinaryStreamType.InternalUnicodeFormat)

            '    ' change the background color of all tables to gray
            '    For Each curTable As TXTextControl.Table In tempServer.Tables
            '        curTable.Rows.GetItem(1).CellFormat.BackColor = System.Drawing.Color.LightGray
            '    Next

            '    ' apply the changed data
            '    Dim data As Byte() = Nothing
            '    tempServer.Save(data, TXTextControl.BinaryStreamType.InternalUnicodeFormat)
            '    e.MergedBlockRow = data
            '    tempServer.Dispose()
            'End If
        End Sub

        Private Sub mailMerge1_DataRowMerged(ByVal sender As System.Object, ByVal e As TXTextControl.DocumentServer.MailMerge.DataRowMergedEventArgs) Handles mailMerge.DataRowMerged
            ' this event is fired for all rows in the customer data
            Dim saveSettings As New TXTextControl.SaveSettings()
            mailMerge.SaveDocument("C:\Users\joe\Documents\RWebDocuments\mergedoc2.doc", TXTextControl.StreamType.MSWord, saveSettings)


            ' save the merged document
            Dim filename As String = String.Format("C:\Users\joe\Documents\RWebDocuments\NewMergeDoc{0}.doc", e.DataRowNumber.ToString)
            mailMerge.SaveDocument(filename, TXTextControl.StreamType.MSWord, saveSettings)

            ' mailMerge1.SaveDocument(Server.MapPath(filename), TXTextControl.StreamType.AdobePDF, saveSettings)

            ' add the filename to an ArrayList
            'fileList.Add(filename)

            ' create a new business object for the next data row
            If e.DataRowNumber < CustomerData.Rows.Count - 1 Then
                BuildBusinessObject(e.DataRowNumber + 1)
            End If
        End Sub
    End Class
End Namespace