Public Class usDXHelper

    Private Shared Function OpenIWorkbook(ByVal strPath As String) As DevExpress.Spreadsheet.IWorkbook
        Dim ssc As New DevExpress.XtraSpreadsheet.SpreadsheetControl
        ssc.LoadDocument(strPath)
        Return ssc.Document
    End Function

    Private Shared Function ImportWorkBookSheet(ByVal workbook As DevExpress.Spreadsheet.IWorkbook,
                                               ByVal strSheetName As String) As System.Data.DataTable
        Dim dtReturn As New System.Data.DataTable
        Dim worksheet As DevExpress.Spreadsheet.Worksheet = workbook.Worksheets.Item(strSheetName)
        Dim headerIndex As Integer = 0
        Dim lastColumIndex As Integer = worksheet.GetUsedRange().RightColumnIndex
        Dim lastRowIndex As Integer = worksheet.GetUsedRange().BottomRowIndex

        For colIndex As Integer = 0 To lastColumIndex
            Dim cellValue As String = worksheet.Cells(headerIndex, colIndex).DisplayText.Trim()
            If Not String.IsNullOrEmpty(cellValue) Then
                dtReturn.Columns.Add(New DataColumn(cellValue))
            End If
        Next

        For rowIndex As Integer = headerIndex + 1 To lastRowIndex
            Dim newRow As DataRow = dtReturn.NewRow
            For colIndex As Integer = 0 To lastColumIndex
                Dim cell = worksheet.Cells(rowIndex, colIndex)
                newRow(colIndex) = If(cell.Value.IsEmpty, DBNull.Value, cell.Value.ToObject)
            Next
            dtReturn.Rows.Add(newRow)
        Next
        dtReturn.AcceptChanges()
        Return dtReturn
    End Function

    Public Shared Function ImportExcel(ByVal strPath As String, ByVal strSheetName As String) As System.Data.DataTable
        Dim dtReturn As New System.Data.DataTable
        Dim workbook As DevExpress.Spreadsheet.IWorkbook = OpenIWorkbook(strPath)
        Return ImportWorkBookSheet(workbook, strSheetName)
    End Function

    Public Shared Function ImportExcel(ByVal strSheetName As String) As System.Data.DataTable
        Dim dtReturn As New System.Data.DataTable
        Dim ssc As New DevExpress.XtraSpreadsheet.SpreadsheetControl
        Using dlg As New OpenFileDialog
            dlg.Filter = "Excel files (*.xls;*.xlsx)|*.xls;*.xlsx"
            If dlg.ShowDialog() = DialogResult.OK Then
                dtReturn = ImportExcel(dlg.FileName, strSheetName)
            End If
        End Using
        Return dtReturn
    End Function

    Public Shared Function ImportExcelAllSheet() As List(Of System.Data.DataTable)
        Dim dtReturn As New List(Of System.Data.DataTable)
        Dim ssc As New DevExpress.XtraSpreadsheet.SpreadsheetControl
        Using dlg As New OpenFileDialog
            dlg.Filter = "Excel files (*.xls;*.xlsx)|*.xls;*.xlsx"
            If dlg.ShowDialog() = DialogResult.OK Then
                dtReturn = ImportExcelAllSheet(dlg.FileName)
            End If
        End Using
        Return dtReturn
    End Function

    Public Shared Function ImportExcelAllSheet(ByVal strPath As String) As List(Of System.Data.DataTable)
        Dim dtReturn As New List(Of System.Data.DataTable)
        Dim workbook As DevExpress.Spreadsheet.IWorkbook = OpenIWorkbook(strPath)
        For Each sht In workbook.Worksheets
            Dim dtNew As New DataTable(sht.Name)
            dtNew = ImportWorkBookSheet(workbook, sht.Name)
            dtReturn.Add(dtNew)
        Next
        Return dtReturn
    End Function

End Class
