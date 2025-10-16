Public Class usDXPrint

#Region "VAR & CONST"

    Public Const cETDataAware = 0, cETWYSIWYG = 1
    Public Const cTEMValue = 0, cTEMText = 1
    Public Const cEFXls = 0, cEFXlsx = 1

    Private Shared MyReportTitle As String = ""
    Private Shared MyReportFooter As String = ""
    Private Shared strFontType As String = "Tahoma"
    Private Shared intFontSize As Integer = 10

    Private Shared grdMain As New GridControl
    Private Shared grdView As New DevExpress.XtraGrid.Views.Grid.GridView

    Public Shared bolPrint As Boolean = False
    Public Shared bolExport As Boolean = False

#End Region

    Public Shared Sub Preview(grdRpt As DevExpress.XtraGrid.GridControl, Optional ByVal strPaperKind As System.Drawing.Printing.PaperKind = System.Drawing.Printing.PaperKind.Ledger, Optional ByVal bolLandscape As Boolean = False,
                       Optional ByVal strReportTitle As String = "", Optional ByVal strReportFooter As String = "")
        Try
            Dim myLink As New PrintableComponentLink(New PrintingSystem())
            myLink.PaperKind = strPaperKind
            myLink.Landscape = bolLandscape
            myLink.Margins = New System.Drawing.Printing.Margins(0.1, 0.1, 0.1, 0.1)
            myLink.PrintingSystem.Document.AutoFitToPagesWidth = 1
            myLink.Component = grdRpt
            myLink.VerticalContentSplitting = VerticalContentSplitting.Smart
            If strReportTitle <> "" Then
                MyReportTitle = strReportTitle
                AddHandler myLink.CreateReportHeaderArea, AddressOf MyLink_CreateReportHeaderArea
            End If
            If strReportFooter <> "" Then
                MyReportFooter = strReportFooter
                AddHandler myLink.CreateReportFooterArea, AddressOf MyLink_CreateReportFooterArea
            End If

            'tes
            'If strReportTitle <> "" Then
            '    MyReportTitle = strReportTitle
            '    AddHandler myLink.CreateReportHeaderArea, AddressOf MyLink_CreateReportHeaderArea
            'End If
            'If strReportFooter <> "" Then
            '    MyReportFooter = strReportFooter
            '    AddHandler myLink.CreateReportFooterArea, AddressOf MyLink_CreateReportFooterArea
            'End If

            'AddHandler myLink.CreateReportFooterArea, AddressOf MyLink_CreateReportFooterArea
            '

            'AddHandler myLink.CreateMarginalHeaderArea, AddressOf Link_CreateMarginalHeaderArea

            'Dim headerArea As DevExpress.XtraPrinting.PageHeaderArea = New DevExpress.XtraPrinting.PageHeaderArea
            'headerArea.Content.Add("PT. MUSIM MAS JAYALAH SELALU]")
            'headerArea.LineAlignment = DevExpress.XtraPrinting.BrickAlignment.Near
            'Dim header As DevExpress.XtraPrinting.PageHeaderFooter = New DevExpress.XtraPrinting.PageHeaderFooter(headerArea, Nothing)
            'myLink.PageHeaderFooter = header

            'Dim footerArea As DevExpress.XtraPrinting.PageFooterArea = New DevExpress.XtraPrinting.PageFooterArea
            'footerArea.Content.Add("[Page #]")
            'footerArea.LineAlignment = DevExpress.XtraPrinting.BrickAlignment.Near
            'Dim footer As DevExpress.XtraPrinting.PageHeaderFooter = New DevExpress.XtraPrinting.PageHeaderFooter(Nothing, footerArea)
            'myLink.PageHeaderFooter = footer

            'myLink.Component = grdRpt
            If Not bolPrint Then
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.Print, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.PrintDirect, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.PrintSelection, CommandVisibility.None)
            End If
            If Not bolExport Then
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportCsv, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportFile, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportGraphic, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportHtm, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportMht, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportPdf, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportRtf, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportTxt, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportXls, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportXlsx, CommandVisibility.None)
                myLink.PrintingSystem.SetCommandVisibility(PrintingSystemCommand.ExportXps, CommandVisibility.None)
            End If


            myLink.ShowPreview()
        Catch ex As Exception
            UI.usForm.frmMessageBox(ex.Message)
        End Try
    End Sub

    Public Shared Sub PreviewDt(dtTable As DataTable, Optional ByVal strPaperKind As System.Drawing.Printing.PaperKind = System.Drawing.Printing.PaperKind.Ledger, Optional ByVal bolLandscape As Boolean = False,
                       Optional ByVal strReportTitle As String = "", Optional ByVal strReportFooter As String = "")
        Try
            InitializeGrid(dtTable)

            Dim myLink As New PrintableComponentLink(New PrintingSystem())
            myLink.PaperKind = strPaperKind
            myLink.Landscape = bolLandscape
            myLink.Margins = New System.Drawing.Printing.Margins(0.1, 0.1, 0.1, 0.1)
            myLink.PrintingSystem.Document.AutoFitToPagesWidth = 1
            myLink.Component = grdMain
            myLink.VerticalContentSplitting = VerticalContentSplitting.Smart
            If strReportTitle <> "" Then
                MyReportTitle = strReportTitle
                AddHandler myLink.CreateReportHeaderArea, AddressOf MyLink_CreateReportHeaderArea
            End If
            If strReportFooter <> "" Then
                MyReportFooter = strReportFooter
                AddHandler myLink.CreateReportFooterArea, AddressOf MyLink_CreateReportFooterArea
            End If
            myLink.ShowPreview()

            ResetGrid()
            'grdMain.Dispose()
            'grdView.Dispose()
        Catch ex As Exception
            UI.usForm.frmMessageBox(ex.Message)
        End Try
    End Sub

    Private Shared Sub MyLink_CreateReportHeaderArea(ByVal sender As Object, ByVal e As DevExpress.XtraPrinting.CreateAreaEventArgs)
        Dim brick As DevExpress.XtraPrinting.TextBrick
        Dim MyTitleFont As New Font(strFontType, intFontSize)
        Dim strTitleSize As SizeF = TextRenderer.MeasureText(MyReportTitle, MyTitleFont)
        'MessageBox.Show("width = " & strTitleSize.Width.ToString & vbCrLf & "height = " & strTitleSize.Height.ToString)

        'Dim TitleStart As Integer = (PageWidth - strTitleSize.Width)
        brick = e.Graph.DrawString(MyReportTitle, Color.Navy, New RectangleF(0, 0, e.Graph.ClientPageSize.Width, strTitleSize.Height + 10), DevExpress.XtraPrinting.BorderSide.None)
        'brick.HorzAlignment = DevExpress.Utils.HorzAlignment.Center
        brick.Font = New Font(strFontType, intFontSize)
        brick.StringFormat = New DevExpress.XtraPrinting.BrickStringFormat(StringAlignment.Center)

        'Dim brick2 As DevExpress.XtraPrinting.TextBrick
        'brick2 = e.Graph.DrawString(Format(Today.Date, "dd/MM/yyyy"), Color.Navy, New RectangleF(0, strTitleSize.Height + 10, e.Graph.ClientPageSize.Width, strTitleSize.Height + 10), DevExpress.XtraPrinting.BorderSide.None)
        'brick2.Font = New Font(strFontType, intFontSize)
        'brick2.StringFormat = New DevExpress.XtraPrinting.BrickStringFormat(StringAlignment.Near)

        'Dim brick3 As DevExpress.XtraPrinting.TextBrick
        'brick3 = e.Graph.DrawString(MyReportTitle, Color.Navy, New RectangleF(0, strTitleSize.Height + 20, e.Graph.ClientPageSize.Width, strTitleSize.Height + 10), DevExpress.XtraPrinting.BorderSide.None)
        'brick3.Font = New Font(strFontType, intFontSize)
        'brick3.StringFormat = New DevExpress.XtraPrinting.BrickStringFormat(StringAlignment.Center)

        'Dim brick4 As DevExpress.XtraPrinting.TextBrick
        'brick4 = e.Graph.DrawString(MyReportTitle, Color.Navy, New RectangleF(0, strTitleSize.Height + 30, e.Graph.ClientPageSize.Width, strTitleSize.Height + 10), DevExpress.XtraPrinting.BorderSide.None)
        'brick4.Font = New Font(strFontType, intFontSize)
        'brick4.StringFormat = New DevExpress.XtraPrinting.BrickStringFormat(StringAlignment.Center)
    End Sub

    Private Shared Sub MyLink_CreateReportFooterArea(ByVal sender As Object, ByVal e As DevExpress.XtraPrinting.CreateAreaEventArgs)
        Dim brick As DevExpress.XtraPrinting.TextBrick
        Dim MyTitleFont As New Font(strFontType, intFontSize)
        Dim strFooterSize As SizeF = TextRenderer.MeasureText(MyReportTitle, MyTitleFont)

        brick = e.Graph.DrawString(MyReportFooter, Color.Navy, New RectangleF(0, 0, e.Graph.ClientPageSize.Width, strFooterSize.Height), DevExpress.XtraPrinting.BorderSide.None)
        brick.Font = New Font(strFontType, intFontSize)
        brick.StringFormat = New DevExpress.XtraPrinting.BrickStringFormat(StringAlignment.Center)
    End Sub

    'Sub Link_CreateMarginalHeaderArea(ByVal sender As Object, ByVal e As CreateAreaEventArgs)
    '    Dim Brick As PageInfoBrick = e.Graph.DrawPageInfo(PageInfo.DateTime, "", Color.DarkBlue, _
    '       New RectangleF(0, 0, 100, 20), BorderSide.None)
    '    Brick.LineAlignment = BrickAlignment.Center
    '    Brick.Alignment = BrickAlignment.Center
    '    Brick.AutoWidth = True
    'End Sub

    Public Shared Sub ExportToExcel(obj As Form, grdMain As DevExpress.XtraGrid.GridControl, strFileName As String, strSheetName As String, Optional ByVal bolShowGroupSummary As Boolean = False, Optional ByVal bolShowTotalSummary As Boolean = False,
                                   Optional ByVal bytExportType As Byte = 0, Optional ByVal bytTextExportMode As Byte = 0, Optional ByVal bytExcelFormat As Byte = 0)

        Dim ofdExport As New FolderBrowserDialog
        Dim strPath As String = ""
        With ofdExport
            If .ShowDialog() = Windows.Forms.DialogResult.OK Then
                strPath = .SelectedPath & "\Result_" & strFileName & "_"
                strPath = strPath & Now.Year.ToString & Format(Now.Month, "00") & Format(Now.Day, "00") & "_" & Format(Now.Hour, "00") & Format(Now.Minute, "00") & Format(Now.Second, "00") & IIf(bytExcelFormat = cEFXls, ".xls", ".xlsx")

                If Not UI.usForm.frmAskQuestion("Save data to " & strPath & "?") Then Exit Sub
                Try
                    obj.Cursor = Cursors.WaitCursor
                    Dim advOption As New Object
                    Select Case bytExcelFormat
                        Case cEFXls : advOption = New XlsExportOptionsEx()
                        Case cEFXlsx : advOption = New XlsxExportOptionsEx()
                    End Select
                    advOption.AllowGrouping = DevExpress.Utils.DefaultBoolean.True
                    If bolShowGroupSummary Then advOption.ShowGroupSummaries = DevExpress.Utils.DefaultBoolean.True
                    If bolShowTotalSummary Then advOption.ShowTotalSummaries = DevExpress.Utils.DefaultBoolean.True
                    Select Case bytExportType
                        Case cETDataAware : advOption.ExportType = DevExpress.Export.ExportType.DataAware
                        Case cETWYSIWYG : advOption.ExportType = DevExpress.Export.ExportType.WYSIWYG
                    End Select
                    advOption.SheetName = strSheetName
                    Select Case bytTextExportMode
                        Case cTEMValue : advOption.TextExportMode = TextExportMode.Value
                        Case cTEMText : advOption.TextExportMode = TextExportMode.Text
                    End Select
                    Select Case bytExcelFormat
                        Case cEFXls : grdMain.ExportToXls(strPath.Trim, advOption)
                        Case cEFXlsx : grdMain.ExportToXlsx(strPath.Trim, advOption)
                    End Select
                    UI.usForm.frmMessageBox("Export data success. " & strPath)
                Catch ex As Exception
                    UI.usForm.frmMessageBox(ex.Message)
                End Try
            End If
        End With
        obj.Cursor = Cursors.Default
        ofdExport.Dispose()
    End Sub

    Public Shared Sub ExportToExcelDt(obj As Form, dtTable As DataTable, strFileName As String, strSheetName As String, Optional ByVal bolShowGroupSummary As Boolean = False, Optional ByVal bolShowTotalSummary As Boolean = False,
                                   Optional ByVal bytExportType As Byte = 0, Optional ByVal bytTextExportMode As Byte = 0, Optional ByVal bytExcelFormat As Byte = 0)

        InitializeGrid(dtTable)
        ExportToExcel(obj, grdMain, strFileName, strSheetName, bolShowGroupSummary, bolShowTotalSummary, bytExportType, bytTextExportMode, bytExcelFormat)
        ResetGrid()
    End Sub

    Public Shared Sub InitializeGrid(dtTable As DataTable)
        grdMain.ViewCollection.Add(grdView)
        grdMain.MainView = grdView
        grdMain.BindingContext = New BindingContext
        grdMain.DataSource = dtTable
        grdView.PopulateColumns()
        grdView.OptionsView.ColumnHeaderAutoHeight = DevExpress.Utils.DefaultBoolean.True
        grdMain.ForceInitialize()

    End Sub

    Public Shared Sub ResetGrid()
        grdMain.MainView = Nothing
        grdMain.ViewCollection.Remove(grdView)
    End Sub

End Class
