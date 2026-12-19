Imports System.Data.SqlClient
Imports System.Collections.Generic
Imports System.Globalization
Imports GemBox.Spreadsheet

Partial Public Class eRequest_TE

    ' The project uses GemBox Free mode. Never silently discard evidence at its limits.
    Private Const EvidenceReportRowsPerSheet As Integer = 150
    Private Const EvidenceReportSheetLimit As Integer = 5
    Private Const EvidenceReportLimitMessage As String = "The complete numbered evidence report exceeds the current GemBox workbook limit. No partial report was generated."

    Private Class NumberedEvidenceRow
        Public ItemNumber As String = ""
        Public Title As String = ""
        Public Remarks As String = ""
        Public CN As String = ""
        Public Uploaded As String = ""
        Public Uploader As String = ""
        Public Picture As String = ""
        Public FileStatus As String = ""
        Public IsHeading As Boolean
    End Class

    ' All existing evidence print actions now use the numbered report.
    Private Sub EMakingPrint(bmID As String, isPdf As Boolean)
        If Not IsSelectedAttachmentBM(bmID) Then Exit Sub
        Dim bmNumber As Integer = Integer.Parse(bmID)
        Dim photos As New DataTable()
        Dim files As New DataTable()
        Dim machine As String = ""
        Dim contextLine As String = ""
        Dim timingLine As String = ""
        Dim showBeforeFiles As Boolean = MayViewAttachment("BEFORE")
        Dim showAfterFiles As Boolean = MayViewAttachment("AFTER")
        Dim attachmentsReady As Boolean = AttachmentTableReady()

        Using connection As New SqlConnection(connStr)
            connection.Open()
            Using command As New SqlCommand("SELECT MCNo, TesterNo, DeviceName, LOTNo, [Process], StartOfRepair, EndOfRepair, WaitingTime1, RepairTime1 FROM dbo.ViewTEData_Test WHERE bmID=@bmID", connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = bmNumber
                Using reader As SqlDataReader = command.ExecuteReader()
                    If Not reader.Read() Then Exit Sub
                    machine = reader("MCNo").ToString()
                    contextLine = "Process: " & reader("Process").ToString() & "   |   Machine: " & machine &
                        "   |   Tester: " & reader("TesterNo").ToString() & "   |   Device: " & reader("DeviceName").ToString() &
                        "   |   Lot: " & reader("LOTNo").ToString()
                    Dim waiting As Decimal
                    Dim repair As Decimal
                    Dim stopTime As String = "N/A"
                    If Decimal.TryParse(reader("WaitingTime1").ToString(), waiting) AndAlso Decimal.TryParse(reader("RepairTime1").ToString(), repair) Then
                        stopTime = (waiting + repair).ToString() & " mins."
                    End If
                    timingLine = "Start repair: " & EvidenceReportDate(reader("StartOfRepair")) & "   |   End repair: " &
                        EvidenceReportDate(reader("EndOfRepair")) & "   |   Total stop time: " & stopTime
                End Using
            End Using
            Using command As New SqlCommand("SELECT BMEvidenceID, Condition, BMEvidence_Category, BMEvidence_Title, BMEvidence_Desc, BMEvidence_ImgFile, TelekoEvidence, CN, BMEvidence_DateTime, BMEvidence_UploadedBy FROM dbo.TEBMEvidenceMaking WHERE bmID=@bmID ORDER BY BMEvidenceID", connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = bmNumber
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(photos)
                End Using
            End Using
            If attachmentsReady AndAlso (showBeforeFiles OrElse showAfterFiles) Then
                Using command As New SqlCommand("SELECT Condition, FileName, FileBytes, Remarks, UploadedAt, UploadedBy FROM dbo.TEBMAttachment WHERE bmID=@bmID AND ((Condition='BEFORE' AND @before=1) OR (Condition='AFTER' AND @after=1)) ORDER BY AttachmentID", connection)
                    command.Parameters.Add("@bmID", SqlDbType.Int).Value = bmNumber
                    command.Parameters.Add("@before", SqlDbType.Bit).Value = showBeforeFiles
                    command.Parameters.Add("@after", SqlDbType.Bit).Value = showAfterFiles
                    Using adapter As New SqlDataAdapter(command)
                        adapter.Fill(files)
                    End Using
                End Using
            End If
        End Using

        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim workbook As New ExcelFile()
        Try
            For Each condition As String In {"BEFORE", "AFTER"}
                Dim rows As List(Of NumberedEvidenceRow) = BuildNumberedEvidenceRows(photos, files, condition,
                    attachmentsReady AndAlso If(condition = "BEFORE", showBeforeFiles, showAfterFiles))
                WriteNumberedEvidenceSheets(workbook, condition, bmID, contextLine, timingLine, rows)
            Next

            ' Historical records with no recognizable side must not disappear from the new report.
            Dim legacyRows As New List(Of NumberedEvidenceRow)
            For Each saved As DataRow In photos.Rows
                Dim condition As String = saved("Condition").ToString().Trim().ToUpperInvariant()
                If condition <> "BEFORE" AndAlso condition <> "AFTER" Then
                    AddNumberedPhotoRows(legacyRows, saved, "", True)
                End If
            Next
            If legacyRows.Count > 0 Then
                legacyRows.Insert(0, New NumberedEvidenceRow With {.Title = "HISTORICAL EVIDENCE - CONDITION NOT RECORDED OR UNRECOGNIZED", .IsHeading = True})
                WriteNumberedEvidenceSheets(workbook, "LEGACY", bmID, contextLine, timingLine, legacyRows)
            End If
        Catch ex As InvalidOperationException When ex.Message = EvidenceReportLimitMessage
            ShowQualityEvidenceMessage(EvidenceReportLimitMessage)
            Exit Sub
        End Try

        Dim fileName As String = "BM-" & bmID & "-Evidence"
        If isPdf Then
            Dim options As New GemBox.Spreadsheet.PdfSaveOptions()
            options.ImageDpi = 220
            options.SelectionType = SelectionType.EntireFile
            workbook.Save(Response, fileName & ".pdf", options)
        Else
            Dim options As New XlsxSaveOptions()
            options.ImageDpi = 220
            workbook.Save(Response, fileName & ".xlsx", options)
        End If
    End Sub

    Private Function EvidenceReportDate(value As Object) As String
        Dim result As DateTime
        If DateTime.TryParse(Convert.ToString(value), result) Then Return result.ToString("MM-dd-yyyy hh:mm:ss tt", CultureInfo.InvariantCulture)
        Return "N/A"
    End Function

    Private Function BuildNumberedEvidenceRows(photos As DataTable, files As DataTable, condition As String, canListFiles As Boolean) As List(Of NumberedEvidenceRow)
        Dim result As New List(Of NumberedEvidenceRow)
        For item As Integer = 1 To EvidenceItems.GetLength(0)
            If Not EvidenceItemVisible(item, condition) Then Continue For
            Dim number As String = If(item <= 19, item.ToString(), "")
            Dim heading As String = EvidenceHeading(item, condition)
            Dim details As New List(Of NumberedEvidenceRow)
            If item = 19 Then
                If canListFiles Then
                    For Each attachment As DataRow In files.Rows
                        If attachment("Condition").ToString().Trim().ToUpperInvariant() <> condition Then Continue For
                        details.Add(New NumberedEvidenceRow With {
                            .ItemNumber = number, .Title = attachment("FileName").ToString(),
                            .Remarks = attachment("Remarks").ToString(), .Uploaded = EvidenceReportDate(attachment("UploadedAt")),
                            .Uploader = attachment("UploadedBy").ToString(), .FileStatus = "Attached file (" & attachment("FileBytes").ToString() & " bytes)"
                        })
                    Next
                ElseIf AttachmentTableReady() Then
                    heading &= " - attachment listing not available for this access"
                End If
            Else
                For Each saved As DataRow In photos.Rows
                    If saved("Condition").ToString().Trim().ToUpperInvariant() <> condition Then Continue For
                    If EvidenceSlot(saved("BMEvidence_Category").ToString(), saved("BMEvidence_Title").ToString(), condition) = item Then
                        AddNumberedPhotoRows(details, saved, number, False)
                    End If
                Next
            End If
            If details.Count = 0 AndAlso (item <> 19 OrElse canListFiles) AndAlso EvidenceItemAvailable(item, condition) Then
                heading &= " - NO EVIDENCE RECORDED"
            End If
            result.Add(New NumberedEvidenceRow With {.ItemNumber = number, .Title = heading, .IsHeading = True})
            result.AddRange(details)
        Next

        ' Omit opposite-side placeholders, but retain actual saved history under its own heading.
        Dim historical As New List(Of NumberedEvidenceRow)
        For Each saved As DataRow In photos.Rows
            If saved("Condition").ToString().Trim().ToUpperInvariant() <> condition Then Continue For
            Dim slot As Integer = EvidenceSlot(saved("BMEvidence_Category").ToString(), saved("BMEvidence_Title").ToString(), condition)
            If slot = 0 OrElse Not EvidenceItemVisible(slot, condition) Then AddNumberedPhotoRows(historical, saved, "", True)
        Next
        If historical.Count > 0 Then
            result.Add(New NumberedEvidenceRow With {.Title = "HISTORICAL / UNMAPPED EVIDENCE", .IsHeading = True})
            result.AddRange(historical)
        End If
        Return result
    End Function

    Private Sub AddNumberedPhotoRows(rows As List(Of NumberedEvidenceRow), saved As DataRow, number As String, historical As Boolean)
        Dim category As String = saved("BMEvidence_Category").ToString()
        Dim title As String = saved("BMEvidence_Title").ToString()
        Dim remarks As String = saved("BMEvidence_Desc").ToString()
        Dim reference As String = saved("BMEvidence_ImgFile").ToString().Trim()
        If reference = "~" Then reference = ""
        Dim teleko As String = If(category = "TELEKO EVIDENCE", saved("TelekoEvidence").ToString().Trim(), "")
        If teleko = "~" Then teleko = ""
        If reference = "" Then reference = teleko
        Dim noPicture As String = If(String.IsNullOrWhiteSpace(remarks), "No picture recorded", "N/A / no picture (see remarks)")
        If category = QualityEvidenceCategory AndAlso IsQualityNotApplicable(title) Then
            If String.IsNullOrWhiteSpace(remarks) Then
                noPicture = "Invalid N/A - reason missing"
                title &= vbLf & "N/A reason missing"
            ElseIf reference = "" Then
                noPicture = "N/A (reason recorded)"
            End If
            If reference <> "" Then title &= vbLf & "N/A with picture reference - verify"
        End If
        If String.IsNullOrWhiteSpace(title) Then title = category
        If historical Then
            Dim side As String = saved("Condition").ToString()
            title = "Condition: " & If(String.IsNullOrWhiteSpace(side), "Not recorded", side) & vbLf &
                "Category: " & category & vbLf & title
        End If
        Dim cn As String = If(category = "TEST BOARD", saved("CN").ToString(), "")
        If cn = "0" Then cn = ""
        rows.Add(New NumberedEvidenceRow With {
            .ItemNumber = number, .Title = title, .Remarks = remarks, .CN = cn,
            .Uploaded = EvidenceReportDate(saved("BMEvidence_DateTime")), .Uploader = saved("BMEvidence_UploadedBy").ToString(),
            .Picture = reference, .FileStatus = noPicture
        })
        If teleko <> "" AndAlso Not String.Equals(reference, teleko, StringComparison.OrdinalIgnoreCase) Then
            rows.Add(New NumberedEvidenceRow With {
                .ItemNumber = number, .Title = title & vbLf & "Additional TELEKO picture", .Remarks = remarks,
                .Uploaded = EvidenceReportDate(saved("BMEvidence_DateTime")), .Uploader = saved("BMEvidence_UploadedBy").ToString(),
                .Picture = teleko
            })
        End If
    End Sub

    Private Sub WriteNumberedEvidenceSheets(workbook As ExcelFile, condition As String, bmID As String, contextLine As String, timingLine As String, rows As List(Of NumberedEvidenceRow))
        Dim part As Integer = 1
        Dim sheet As ExcelWorksheet = NewNumberedEvidenceSheet(workbook, condition, part, bmID, contextLine, timingLine)
        Dim rowIndex As Integer = 4
        Dim currentHeading As NumberedEvidenceRow = Nothing
        For i As Integer = 0 To rows.Count - 1
            Dim entry As NumberedEvidenceRow = rows(i)
            ' A heading plus its first detail must fit on the same continuation worksheet.
            Dim requiredRows As Integer = If(entry.IsHeading AndAlso i + 1 < rows.Count AndAlso Not rows(i + 1).IsHeading, 2, 1)
            If rowIndex + requiredRows > EvidenceReportRowsPerSheet Then
                sheet.NamedRanges.SetPrintArea(sheet.Cells.GetSubrange("A1", "G" & rowIndex.ToString()))
                part += 1
                sheet = NewNumberedEvidenceSheet(workbook, condition, part, bmID, contextLine, timingLine)
                rowIndex = 4
                If Not entry.IsHeading AndAlso currentHeading IsNot Nothing Then
                    WriteNumberedEvidenceRow(sheet, rowIndex, currentHeading, True)
                    rowIndex += 1
                End If
            End If
            If entry.IsHeading Then currentHeading = entry
            WriteNumberedEvidenceRow(sheet, rowIndex, entry, False)
            rowIndex += 1
        Next
        sheet.NamedRanges.SetPrintArea(sheet.Cells.GetSubrange("A1", "G" & rowIndex.ToString()))
    End Sub

    Private Function NewNumberedEvidenceSheet(workbook As ExcelFile, condition As String, part As Integer, bmID As String, contextLine As String, timingLine As String) As ExcelWorksheet
        If workbook.Worksheets.Count >= EvidenceReportSheetLimit Then Throw New InvalidOperationException(EvidenceReportLimitMessage)
        Dim name As String = condition & " Evidence" & If(part > 1, " " & part.ToString(), "")
        Dim sheet As ExcelWorksheet = workbook.Worksheets.Add(name)
        Dim widths As Integer() = {6, 32, 28, 7, 19, 14, 35}
        For col As Integer = 0 To widths.Length - 1
            sheet.Columns(col).Width = widths(col) * 256
        Next
        For row As Integer = 0 To 2
            Dim range = sheet.Cells.GetSubrange("A" & (row + 1).ToString(), "G" & (row + 1).ToString())
            range.Merged = True
            range.Style.Font.Name = "Arial"
            range.Style.Font.Size = If(row = 0, 300, 200)
            range.Style.WrapText = True
            If row = 0 Then range.Style.Font.Weight = ExcelFont.BoldWeight
            sheet.Rows(row).Height = If(row = 0, 600, 720)
        Next
        sheet.Cells("A1").Value = condition & " EVIDENCE | BM ID: " & bmID & If(part > 1, " (CONTINUED " & part.ToString() & ")", "")
        sheet.Cells("A2").Value = contextLine
        sheet.Cells("A3").Value = timingLine

        Dim headers As String() = {"NO.", "ITEM", "REMARKS", "CN", "DATE / TIME", "UPLOADED BY", "PICTURE / FILE"}
        For col As Integer = 0 To headers.Length - 1
            sheet.Cells(3, col).Value = headers(col)
        Next
        StyleNumberedEvidenceRow(sheet, 3, False)
        For col As Integer = 0 To headers.Length - 1
            sheet.Cells(3, col).Style.Font.Weight = ExcelFont.BoldWeight
        Next
        sheet.Rows(3).Height = 500
        sheet.PrintOptions.PaperType = PaperType.A4
        sheet.PrintOptions.Portrait = False
        sheet.PrintOptions.TopMargin = 0.25
        sheet.PrintOptions.BottomMargin = 0.25
        sheet.PrintOptions.LeftMargin = 0.25
        sheet.PrintOptions.RightMargin = 0.25
        sheet.PrintOptions.FitToPage = True
        sheet.PrintOptions.FitWorksheetWidthToPages = 1
        sheet.PrintOptions.FitWorksheetHeightToPages = 0
        sheet.PrintOptions.HorizontalCentered = True
        sheet.NamedRanges.SetPrintTitles(sheet.Rows(0), 4)
        Return sheet
    End Function

    Private Sub StyleNumberedEvidenceRow(sheet As ExcelWorksheet, row As Integer, heading As Boolean)
        For col As Integer = 0 To 6
            Dim style As CellStyle = sheet.Cells(row, col).Style
            style.Font.Name = "Arial"
            style.Font.Size = 200
            style.WrapText = True
            style.VerticalAlignment = VerticalAlignmentStyle.Center
            style.HorizontalAlignment = If(col = 1 OrElse col = 2, HorizontalAlignmentStyle.Left, HorizontalAlignmentStyle.Center)
            style.Borders.SetBorders(MultipleBorders.Left Or MultipleBorders.Right Or MultipleBorders.Top Or MultipleBorders.Bottom,
                                    SpreadsheetColor.FromArgb(204, 204, 204), LineStyle.Thin)
            If heading Then
                style.Font.Weight = ExcelFont.BoldWeight
                style.FillPattern.SetSolid(SpreadsheetColor.FromArgb(245, 245, 245))
            End If
        Next
    End Sub

    Private Sub WriteNumberedEvidenceRow(sheet As ExcelWorksheet, row As Integer, entry As NumberedEvidenceRow, continued As Boolean)
        StyleNumberedEvidenceRow(sheet, row, entry.IsHeading)
        sheet.Cells(row, 0).Value = entry.ItemNumber
        sheet.Cells(row, 1).Value = entry.Title & If(continued, " (CONTINUED)", "")
        If entry.IsHeading Then
            sheet.Cells.GetSubrange("B" & (row + 1).ToString(), "G" & (row + 1).ToString()).Merged = True
            sheet.Rows(row).Height = 600
            Exit Sub
        End If
        sheet.Cells(row, 2).Value = entry.Remarks
        sheet.Cells(row, 3).Value = entry.CN
        sheet.Cells(row, 4).Value = entry.Uploaded
        sheet.Cells(row, 5).Value = entry.Uploader

        ' Preserve long original attachment names and remarks instead of squeezing text.
        Dim titleLines As Integer = CInt(Math.Ceiling(entry.Title.Length / 26.0)) + entry.Title.Split(ChrW(10)).Length - 1
        Dim remarkLines As Integer = CInt(Math.Ceiling(entry.Remarks.Length / 24.0)) + entry.Remarks.Split(ChrW(10)).Length - 1
        Dim lines As Integer = Math.Max(titleLines, remarkLines)
        sheet.Rows(row).Height = Math.Max(1200, (lines + 2) * 280)
        If entry.Picture <> "" Then
            sheet.Rows(row).Height = Math.Max(sheet.Rows(row).Height, 3300)
            AddLegacyEvidencePicture(sheet, entry.Picture, "G" & (row + 1).ToString(), 2.3, 1.9, "//172.26.220.161/TEeMaintenanceSystem", "~/Assets/Images/noimage.png")
        Else
            sheet.Cells(row, 6).Value = entry.FileStatus
        End If
    End Sub

    ' Explicit legacy actions preserve the CWC/TESTBOARD and conditional appendix formats.
    Protected Sub LegacyEvidenceButtons_PreRender(sender As Object, e As EventArgs) Handles Me.PreRender
        btnLegacyEvidencePDF.Visible = btnPrintEMPDF.Visible
        btnLegacyEvidenceExcel.Visible = btnPrintEMExcel.Visible
    End Sub

    Protected Sub btnLegacyEvidencePDF_Click(sender As Object, e As EventArgs) Handles btnLegacyEvidencePDF.Click
        If btnPrintEMPDF.Visible AndAlso IsSelectedAttachmentBM(lblbmID.Text) Then LegacyEMakingPrint(lblbmID.Text, True)
    End Sub

    Protected Sub btnLegacyEvidenceExcel_Click(sender As Object, e As EventArgs) Handles btnLegacyEvidenceExcel.Click
        If btnPrintEMExcel.Visible AndAlso IsSelectedAttachmentBM(lblbmID.Text) Then LegacyEMakingPrint(lblbmID.Text, False)
    End Sub
End Class
