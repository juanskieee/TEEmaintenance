Imports System.Data.SqlClient
Imports System.IO
Imports System.Collections.Generic
Imports System.Globalization
Imports GemBox.Spreadsheet

Partial Public Class eRequest_TE

    ' The project uses GemBox Free mode. Never silently discard evidence at its limits.
    Private Const EvidenceReportRowsPerSheet As Integer = 150
    Private Const EvidenceReportTemplateMessage As String = "CWC template number/order does not match the evidence mapping. Check the deployed CWC.xlsx."
    Private Const EvidenceReportLimitMessage As String = "The evidence report exceeds 150 rows on one side under the current GemBox license. No partial report was generated."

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
        Dim detailsLine As String = ""
        Dim contextLine As String = ""
        Dim timingLine As String = ""
        Dim showBeforeFiles As Boolean = MayViewAttachment("BEFORE")
        Dim showAfterFiles As Boolean = MayViewAttachment("AFTER")
        Dim attachmentsReady As Boolean = AttachmentTableReady()

        Using connection As New SqlConnection(connStr)
            connection.Open()
            Using command As New SqlCommand("SELECT MCNo, TesterNo, DeviceName, LOTNo, [Process], StartOfRepair, EndOfRepair, WaitingTime1, RepairTime1, OPRemarks, PMConfirmGLOPReqBy, RepairedByEnd FROM dbo.ViewTEData_Test WHERE bmID=@bmID", connection)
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
                    Dim inCharge As String = reader("PMConfirmGLOPReqBy").ToString()
                    Dim repairedBy As String = reader("RepairedByEnd").ToString()
                    If repairedBy <> "" AndAlso repairedBy <> inCharge Then inCharge &= If(inCharge = "", "", ", ") & repairedBy
                    detailsLine = "In charge: " & inCharge & "   |   NG mode: " & tbxTestNoNG.Text & "   |   OP remarks: " & reader("OPRemarks").ToString()
                    timingLine = "Start repair: " & EvidenceReportDate(reader("StartOfRepair")) & "   |   End repair: " &
                        EvidenceReportDate(reader("EndOfRepair")) & "   |   Total stop time: " & stopTime
                End Using
            End Using
            Using command As New SqlCommand("SELECT BMEvidenceID, Condition, BMEvidence_Category, BMEvidence_Title, BMEvidence_Desc, BMEvidence_ImgFile, TelekoEvidence, TelekoCheckingData, Ideas, WaferNo, CN, BMEvidence_DateTime, BMEvidence_UploadedBy FROM dbo.TEBMEvidenceMaking WHERE bmID=@bmID ORDER BY BMEvidenceID", connection)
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
        ' CWC.xlsx defines the report layout, headers, number order, dimensions and styles.
        Dim workbook As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/CWC.xlsx"))
        Try
            For Each condition As String In {"BEFORE", "AFTER"}
                Dim rows As List(Of NumberedEvidenceRow) = BuildNumberedEvidenceRows(photos, files, condition,
                    attachmentsReady AndAlso If(condition = "BEFORE", showBeforeFiles, showAfterFiles))
                WriteEvidenceSheet(workbook.Worksheets(condition), condition, bmID, contextLine, timingLine, detailsLine, rows)
            Next
        Catch ex As InvalidOperationException When ex.Message = EvidenceReportLimitMessage OrElse ex.Message = EvidenceReportTemplateMessage
            ShowQualityEvidenceMessage(ex.Message)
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
            Dim heading As String = ""
            If item = 19 AndAlso Not AttachmentTableReady() Then heading = " - DATABASE SETUP PENDING"
            If item = 13 AndAlso condition = "AFTER" AndAlso txtReqProc.Text = "EDS" Then heading = " - N/A FOR EDS"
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
        If condition = "AFTER" Then
            ' Preserve records with a missing/unknown condition, labeled with the actual saved condition.
            For Each saved As DataRow In photos.Rows
                Dim savedSide As String = saved("Condition").ToString().Trim().ToUpperInvariant()
                If savedSide <> "BEFORE" AndAlso savedSide <> "AFTER" Then AddNumberedPhotoRows(historical, saved, "", True)
            Next
        End If
        result.Add(New NumberedEvidenceRow With {.IsHeading = True})
        result.AddRange(historical)

        If condition = "AFTER" Then
            ' Preserve the old CWC's wafer, ideas and manual TELEKO checking fields.
            result.Add(New NumberedEvidenceRow With {.IsHeading = True})
            Dim seen As New HashSet(Of String)(StringComparer.Ordinal)
            For Each saved As DataRow In photos.Rows
                For Each field As String In {"WaferNo", "Ideas", "TelekoCheckingData"}
                    Dim value As String = saved(field).ToString().Trim()
                    If value = "" OrElse Not seen.Add(field & "|" & value) Then Continue For
                    If field = "TelekoCheckingData" Then
                        For Each line As String In value.Split("|"c)
                            Dim values As String() = line.Split(","c)
                            If values.Length = 4 Then
                                If String.IsNullOrWhiteSpace(values(0) & values(1) & values(2) & values(3)) Then Continue For
                                result.Add(New NumberedEvidenceRow With {.Title = "TELEKO checking", .Remarks =
                                    "DUT #: " & values(0) & vbLf & "Sample IC: " & values(1) & vbLf & "Result: " & values(2) & vbLf & "Judgement: " & values(3)})
                            ElseIf Not String.IsNullOrWhiteSpace(line) Then
                                result.Add(New NumberedEvidenceRow With {.Title = "Historical TELEKO checking", .Remarks = line})
                            End If
                        Next
                    Else
                        result.Add(New NumberedEvidenceRow With {.Title = If(field = "WaferNo", "Wafer No.", "Ideas / proposed countermeasures"), .Remarks = value})
                    End If
                Next
            Next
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

    Private Sub WriteEvidenceSheet(sheet As ExcelWorksheet, condition As String, bmID As String, contextLine As String, timingLine As String, detailsLine As String, rows As List(Of NumberedEvidenceRow))
        ' The two CWC sheets each contain six header rows and one heading/detail pair per group.
        ' Count BEFORE inserting rows so the GemBox free license cannot silently drop evidence.
        Dim requiredRows As Integer = 6 + rows.Count
        For i As Integer = 0 To rows.Count - 1
            If rows(i).IsHeading AndAlso (i = rows.Count - 1 OrElse rows(i + 1).IsHeading) Then requiredRows += 1
        Next
        If requiredRows > EvidenceReportRowsPerSheet Then Throw New InvalidOperationException(EvidenceReportLimitMessage)

        sheet.Cells("A2").Value = condition & " CONDITION / BM ID: " & bmID
        sheet.Cells("A3").Value = contextLine
        sheet.Cells("A4").Value = timingLine
        sheet.Cells("A5").Value = detailsLine
        sheet.Rows(4).Height = Math.Max(sheet.Rows(4).Height, CInt(Math.Ceiling(detailsLine.Length / 125.0)) * 270 + 120)

        Dim row As Integer = 6
        Dim iRow As Integer = 0
        While iRow < rows.Count
            Dim heading As NumberedEvidenceRow = rows(iRow)
            Dim firstDetail As Integer = iRow + 1
            iRow = firstDetail
            While iRow < rows.Count AndAlso Not rows(iRow).IsHeading
                iRow += 1
            End While
            Dim count As Integer = iRow - firstDetail
            Dim templateNumber As String = Convert.ToString(sheet.Cells(row, 0).Value)
            Dim templateHeading As String = Convert.ToString(sheet.Cells(row, 1).Value)
            If templateNumber <> heading.ItemNumber OrElse String.IsNullOrWhiteSpace(templateHeading) Then
                Throw New InvalidOperationException(EvidenceReportTemplateMessage)
            End If
            ' Remove optional historical/form groups when empty. Numbered groups always remain.
            If count = 0 AndAlso heading.ItemNumber = "" Then
                sheet.Rows.Remove(row, 2)
                Continue While
            End If

            sheet.Cells(row, 1).Value = templateHeading & heading.Title
            If count = 0 Then
                sheet.Rows.Remove(row + 1)
                row += 1
            Else
                ' Copy the actual Excel detail row, including borders, font, wrapping and height.
                If count > 1 Then sheet.Rows.InsertCopy(row + 2, count - 1, sheet.Rows(row + 1))
                For j As Integer = 0 To count - 1
                    WriteNumberedEvidenceRow(sheet, row + 1 + j, rows(firstDetail + j))
                Next
                row += 1 + count
            End If
        End While
        sheet.NamedRanges.SetPrintArea(sheet.Cells.GetSubrange("A1", "G" & row.ToString()))
    End Sub

    Private Sub WriteNumberedEvidenceRow(sheet As ExcelWorksheet, row As Integer, entry As NumberedEvidenceRow)
        sheet.Cells(row, 0).Value = entry.ItemNumber
        sheet.Cells(row, 1).Value = entry.Title
        sheet.Cells(row, 2).Value = entry.Remarks
        sheet.Cells(row, 3).Value = entry.CN
        sheet.Cells(row, 4).Value = entry.Uploaded
        sheet.Cells(row, 5).Value = entry.Uploader
        ' The template provides the normal picture height. Grow only when actual text needs it.
        Dim titleLines As Integer = CInt(Math.Ceiling(entry.Title.Length / 26.0)) + entry.Title.Split(ChrW(10)).Length - 1
        Dim remarkLines As Integer = CInt(Math.Ceiling(entry.Remarks.Length / 24.0)) + entry.Remarks.Split(ChrW(10)).Length - 1
        Dim textHeight As Integer = Math.Min(7800, Math.Max(500, (Math.Max(titleLines, remarkLines) + 2) * 280))
        If entry.Picture <> "" Then
            sheet.Rows(row).Height = Math.Max(sheet.Rows(row).Height, textHeight)
            AddEvidencePicture(sheet, entry.Picture, "G" & (row + 1).ToString(), 2.3, 1.6, "//172.26.220.161/TEeMaintenanceSystem", "~/Assets/Images/noimage.png")
        Else
            sheet.Rows(row).Height = textHeight
            sheet.Cells(row, 6).Value = entry.FileStatus
        End If
    End Sub

    'Only resolve references in the existing TE evidence upload folder.
    Private Sub AddEvidencePicture(sheet As ExcelWorksheet, reference As String, anchor As String, width As Double, height As Double, storageRoot As String, placeholder As String, Optional showPlaceholderForEmpty As Boolean = False)
        If String.IsNullOrWhiteSpace(reference) Then
            If showPlaceholderForEmpty Then sheet.Pictures.Add(Server.MapPath(placeholder), anchor, width, height, LengthUnit.Inch)
            Exit Sub
        End If
        Try
            Const uploadPrefix As String = "/Upload/Evidence/TE/"
            Dim relative As String = reference.Trim().Replace("\", "/")
            If relative.StartsWith("~/", StringComparison.Ordinal) Then relative = relative.Substring(1)
            If Not relative.StartsWith(uploadPrefix, StringComparison.OrdinalIgnoreCase) Then Throw New IOException("Unexpected evidence reference format.")
            Dim filename As String = relative.Substring(uploadPrefix.Length)
            If String.IsNullOrWhiteSpace(filename) OrElse filename.Contains("/") OrElse filename.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 OrElse filename = "." OrElse filename = ".." Then Throw New IOException("Invalid evidence filename.")
            Dim fullPath As String = storageRoot & uploadPrefix & filename
            If Not File.Exists(fullPath) Then
                'A test IIS site may serve an existing image from its own upload directory.
                Dim localPath As String = Server.MapPath("~" & uploadPrefix & filename)
                If Not File.Exists(localPath) Then Throw New FileNotFoundException("Evidence source unavailable.")
                fullPath = localPath
            End If
            Dim pictureWidth As Double
            Dim pictureHeight As Double
            Using picture As System.Drawing.Image = System.Drawing.Image.FromFile(fullPath)
                Dim scale As Double = Math.Min(width / picture.Width, height / picture.Height)
                pictureWidth = picture.Width * scale
                pictureHeight = picture.Height * scale
            End Using
            sheet.Pictures.Add(fullPath, anchor, pictureWidth, pictureHeight, LengthUnit.Inch)
        Catch ex As Exception
            System.Diagnostics.Trace.TraceWarning("TE evidence export: image unavailable at {0}!{1} ({2}).", sheet.Name, anchor, ex.GetType().Name)
            sheet.Pictures.Add(Server.MapPath(placeholder), anchor, width, height, LengthUnit.Inch)
        End Try
    End Sub

    Protected Sub btnEMPrintPDF_Click(sender As Object, e As EventArgs) Handles btnEMPrintPDF.Click
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub

    Protected Sub btnPrintEMPDF_Click(sender As Object, e As EventArgs) Handles btnPrintEMPDF.Click
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub

    Protected Sub btnEMPrintExcell_Click(sender As Object, e As EventArgs) Handles btnEMPrintExcell.Click
        Me.EMakingPrint(Me.lblbmID.Text, False)
    End Sub

    Protected Sub btnPrintEMExcel_Click(sender As Object, e As EventArgs) Handles btnPrintEMExcel.Click
        Me.EMakingPrint(Me.lblbmID.Text, False)
    End Sub
End Class
