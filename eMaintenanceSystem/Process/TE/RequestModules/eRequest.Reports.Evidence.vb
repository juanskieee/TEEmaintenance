Imports System.Data.SqlClient
Imports System.IO
Imports System.Collections.Generic
Imports System.Globalization
Imports GemBox.Spreadsheet

Partial Public Class eRequest_TE

    ' The project uses GemBox Free mode. Never silently discard evidence at its limits.
    Private Const EvidenceReportRowsPerSheet As Integer = 150
    Private Const EvidenceReportTemplateMessage As String = "CWC template number/order does not match the evidence mapping. Check the deployed CWC.xlsx."
    Private Const EvidenceReportLimitMessage As String = "The combined CWC report exceeds the current GemBox 150-row limit. No partial report was generated."

    Private Class NumberedEvidenceRow
        Public Title As String = ""
        Public Remarks As String = ""
        Public CN As String = ""
        Public Uploaded As String = ""
        Public Uploader As String = ""
        Public Picture As String = ""
        Public FileStatus As String = ""
    End Class

    Private Class EvidenceReportGroup
        Public Status As String = ""
        Public Details As New List(Of NumberedEvidenceRow)
    End Class

    ' All existing evidence print actions now use the numbered report.
    Private Sub EMakingPrint(bmID As String, isPdf As Boolean)
        If Not IsSelectedAttachmentBM(bmID) Then Exit Sub
        Dim bmNumber As Integer = Integer.Parse(bmID)
        Dim photos As New DataTable()
        Dim files As New DataTable()
        Dim showBeforeFiles As Boolean = MayViewAttachment("BEFORE")
        Dim showAfterFiles As Boolean = MayViewAttachment("AFTER")
        Dim attachmentsReady As Boolean = AttachmentTableReady()
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim workbook As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/CWC.xlsx"))
        If workbook.Worksheets.Count <> 1 OrElse workbook.Worksheets(0).Name <> "FORMAT" Then
            ShowQualityEvidenceMessage(EvidenceReportTemplateMessage)
            Exit Sub
        End If
        Dim sheet As ExcelWorksheet = workbook.Worksheets("FORMAT")

        Using connection As New SqlConnection(connStr)
            connection.Open()
            Using command As New SqlCommand("SELECT MCNo, TesterNo, DeviceName, LOTNo, [Process], RequestContent, StartOfRepair, EndOfRepair, WaitingTime1, RepairTime1, OPRemarks, PMConfirmGLOPReqBy, RepairedByEnd FROM dbo.ViewTEData_Test WHERE bmID=@bmID", connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = bmNumber
                Using reader As SqlDataReader = command.ExecuteReader()
                    If Not reader.Read() Then Exit Sub
                    sheet.Cells("A1").Value = "T.E EVIDENCE CONFIRMATION (CWC) — BM ID: " & bmID & " (" & reader("Process").ToString() & ")"
                    Dim requestContent As String = reader("RequestContent").ToString()
                    Dim ngMode As String = tbxTestNoNG.Text.Trim()
                    If ngMode <> "" AndAlso ngMode <> requestContent.Trim() Then
                        requestContent &= If(requestContent = "", "", vbLf) & "NG mode: " & ngMode
                    End If
                    sheet.Cells("A3").Value = requestContent
                    sheet.Cells("F2").Value = reader("MCNo").ToString()
                    sheet.Cells("H2").Value = reader("TesterNo").ToString()
                    sheet.Cells("F3").Value = reader("DeviceName").ToString()
                    sheet.Cells("F5").Value = reader("LOTNo").ToString()
                    sheet.Cells("F7").Value = EvidenceReportDate(reader("StartOfRepair"), "MM-dd-yyyy")
                    sheet.Cells("G7").Value = EvidenceReportDate(reader("EndOfRepair"), "MM-dd-yyyy")
                    sheet.Cells("F8").Value = EvidenceReportDate(reader("StartOfRepair"), "hh:mm:ss tt")
                    sheet.Cells("G8").Value = EvidenceReportDate(reader("EndOfRepair"), "hh:mm:ss tt")
                    Dim waiting As Decimal
                    Dim repair As Decimal
                    Dim stopTime As String = "N/A"
                    If Decimal.TryParse(reader("WaitingTime1").ToString(), waiting) AndAlso Decimal.TryParse(reader("RepairTime1").ToString(), repair) Then
                        stopTime = (waiting + repair).ToString() & " mins."
                    End If
                    Dim inCharge As String = reader("PMConfirmGLOPReqBy").ToString()
                    Dim repairedBy As String = reader("RepairedByEnd").ToString()
                    If repairedBy <> "" AndAlso repairedBy <> inCharge Then inCharge &= If(inCharge = "", "", ", ") & repairedBy
                    sheet.Cells("H7").Value = stopTime
                    sheet.Cells("F9").Value = inCharge
                    Dim opRemarks As String = reader("OPRemarks").ToString()
                    sheet.Cells("F10").Value = opRemarks
                    sheet.Rows(9).Height = Math.Max(sheet.Rows(9).Height, ReportTextHeight(opRemarks, 45))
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

        Dim waferNumbers As New List(Of String)
        For Each saved As DataRow In photos.Rows
            Dim wafer As String = saved("WaferNo").ToString().Trim()
            If wafer <> "" AndAlso Not waferNumbers.Contains(wafer) Then waferNumbers.Add(wafer)
        Next
        Dim waferList As String = String.Join(", ", waferNumbers)
        sheet.Cells("F4").Value = waferList
        If waferList.Length > 35 Then sheet.Rows(3).Height = Math.Max(sheet.Rows(3).Height, ReportTextHeight(waferList, 35))
        ' One FORMAT sheet matches the quotation: original CWC header, BEFORE left, AFTER right.
        Try
            Dim beforeGroups = BuildEvidenceGroups(photos, files, "BEFORE", attachmentsReady AndAlso showBeforeFiles)
            Dim afterGroups = BuildEvidenceGroups(photos, files, "AFTER", attachmentsReady AndAlso showAfterFiles)
            WritePairedEvidence(sheet, beforeGroups, afterGroups)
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

    Private Function EvidenceReportDate(value As Object, Optional format As String = "MM-dd-yyyy hh:mm:ss tt") As String
        Dim result As DateTime
        If DateTime.TryParse(Convert.ToString(value), result) Then Return result.ToString(format, CultureInfo.InvariantCulture)
        Return "N/A"
    End Function

    Private Function BuildEvidenceGroups(photos As DataTable, files As DataTable, condition As String, canListFiles As Boolean) As Dictionary(Of Integer, EvidenceReportGroup)
        Dim result As New Dictionary(Of Integer, EvidenceReportGroup)
        For item As Integer = 1 To EvidenceItems.GetLength(0)
            If Not EvidenceItemVisible(item, condition) Then Continue For
            Dim heading As String = ""
            If item = 19 AndAlso Not AttachmentTableReady() Then heading = "DATABASE SETUP PENDING"
            If item = 13 AndAlso condition = "AFTER" AndAlso txtReqProc.Text = "EDS" Then heading = "N/A FOR EDS"
            Dim details As New List(Of NumberedEvidenceRow)
            If item = 19 Then
                If canListFiles Then
                    For Each attachment As DataRow In files.Rows
                        If attachment("Condition").ToString().Trim().ToUpperInvariant() <> condition Then Continue For
                        details.Add(New NumberedEvidenceRow With {
                            .Title = attachment("FileName").ToString(),
                            .Remarks = attachment("Remarks").ToString(), .Uploaded = EvidenceReportDate(attachment("UploadedAt")),
                            .Uploader = attachment("UploadedBy").ToString(), .FileStatus = "Attached file (" & attachment("FileBytes").ToString() & " bytes)"
                        })
                    Next
                ElseIf AttachmentTableReady() Then
                    heading = "Attachment listing not available for this access"
                End If
            Else
                For Each saved As DataRow In photos.Rows
                    If saved("Condition").ToString().Trim().ToUpperInvariant() <> condition Then Continue For
                    If EvidenceSlot(saved("BMEvidence_Category").ToString(), saved("BMEvidence_Title").ToString(), condition) = item Then
                        AddNumberedPhotoRows(details, saved, False)
                    End If
                Next
            End If
            If details.Count = 0 AndAlso (item <> 19 OrElse canListFiles) AndAlso EvidenceItemAvailable(item, condition) Then
                heading = "NO EVIDENCE RECORDED"
            End If
            result.Add(item, New EvidenceReportGroup With {.Status = heading, .Details = details})
        Next

        ' Omit opposite-side placeholders, but retain actual saved history under its own heading.
        Dim historical As New List(Of NumberedEvidenceRow)
        For Each saved As DataRow In photos.Rows
            If saved("Condition").ToString().Trim().ToUpperInvariant() <> condition Then Continue For
            Dim slot As Integer = EvidenceSlot(saved("BMEvidence_Category").ToString(), saved("BMEvidence_Title").ToString(), condition)
            If slot = 0 OrElse Not EvidenceItemVisible(slot, condition) Then AddNumberedPhotoRows(historical, saved, True)
        Next
        If condition = "AFTER" Then
            ' Preserve records with a missing/unknown condition, labeled with the actual saved condition.
            For Each saved As DataRow In photos.Rows
                Dim savedSide As String = saved("Condition").ToString().Trim().ToUpperInvariant()
                If savedSide <> "BEFORE" AndAlso savedSide <> "AFTER" Then AddNumberedPhotoRows(historical, saved, True)
            Next
        End If
        result.Add(21, New EvidenceReportGroup With {.Details = historical})

        If condition = "AFTER" Then
            ' Preserve the old CWC's wafer, ideas and manual TELEKO checking fields.
            Dim formDetails As New List(Of NumberedEvidenceRow)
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
                                formDetails.Add(New NumberedEvidenceRow With {.Title = "TELEKO checking", .Remarks =
                                    "DUT #: " & values(0) & vbLf & "Sample IC: " & values(1) & vbLf & "Result: " & values(2) & vbLf & "Judgement: " & values(3)})
                            ElseIf Not String.IsNullOrWhiteSpace(line) Then
                                formDetails.Add(New NumberedEvidenceRow With {.Title = "Historical TELEKO checking", .Remarks = line})
                            End If
                        Next
                    Else
                        formDetails.Add(New NumberedEvidenceRow With {.Title = If(field = "WaferNo", "Wafer No.", "Ideas / proposed countermeasures"), .Remarks = value})
                    End If
                Next
            Next
            result.Add(22, New EvidenceReportGroup With {.Details = formDetails})
        End If
        Return result
    End Function

    Private Sub AddNumberedPhotoRows(rows As List(Of NumberedEvidenceRow), saved As DataRow, historical As Boolean)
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
            .Title = title, .Remarks = remarks, .CN = cn,
            .Uploaded = EvidenceReportDate(saved("BMEvidence_DateTime")), .Uploader = saved("BMEvidence_UploadedBy").ToString(),
            .Picture = reference, .FileStatus = noPicture
        })
        If teleko <> "" AndAlso Not String.Equals(reference, teleko, StringComparison.OrdinalIgnoreCase) Then
            rows.Add(New NumberedEvidenceRow With {
                .Title = title & vbLf & "Additional TELEKO picture", .Remarks = remarks,
                .Uploaded = EvidenceReportDate(saved("BMEvidence_DateTime")), .Uploader = saved("BMEvidence_UploadedBy").ToString(),
                .Picture = teleko
            })
        End If
    End Sub

    Private Sub WritePairedEvidence(sheet As ExcelWorksheet, before As Dictionary(Of Integer, EvidenceReportGroup), after As Dictionary(Of Integer, EvidenceReportGroup))
        ' FORMAT has 13 header rows, then one template row per numbered or optional group.
        ' Both sides expand together using the larger photo/file count for that item.
        Dim requiredRows As Integer = 13
        For item As Integer = 1 To 22
            Dim left As EvidenceReportGroup = Nothing
            Dim right As EvidenceReportGroup = Nothing
            before.TryGetValue(item, left)
            after.TryGetValue(item, right)
            requiredRows += Math.Max(1, Math.Max(GroupCount(left), GroupCount(right)))
        Next
        If requiredRows > EvidenceReportRowsPerSheet Then Throw New InvalidOperationException(EvidenceReportLimitMessage)

        Dim row As Integer = 13
        For item As Integer = 1 To 22
            Dim left As EvidenceReportGroup = Nothing
            Dim right As EvidenceReportGroup = Nothing
            before.TryGetValue(item, left)
            after.TryGetValue(item, right)
            Dim leftLabel As String = Convert.ToString(sheet.Cells(row, 0).Value)
            Dim rightLabel As String = Convert.ToString(sheet.Cells(row, 4).Value)
            If item <= 19 Then
                If Not ValidEvidenceLabel(leftLabel, left, item) OrElse Not ValidEvidenceLabel(rightLabel, right, item) Then
                    Throw New InvalidOperationException(EvidenceReportTemplateMessage)
                End If
            End If
            Dim leftCount As Integer = GroupCount(left)
            Dim rightCount As Integer = GroupCount(right)
            Dim count As Integer = Math.Max(leftCount, rightCount)
            If item > 19 AndAlso count = 0 Then
                sheet.Rows.Remove(row)
                Continue For
            End If
            If item > 19 AndAlso leftCount = 0 Then left = Nothing
            If item > 19 AndAlso rightCount = 0 Then right = Nothing

            count = Math.Max(1, count)
            sheet.Rows(row).Hidden = False
            If count > 1 Then sheet.Rows.InsertCopy(row + 1, count - 1, sheet.Rows(row))
            For j As Integer = 0 To count - 1
                Dim leftEntry As NumberedEvidenceRow = If(j < leftCount, left.Details(j), Nothing)
                Dim rightEntry As NumberedEvidenceRow = If(j < rightCount, right.Details(j), Nothing)
                Dim height As Integer = Math.Max(
                    WriteEvidenceSide(sheet, row + j, 0, left, leftLabel, leftEntry, j = 0),
                    WriteEvidenceSide(sheet, row + j, 4, right, rightLabel, rightEntry, j = 0))
                sheet.Rows(row + j).Height = Math.Max(sheet.Rows(row + j).Height, height)
                If leftEntry IsNot Nothing AndAlso leftEntry.Picture <> "" Then
                    AddEvidencePicture(sheet, leftEntry.Picture, "D" & (row + j + 1).ToString(), 1.2, 0.95, "//172.26.220.161/TEeMaintenanceSystem", "~/Assets/Images/noimage.png")
                End If
                If rightEntry IsNot Nothing AndAlso rightEntry.Picture <> "" Then
                    AddEvidencePicture(sheet, rightEntry.Picture, "H" & (row + j + 1).ToString(), 1.2, 0.95, "//172.26.220.161/TEeMaintenanceSystem", "~/Assets/Images/noimage.png")
                End If
            Next
            row += count
        Next
        sheet.NamedRanges.SetPrintArea(sheet.Cells.GetSubrange("A1", "H" & row.ToString()))
    End Sub

    Private Function GroupCount(group As EvidenceReportGroup) As Integer
        Return If(group Is Nothing, 0, group.Details.Count)
    End Function

    Private Function ValidEvidenceLabel(label As String, group As EvidenceReportGroup, item As Integer) As Boolean
        If group Is Nothing Then Return String.IsNullOrWhiteSpace(label)
        Return label.StartsWith(item.ToString() & ". ", StringComparison.Ordinal)
    End Function

    Private Function WriteEvidenceSide(sheet As ExcelWorksheet, row As Integer, col As Integer, group As EvidenceReportGroup, label As String, entry As NumberedEvidenceRow, first As Boolean) As Integer
        ' The opposite-only side and unused cells in expanded rows remain completely blank.
        If group Is Nothing OrElse (Not first AndAlso entry Is Nothing) OrElse (label = "" AndAlso entry Is Nothing) Then
            sheet.Cells(row, col).Value = ""
            Return 0
        End If
        sheet.Cells(row, col).Value = label
        Dim remarks As String = If(first, group.Status, "")
        Dim uploadDetails As String = ""
        Dim fileStatus As String = ""
        If entry IsNot Nothing Then
            If entry.Title <> "" Then remarks &= If(remarks = "", "", vbLf) & entry.Title
            If entry.Remarks <> "" Then remarks &= If(remarks = "", "", vbLf) & entry.Remarks
            If entry.CN <> "" Then uploadDetails = "CN: " & entry.CN
            If entry.Uploaded <> "" Then uploadDetails &= If(uploadDetails = "", "", vbLf) & entry.Uploaded
            If entry.Uploader <> "" Then uploadDetails &= If(uploadDetails = "", "", vbLf) & entry.Uploader
            If entry.Picture = "" Then fileStatus = entry.FileStatus
        End If
        sheet.Cells(row, col + 1).Value = remarks
        sheet.Cells(row, col + 2).Value = uploadDetails
        sheet.Cells(row, col + 3).Value = fileStatus
        Return Math.Max(Math.Max(ReportTextHeight(label, 16), ReportTextHeight(remarks, 12)),
                        Math.Max(ReportTextHeight(uploadDetails, 11), ReportTextHeight(fileStatus, 15)))
    End Function

    Private Function ReportTextHeight(value As String, charsPerLine As Integer) As Integer
        Dim lines As Integer = 0
        For Each line As String In value.Replace(vbCr, "").Split(ChrW(10))
            lines += Math.Max(1, CInt(Math.Ceiling(line.Length / CDbl(charsPerLine))))
        Next
        Return Math.Min(7800, Math.Max(300, (lines + 1) * 280))
    End Function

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
