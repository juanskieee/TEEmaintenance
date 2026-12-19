Imports System.Data.SqlClient
Imports System.IO
Imports System.Collections.Generic
Imports System.Globalization
Imports GemBox.Spreadsheet

Partial Public Class eRequest_TE

    ' The project uses GemBox Free mode. Never silently discard evidence at its limits.
    Private Const EvidenceReportRowsPerSheet As Integer = 150
    Private Const EvidenceReportItemCount As Integer = 19
    Private Const EvidenceReportTemplateMessage As String = "CWC template number/order does not match the evidence mapping. Check the deployed CWC.xlsx."
    Private Const EvidenceReportLimitMessage As String = "The combined CWC report exceeds the current GemBox 150-row limit. No partial report was generated."
    Private Const QualityIdealReportLimitMessage As String = "The Quality Ideal Condition report exceeds the current GemBox 150-row limit. No partial report was generated."
    Private Const EvidenceReportBeforeNotApplicable As String = "Not Applicable to Before"
    Private Const EvidenceReportAfterNotApplicable As String = "Not Applicable to After"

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
        If workbook.Worksheets.Count <> 2 OrElse workbook.Worksheets(0).Name <> "FORMAT" OrElse workbook.Worksheets(1).Name <> "Quality Ideal Condition" Then
            ShowQualityEvidenceMessage(EvidenceReportTemplateMessage)
            Exit Sub
        End If
        Dim sheet As ExcelWorksheet = workbook.Worksheets("FORMAT")
        Dim testerType As String = ""

        Using connection As New SqlConnection(connStr)
            connection.Open()
            Using command As New SqlCommand("SELECT MCNo, MCType, TesterNo, DeviceName, LOTNo, [Process], RequestContent, StartOfRepair, EndOfRepair, WaitingTime1, RepairTime1, OPRemarks, PMConfirmGLOPReqBy, RepairedByEnd FROM dbo.ViewTEData_Test WHERE bmID=@bmID", connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = bmNumber
                Using reader As SqlDataReader = command.ExecuteReader()
                    If Not reader.Read() Then Exit Sub
                    testerType = reader("MCType").ToString().Trim().ToUpperInvariant()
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
            Using command As New SqlCommand("SELECT BMEvidenceID, Condition, BMEvidence_Category, BMEvidence_Title, BMEvidence_Desc, BMEvidence_ImgFile, TelekoEvidence, WaferNo, CN, QualityDefect, BMEvidence_DateTime, BMEvidence_UploadedBy FROM dbo.TEBMEvidenceMaking WHERE bmID=@bmID ORDER BY BMEvidenceID", connection)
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
        ' Keep the numbered FORMAT report unchanged; slide 19 uses its own printable worksheet.
        Try
            Dim beforeGroups = BuildEvidenceGroups(photos, files, "BEFORE", attachmentsReady AndAlso showBeforeFiles)
            Dim afterGroups = BuildEvidenceGroups(photos, files, "AFTER", attachmentsReady AndAlso showAfterFiles)
            WritePairedEvidence(sheet, beforeGroups, afterGroups)
            WriteQualityIdealCondition(workbook.Worksheets("Quality Ideal Condition"), photos, bmID, testerType)
        Catch ex As InvalidOperationException When ex.Message = EvidenceReportLimitMessage OrElse ex.Message = EvidenceReportTemplateMessage OrElse ex.Message = QualityIdealReportLimitMessage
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

    ' Slide 19: fixed defect modes, matched by explicit saved defect metadata or evidence type.
    Private Shared ReadOnly QualityIdealModes As String() = {
        "TELEKO MIXING", "UNTESTED PRODUCT", "BURNCHIP (HAKAI)", "WRONG USE OF TESTING PROGRAM"
    }
    Private Shared ReadOnly QualityIdealFiles As String() = {
        "teleko-mixing.png", "", "burnchip.png", "testing-program.png"
    }

    Private Function QualityIdealMode(value As String) As Integer
        Select Case value.Trim().ToUpperInvariant().Replace(" ", "")
            Case "TELEKOMIXING", "TELECOMIXING" : Return 0
            Case "UNTESTEDPRODUCT" : Return 1
            Case "BURNCHIP(HAKAI)" : Return 2
            Case "WRONGUSEOFTESTINGPROGRAM" : Return 3
        End Select
        Return -1
    End Function

    Private Sub WriteQualityIdealCondition(sheet As ExcelWorksheet, photos As DataTable, bmID As String, testerType As String)
        Dim before(3) As List(Of NumberedEvidenceRow)
        Dim after(3) As List(Of NumberedEvidenceRow)
        For i As Integer = 0 To QualityIdealModes.Length - 1
            before(i) = New List(Of NumberedEvidenceRow)
            after(i) = New List(Of NumberedEvidenceRow)
        Next
        Dim unmatched As Integer = 0
        For Each saved As DataRow In photos.Rows
            Dim category As String = saved("BMEvidence_Category").ToString().Trim().ToUpperInvariant()
            Dim side As String = saved("Condition").ToString().Trim().ToUpperInvariant()
            ' Archived ideal photos are not approved tester-specific reference images.
            If category = "IDEAL QUALITY CONDITION" Then Continue For
            If category = "BEFORE QUALITY CONDITION" Then side = "BEFORE"
            If category = "AFTER QUALITY CONDITION" Then side = "AFTER"
            Dim mode As Integer = QualityIdealMode(saved("QualityDefect").ToString())
            If mode < 0 Then mode = QualityIdealMode(saved("BMEvidence_Title").ToString())
            Dim supportingOnly As Boolean = mode < 0
            ' Reuse clearly related numbered evidence as supporting evidence, not as a defect verdict.
            If mode < 0 AndAlso category = "TELEKO EVIDENCE" Then mode = 0
            If mode < 0 AndAlso category = "PROGRAM LOADED" Then mode = 3
            If mode < 0 OrElse (side <> "BEFORE" AndAlso side <> "AFTER") Then
                If category = "BEFORE QUALITY CONDITION" OrElse category = "AFTER QUALITY CONDITION" Then unmatched += 1
                Continue For
            End If
            Dim entries As List(Of NumberedEvidenceRow) = If(side = "BEFORE", before(mode), after(mode))
            Dim firstEntry As Integer = entries.Count
            AddNumberedPhotoRows(entries, saved, False)
            If supportingOnly Then
                For i As Integer = firstEntry To entries.Count - 1
                    entries(i).Title = "Supporting evidence: " & entries(i).Title
                Next
            End If
        Next

        Dim requiredRows As Integer = 3 + If(unmatched > 0, 1, 0)
        For mode As Integer = 0 To QualityIdealModes.Length - 1
            requiredRows += 2 * Math.Max(1, Math.Max(before(mode).Count, after(mode).Count))
        Next
        If requiredRows > EvidenceReportRowsPerSheet Then Throw New InvalidOperationException(QualityIdealReportLimitMessage)

        If Convert.ToString(sheet.Cells("A3").Value) <> "DEFECT MODE" OrElse
           Convert.ToString(sheet.Cells("D3").Value) <> "IDEAL CONDITION" Then Throw New InvalidOperationException(EvidenceReportTemplateMessage)
        sheet.Cells("A2").Value = "BM ID: " & bmID & " / Tester type: " & If(testerType = "", "Not recorded", testerType)

        Dim row As Integer = 3
        For mode As Integer = 0 To QualityIdealModes.Length - 1
            If Convert.ToString(sheet.Cells(row, 0).Value) <> QualityIdealModes(mode) Then Throw New InvalidOperationException(EvidenceReportTemplateMessage)
            Dim note As String = Convert.ToString(sheet.Cells(row + 1, 3).Value)
            Dim count As Integer = Math.Max(1, Math.Max(before(mode).Count, after(mode).Count))
            ' Copy the blank template pair before inserting any pictures so nothing is duplicated.
            For j As Integer = 1 To count - 1
                sheet.Rows.InsertCopy(row + j * 2, 1, sheet.Rows(row))
                sheet.Rows.InsertCopy(row + j * 2 + 1, 1, sheet.Rows(row + 1))
            Next
            For j As Integer = 0 To count - 1
                If j > 0 Then row += 2
                sheet.Cells(row, 0).Value = QualityIdealModes(mode)
                sheet.Cells(row, 3).Value = ""
                sheet.Cells(row + 1, 3).Value = ""
                If mode = 1 AndAlso ((j < before(mode).Count AndAlso before(mode)(j).Picture <> "") OrElse
                                     (j < after(mode).Count AndAlso after(mode)(j).Picture <> "")) Then
                    sheet.Rows(row).Height = Math.Max(sheet.Rows(row).Height, 2120)
                End If
                WriteQualityIdealEvidence(sheet, row, 1, If(j < before(mode).Count, before(mode)(j), Nothing), mode = 1, j = 0)
                WriteQualityIdealEvidence(sheet, row, 2, If(j < after(mode).Count, after(mode)(j), Nothing), mode = 1, j = 0)
                If j = 0 Then
                    If mode = 1 Then
                        sheet.Cells(row, 3).Value = "NO NEED"
                    Else
                        Dim path As String = QualityIdealReference(testerType, QualityIdealFiles(mode))
                        Dim referenceStatus As String = ""
                        If path = "" Then
                            path = Server.MapPath("~/Assets/Images/noimage.png")
                            referenceStatus = "Reference image not configured." & vbLf
                        End If
                        Try
                            AddFittedEvidencePicture(sheet, sheet.Cells(row, 3), path)
                        Catch ex As Exception
                            AddFittedEvidencePicture(sheet, sheet.Cells(row, 3), Server.MapPath("~/Assets/Images/noimage.png"))
                            referenceStatus = "Reference image unavailable." & vbLf
                        End Try
                        sheet.Cells(row + 1, 3).Value = referenceStatus & note
                        sheet.Rows(row + 1).Height = Math.Max(sheet.Rows(row + 1).Height, ReportTextHeight(referenceStatus & note, 28))
                    End If
                End If
            Next
            row += 2
        Next
        If unmatched > 0 Then
            sheet.Cells(row, 0).Value = "Unmapped saved Quality Condition records: " & unmatched.ToString()
            sheet.Cells(row, 0).Style.WrapText = True
            sheet.Rows(row).Height = ReportTextHeight(Convert.ToString(sheet.Cells(row, 0).Value), 22)
            row += 1
        End If
        sheet.NamedRanges.SetPrintArea(sheet.Cells.GetSubrange("A1", "D" & row.ToString()))
    End Sub

    Private Sub WriteQualityIdealEvidence(sheet As ExcelWorksheet, row As Integer, column As Integer, entry As NumberedEvidenceRow, noNeed As Boolean, first As Boolean)
        sheet.Cells(row, column).Value = ""
        sheet.Cells(row + 1, column).Value = ""
        If entry Is Nothing Then
            If first Then sheet.Cells(row, column).Value = If(noNeed, "NO NEED", "NO EVIDENCE RECORDED")
            Return
        End If
        Dim caption As String = entry.Title & vbLf & entry.Remarks & vbLf & entry.Uploaded & " / " & entry.Uploader
        If entry.CN <> "" Then caption &= vbLf & "CN: " & entry.CN
        sheet.Cells(row + 1, column).Value = caption
        sheet.Rows(row + 1).Height = Math.Max(sheet.Rows(row + 1).Height, ReportTextHeight(caption, 28))
        If entry.Picture = "" Then
            sheet.Cells(row, column).Value = entry.FileStatus
        Else
            AddEvidencePicture(sheet, entry.Picture, row, column)
        End If
    End Sub

    Private Function QualityIdealReference(testerType As String, filename As String) As String
        ' Only approved fixed images under the known tester-type directories may be used.
        Select Case testerType
            Case "ICT1800", "ICT8000", "ICT2000", "RSX5000"
                Dim path As String = Server.MapPath("~/Templates/QualityIdealCondition/" & testerType & "/" & filename)
                If File.Exists(path) Then Return path
        End Select
        Return ""
    End Function

    Private Function EvidenceReportDate(value As Object, Optional format As String = "MM-dd-yyyy hh:mm:ss tt") As String
        Dim result As DateTime
        If DateTime.TryParse(Convert.ToString(value), result) Then Return result.ToString(format, CultureInfo.InvariantCulture)
        Return "N/A"
    End Function

    Private Function BuildEvidenceGroups(photos As DataTable, files As DataTable, condition As String, canListFiles As Boolean) As Dictionary(Of Integer, EvidenceReportGroup)
        Dim result As New Dictionary(Of Integer, EvidenceReportGroup)
        For item As Integer = 1 To EvidenceReportItemCount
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
                    Dim slot As Integer = EvidenceSlot(saved("BMEvidence_Category").ToString(), saved("BMEvidence_Title").ToString(), condition)
                    ' Additional Quality Check stays on its original side under item 18 in the report.
                    If slot = item OrElse (item = 18 AndAlso slot = 20) Then
                        AddNumberedPhotoRows(details, saved, slot = 20)
                    End If
                Next
            End If
            If details.Count = 0 AndAlso (item <> 19 OrElse canListFiles) AndAlso EvidenceItemAvailable(item, condition) Then
                heading = "NO EVIDENCE RECORDED"
            End If
            result.Add(item, New EvidenceReportGroup With {.Status = heading, .Details = details})
        Next

        ' Unmapped/out-of-side legacy rows and old form fields remain stored, but are not exported.
        Return result
    End Function

    Private Sub AddNumberedPhotoRows(rows As List(Of NumberedEvidenceRow), saved As DataRow, additionalQualityCheck As Boolean)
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
        If additionalQualityCheck Then title = "Quality Check: " & title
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
        ' FORMAT has 13 header rows, then one template row per numbered item.
        ' Both sides expand together using the larger photo/file count for that item.
        Dim requiredRows As Integer = 13
        For item As Integer = 1 To EvidenceReportItemCount
            Dim left As EvidenceReportGroup = Nothing
            Dim right As EvidenceReportGroup = Nothing
            before.TryGetValue(item, left)
            after.TryGetValue(item, right)
            requiredRows += Math.Max(1, Math.Max(GroupCount(left), GroupCount(right)))
        Next
        If requiredRows > EvidenceReportRowsPerSheet Then Throw New InvalidOperationException(EvidenceReportLimitMessage)

        Dim row As Integer = 13
        For item As Integer = 1 To EvidenceReportItemCount
            Dim left As EvidenceReportGroup = Nothing
            Dim right As EvidenceReportGroup = Nothing
            before.TryGetValue(item, left)
            after.TryGetValue(item, right)
            Dim leftLabel As String = Convert.ToString(sheet.Cells(row, 0).Value)
            Dim rightLabel As String = Convert.ToString(sheet.Cells(row, 4).Value)
            If Not ValidEvidenceLabel(leftLabel, left, item, "BEFORE") OrElse Not ValidEvidenceLabel(rightLabel, right, item, "AFTER") Then
                Throw New InvalidOperationException(EvidenceReportTemplateMessage)
            End If
            Dim leftCount As Integer = GroupCount(left)
            Dim rightCount As Integer = GroupCount(right)
            Dim count As Integer = Math.Max(1, Math.Max(leftCount, rightCount))
            If count > 1 Then sheet.Rows.InsertCopy(row + 1, count - 1, sheet.Rows(row))
            For j As Integer = 0 To count - 1
                Dim leftEntry As NumberedEvidenceRow = If(j < leftCount, left.Details(j), Nothing)
                Dim rightEntry As NumberedEvidenceRow = If(j < rightCount, right.Details(j), Nothing)
                Dim height As Integer = Math.Max(
                    WriteEvidenceSide(sheet, row + j, 0, left, leftLabel, leftEntry, j = 0),
                    WriteEvidenceSide(sheet, row + j, 4, right, rightLabel, rightEntry, j = 0))
                sheet.Rows(row + j).Height = Math.Max(sheet.Rows(row + j).Height, height)
                If leftEntry IsNot Nothing AndAlso leftEntry.Picture <> "" Then
                    AddEvidencePicture(sheet, leftEntry.Picture, row + j, 3)
                End If
                If rightEntry IsNot Nothing AndAlso rightEntry.Picture <> "" Then
                    AddEvidencePicture(sheet, rightEntry.Picture, row + j, 7)
                End If
            Next
            row += count
        Next
        sheet.NamedRanges.SetPrintArea(sheet.Cells.GetSubrange("A1", "H" & row.ToString()))
    End Sub

    Private Function GroupCount(group As EvidenceReportGroup) As Integer
        Return If(group Is Nothing, 0, group.Details.Count)
    End Function

    Private Function ValidEvidenceLabel(label As String, group As EvidenceReportGroup, item As Integer, condition As String) As Boolean
        If group Is Nothing Then
            If String.IsNullOrWhiteSpace(label) Then Return True
            If condition = "BEFORE" AndAlso item >= 13 AndAlso item <= 17 Then
                Return String.Equals(label, EvidenceReportBeforeNotApplicable, StringComparison.OrdinalIgnoreCase)
            End If
            If condition = "AFTER" AndAlso item = 2 Then
                Return String.Equals(label, EvidenceReportAfterNotApplicable, StringComparison.OrdinalIgnoreCase)
            End If
            Return False
        End If
        Return label.StartsWith(item.ToString() & ". ", StringComparison.Ordinal)
    End Function

    Private Function WriteEvidenceSide(sheet As ExcelWorksheet, row As Integer, col As Integer, group As EvidenceReportGroup, label As String, entry As NumberedEvidenceRow, first As Boolean) As Integer
        If group Is Nothing Then
            If String.IsNullOrWhiteSpace(label) Then sheet.Cells(row, col).Value = ""
            Return 0
        End If
        ' The opposite-only side and unused cells in expanded rows remain completely blank.
        If (Not first AndAlso entry Is Nothing) OrElse (label = "" AndAlso entry Is Nothing) Then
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
    Private Sub AddEvidencePicture(sheet As ExcelWorksheet, reference As String, row As Integer, column As Integer)
        If String.IsNullOrWhiteSpace(reference) Then Exit Sub
        Dim cell As ExcelCell = sheet.Cells(row, column)
        Try
            Const uploadPrefix As String = "/Upload/Evidence/TE/"
            Const storageRoot As String = "//172.26.220.161/TEeMaintenanceSystem"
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
            AddFittedEvidencePicture(sheet, cell, fullPath)
        Catch ex As Exception
            System.Diagnostics.Trace.TraceWarning("TE evidence export: image unavailable at {0}, row {1}, column {2} ({3}).", sheet.Name, row + 1, column + 1, ex.GetType().Name)
            AddFittedEvidencePicture(sheet, cell, Server.MapPath("~/Assets/Images/noimage.png"))
        End Try
    End Sub

    Private Sub AddFittedEvidencePicture(sheet As ExcelWorksheet, cell As ExcelCell, filePath As String)
        ' Fit the original aspect ratio inside the final cell, leaving the borders visible.
        Const padding As Double = 1 ' Keep a thin inset so the cell borders remain visible.
        Dim cellWidth As Double = cell.Column.GetWidth(LengthUnit.Point)
        Dim cellHeight As Double = cell.Row.GetHeight(LengthUnit.Point)
        If cellWidth <= padding * 2 OrElse cellHeight <= padding * 2 Then Throw New InvalidOperationException(EvidenceReportTemplateMessage)
        Dim pictureWidth As Double
        Dim pictureHeight As Double
        Using picture As System.Drawing.Image = System.Drawing.Image.FromFile(filePath)
            Dim scale As Double = Math.Min((cellWidth - padding * 2) / picture.Width, (cellHeight - padding * 2) / picture.Height)
            pictureWidth = picture.Width * scale
            pictureHeight = picture.Height * scale
        End Using
        Dim position As New AnchorCell(cell.Column, cell.Row, (cellWidth - pictureWidth) / 2, (cellHeight - pictureHeight) / 2, LengthUnit.Point)
        sheet.Pictures.Add(filePath, position, pictureWidth, pictureHeight, LengthUnit.Point)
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
