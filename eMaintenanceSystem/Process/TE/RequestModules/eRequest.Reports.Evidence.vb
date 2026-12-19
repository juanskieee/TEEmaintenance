
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Protected Sub btnEMPrintPDF_Click(sender As Object, e As EventArgs) Handles btnEMPrintPDF.Click
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub

    'The legacy CWC template has a fixed number of category image slots.
    'Keep those pages intact and append a separate sheet only when Quality Check evidence exists.
    Private Sub AppendQualityEvidenceReport(workbook As ExcelFile, connection As SqlConnection, bmId As String)
        Using command As New SqlCommand("SELECT BMEvidence_Title, Condition, BMEvidence_Desc, BMEvidence_ImgFile FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidence_Category=@category ORDER BY CASE WHEN Condition='BEFORE' THEN 0 ELSE 1 END, BMEvidenceID", connection)
            command.Parameters.AddWithValue("@bmID", bmId)
            command.Parameters.AddWithValue("@category", QualityEvidenceCategory)
            Using reader As SqlDataReader = command.ExecuteReader()
                If Not reader.HasRows Then Exit Sub
                Dim sheet As ExcelWorksheet = workbook.Worksheets.Add("Quality Check Evidence")
                sheet.Columns(0).Width = 12 * 256
                sheet.Columns(1).Width = 29 * 256
                sheet.Columns(2).Width = 33 * 256
                sheet.Columns(3).Width = 37 * 256
                sheet.Cells("A1").Value = "QUALITY CHECK EVIDENCE"
                sheet.Cells("A2").Value = "BM ID: " & bmId
                sheet.Cells("A3").Value = "CONDITION"
                sheet.Cells("B3").Value = "CHECK ITEM"
                sheet.Cells("C3").Value = "REMARKS"
                sheet.Cells("D3").Value = "PICTURE"
                For column As Integer = 0 To 3
                    sheet.Cells(2, column).Style.Font.Weight = ExcelFont.BoldWeight
                Next

                Dim row As Integer = 3
                While reader.Read()
                    Dim title As String = reader("BMEvidence_Title").ToString()
                    Dim path As String = reader("BMEvidence_ImgFile").ToString()
                    sheet.Cells(row, 0).Value = reader("Condition").ToString()
                    sheet.Cells(row, 1).Value = title
                    sheet.Cells(row, 2).Value = reader("BMEvidence_Desc").ToString()
                    sheet.Cells(row, 1).Style.WrapText = True
                    sheet.Cells(row, 2).Style.WrapText = True
                    sheet.Rows(row).Height = 3300
                    If IsQualityNotApplicable(title) Then
                        If String.IsNullOrWhiteSpace(reader("BMEvidence_Desc").ToString()) OrElse QualityPictureExists(path) Then
                            sheet.Cells(row, 3).Value = "Invalid N/A evidence"
                        Else
                            sheet.Cells(row, 3).Value = "N/A (reason recorded)"
                        End If
                    ElseIf String.IsNullOrWhiteSpace(path) AndAlso
                        (title = "External equipment settings" OrElse title = "Last test number" OrElse title = "No IC check") AndAlso
                        Not String.IsNullOrWhiteSpace(reader("BMEvidence_Desc").ToString()) Then
                        sheet.Cells(row, 3).Value = "N/A / no picture (reason recorded)"
                    ElseIf QualityPictureExists(path) Then
                        Dim fullPath As String = "//172.26.220.161/TEeMaintenanceSystem" & path.Substring(1)
                        Try
                            Dim width As Double
                            Dim height As Double
                            Using picture As System.Drawing.Image = System.Drawing.Image.FromFile(fullPath)
                                Dim scale As Double = Math.Min(235.0 / picture.Width, 205.0 / picture.Height)
                                width = picture.Width * scale
                                height = picture.Height * scale
                            End Using
                            sheet.Pictures.Add(fullPath, "D" & (row + 1).ToString(), width, height, LengthUnit.Pixel)
                        Catch
                            sheet.Cells(row, 3).Value = "Picture could not be loaded"
                        End Try
                    Else
                        sheet.Cells(row, 3).Value = "Picture unavailable"
                    End If
                    row += 1
                End While
                sheet.PrintOptions.PaperType = PaperType.A4
                sheet.PrintOptions.Portrait = False
                sheet.PrintOptions.FitToPage = True
                sheet.PrintOptions.FitWorksheetWidthToPages = 1
                sheet.PrintOptions.FitWorksheetHeightToPages = 0
                sheet.PrintOptions.HorizontalCentered = True
            End Using
        End Using
    End Sub

    'Only resolve references in the existing TE evidence upload folder.
    'Unassigned slots stay blank; existing TEST BOARD records retain the legacy placeholder.
    Private Sub AddLegacyEvidencePicture(sheet As ExcelWorksheet, reference As String, anchor As String, width As Double, height As Double, storageRoot As String, placeholder As String, Optional showPlaceholderForEmpty As Boolean = False)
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

    'Legacy Quality Condition pictures are not TEST BOARD connectors. Export populated records
    'on their own visible sheet rather than the unrelated hidden Sheet1 or the CN5-CN8 grid.
    Private Sub AppendLegacyQualityConditionReport(workbook As ExcelFile, connection As SqlConnection, bmId As String, storageRoot As String, placeholder As String)
        Const sql As String = "SELECT BMEvidence_Category, BMEvidence_Desc, BMEvidence_ImgFile FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidence_Category IN ('BEFORE QUALITY CONDITION','AFTER QUALITY CONDITION','IDEAL QUALITY CONDITION') ORDER BY CASE BMEvidence_Category WHEN 'BEFORE QUALITY CONDITION' THEN 0 WHEN 'AFTER QUALITY CONDITION' THEN 1 ELSE 2 END, BMEvidenceID"
        Using command As New SqlCommand(sql, connection)
            command.Parameters.AddWithValue("@bmID", bmId)
            Using reader As SqlDataReader = command.ExecuteReader()
                Dim sheet As ExcelWorksheet = Nothing
                Dim row As Integer = 3
                While reader.Read()
                    Dim reference As String = reader("BMEvidence_ImgFile").ToString()
                    Dim remarks As String = reader("BMEvidence_Desc").ToString()
                    If String.IsNullOrWhiteSpace(reference) AndAlso String.IsNullOrWhiteSpace(remarks) Then Continue While
                    If sheet Is Nothing Then
                        sheet = workbook.Worksheets.Add("Quality Conditions")
                        sheet.Columns(0).Width = 30 * 256
                        sheet.Columns(1).Width = 36 * 256
                        sheet.Columns(2).Width = 42 * 256
                        sheet.Cells("A1").Value = "QUALITY CONDITIONS"
                        sheet.Cells("A2").Value = "BM ID: " & bmId
                        sheet.Cells("A3").Value = "CONDITION"
                        sheet.Cells("B3").Value = "REMARKS"
                        sheet.Cells("C3").Value = "PICTURE"
                        For column As Integer = 0 To 2
                            sheet.Cells(2, column).Style.Font.Weight = ExcelFont.BoldWeight
                        Next
                        sheet.PrintOptions.PaperType = PaperType.A4
                        sheet.PrintOptions.Portrait = False
                        sheet.PrintOptions.FitToPage = True
                        sheet.PrintOptions.FitWorksheetWidthToPages = 1
                        sheet.PrintOptions.FitWorksheetHeightToPages = 0
                        sheet.PrintOptions.HorizontalCentered = True
                    End If
                    sheet.Cells(row, 0).Value = reader("BMEvidence_Category").ToString()
                    sheet.Cells(row, 1).Value = remarks
                    sheet.Cells(row, 0).Style.WrapText = True
                    sheet.Cells(row, 1).Style.WrapText = True
                    sheet.Rows(row).Height = 3300
                    If String.IsNullOrWhiteSpace(reference) Then
                        sheet.Cells(row, 2).Value = "No image reference"
                    Else
                        AddLegacyEvidencePicture(sheet, reference, "C" & (row + 1).ToString(), 2.8, 2.1, storageRoot, placeholder)
                    End If
                    row += 1
                End While
            End Using
        End Using
    End Sub

    'CN1-CN8 are picture positions. Reserve explicit assignments before filling empty slots.
    'CN9 remains the whole-board picture; overflow beyond available slots is retained separately.
    Private Sub AppendTestBoardEvidence(workbook As ExcelFile, mainSheet As ExcelWorksheet, boardSheet As ExcelWorksheet, connection As SqlConnection, bmId As String, storageRoot As String, placeholder As String)
        Dim beforeAnchors As String() = {"B45", "D45", "B49", "D49", "A3", "C3", "A7", "C7", "F45"}
        Dim afterAnchors As String() = {"J45", "L45", "J49", "L49", "G3", "I3", "G7", "I7", "N45"}
        Dim usedSlots As New System.Collections.Generic.HashSet(Of String)(StringComparer.Ordinal)
        Dim appendix As ExcelWorksheet = Nothing
        Dim row As Integer = 3
        'Process the first record for every explicit slot before any repeated uploads.
        'Prefer populated references over empty legacy records, then use evidence ID order.
        Const sql As String = "WITH BoardRows AS (" &
            "SELECT BMEvidenceID, Condition, CN, BMEvidence_Title, BMEvidence_Desc, BMEvidence_ImgFile, " &
            "CASE WHEN LTRIM(RTRIM(ISNULL(BMEvidence_ImgFile,''))) IN ('','~') THEN 1 ELSE 0 END AS EmptyReference, " &
            "ROW_NUMBER() OVER (PARTITION BY UPPER(LTRIM(RTRIM(ISNULL(Condition,'')))), UPPER(LTRIM(RTRIM(ISNULL(CN,'')))) " &
            "ORDER BY CASE WHEN LTRIM(RTRIM(ISNULL(BMEvidence_ImgFile,''))) IN ('','~') THEN 1 ELSE 0 END, BMEvidenceID) AS SlotRank " &
            "FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidence_Category='TEST BOARD') " &
            "SELECT * FROM BoardRows ORDER BY CASE WHEN SlotRank=1 THEN 0 ELSE 1 END, EmptyReference, BMEvidenceID"
        Using command As New SqlCommand(sql, connection)
            command.Parameters.AddWithValue("@bmID", bmId)
            Using reader As SqlDataReader = command.ExecuteReader()
                While reader.Read()
                    Dim condition As String = reader("Condition").ToString().Trim().ToUpperInvariant()
                    Dim connector As String = reader("CN").ToString().Trim().ToUpperInvariant()
                    Dim reference As String = reader("BMEvidence_ImgFile").ToString()
                    Dim connectorIndex As Integer
                    Dim destination As Integer = 0
                    If (condition = "BEFORE" OrElse condition = "AFTER") AndAlso
                        connector.Length = 3 AndAlso connector.StartsWith("CN", StringComparison.Ordinal) AndAlso
                        Integer.TryParse(connector.Substring(2), connectorIndex) AndAlso
                        connectorIndex >= 1 AndAlso connectorIndex <= 9 Then
                        If usedSlots.Add(condition & ":" & connector) Then
                            destination = connectorIndex
                        ElseIf connectorIndex <= 8 Then
                            'All explicitly assigned positions have already been reserved by the query.
                            'Use the first free picture position on the same side; never borrow CN9.
                            For candidate As Integer = 1 To 8
                                If usedSlots.Add(condition & ":CN" & candidate.ToString()) Then
                                    destination = candidate
                                    Exit For
                                End If
                            Next
                        End If
                    End If
                    If destination > 0 Then
                        Dim sheet As ExcelWorksheet = If(destination >= 5 AndAlso destination <= 8, boardSheet, mainSheet)
                        Dim anchor As String = If(condition = "BEFORE", beforeAnchors(destination - 1), afterAnchors(destination - 1))
                        Dim width As Double = If(destination = 9, 1.46, If(destination >= 5 AndAlso destination <= 8, 1.26, 1.27))
                        Dim height As Double = If(destination = 9, 1.66, If(destination >= 5 AndAlso destination <= 8, 0.88, 0.8))
                        AddLegacyEvidencePicture(sheet, reference, anchor, width, height, storageRoot, placeholder, True)
                        If destination <> connectorIndex Then
                            System.Diagnostics.Trace.TraceInformation("TE evidence export: board evidence {0}, {1} {2} displayed in CN{3}.", reader("BMEvidenceID"), condition, connector, destination)
                        End If
                        Continue While
                    End If

                    'Only capacity overflow, repeated CN9 or unmapped records require the appendix.
                    If appendix Is Nothing Then
                        appendix = workbook.Worksheets.Add("Additional Test Board Evidence")
                        appendix.Columns(0).Width = 14 * 256
                        appendix.Columns(1).Width = 15 * 256
                        appendix.Columns(2).Width = 19 * 256
                        appendix.Columns(3).Width = 37 * 256
                        appendix.Columns(4).Width = 42 * 256
                        appendix.Cells("A1").Value = "ADDITIONAL TEST BOARD EVIDENCE"
                        appendix.Cells("A2").Value = "BM ID: " & bmId
                        appendix.Cells("A3").Value = "EVIDENCE ID"
                        appendix.Cells("B3").Value = "CONDITION"
                        appendix.Cells("C3").Value = "CONNECTOR"
                        appendix.Cells("D3").Value = "TITLE / REMARKS"
                        appendix.Cells("E3").Value = "PICTURE"
                        For column As Integer = 0 To 4
                            appendix.Cells(2, column).Style.Font.Weight = ExcelFont.BoldWeight
                        Next
                        appendix.PrintOptions.PaperType = PaperType.A4
                        appendix.PrintOptions.Portrait = False
                        appendix.PrintOptions.FitToPage = True
                        appendix.PrintOptions.FitWorksheetWidthToPages = 1
                        appendix.PrintOptions.FitWorksheetHeightToPages = 0
                        appendix.PrintOptions.HorizontalCentered = True
                    End If
                    appendix.Cells(row, 0).Value = reader("BMEvidenceID").ToString()
                    appendix.Cells(row, 1).Value = reader("Condition").ToString()
                    appendix.Cells(row, 2).Value = reader("CN").ToString()
                    appendix.Cells(row, 3).Value = (reader("BMEvidence_Title").ToString() & vbLf & reader("BMEvidence_Desc").ToString()).Trim()
                    For column As Integer = 0 To 3
                        appendix.Cells(row, column).Style.WrapText = True
                    Next
                    appendix.Rows(row).Height = 3300
                    AddLegacyEvidencePicture(appendix, reference, "E" & (row + 1).ToString(), 2.8, 2.1, storageRoot, placeholder, True)
                    row += 1
                End While
            End Using
        End Using
    End Sub

    Private Sub LegacyEMakingPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/CWC.xlsx"))
        Dim ws As ExcelWorksheet = wb.Worksheets("FORMAT")
        Dim ws_2 As ExcelWorksheet = wb.Worksheets("TESTBOARD")
        Dim noImage As String = "~/Assets/Images/noimage.png"
        Dim Filename As String = ""
        Dim strFolder As String = "//172.26.220.161/TEeMaintenanceSystem"
        'The legacy print footer contains &A (worksheet name) and &F (file name).
        ws.HeadersFooters.DefaultPage.Footer.LeftSection.Content = String.Empty
        ws.HeadersFooters.DefaultPage.Footer.CenterSection.Content = String.Empty
        ws.Cells("D49").Value = "CN4"
        ws.Cells("B69").Value = "TELEKO CHECKING"
        ws.Cells("G71").Style.WrapText = False
        ws.Cells("G71").Style.ShrinkToFit = True
        Dim oConn As New SqlConnection
        Dim ooConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr1_A As String = "SELECT TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'PHENOMENON' AND bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr2_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr3_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'PROGRAM LOADED' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr5_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'TEST CABLE' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr6_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'OTHER EVIDENCE' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr7_A As String = "SELECT TOP 4 * FROM TEBMEvidenceMaking where bmID = " & bmID & " and BMEvidence_Category='TELEKO EVIDENCE' and TelekoEvidence <> '' AND TelekoEvidence is not null"

        Dim mSQLStr_Data As String = "Select Distinct TelekoCheckingData, TelekoEvidence, Ideas, Remarks, WaferNo,QualityDefect From TEBMEvidenceMaking Where bmID=" & bmID & " AND (BMEvidence_Category IS NULL OR BMEvidence_Category <> 'QUALITY CHECK') GROUP BY TelekoCheckingData, TelekoEvidence, Ideas, Remarks, WaferNo,QualityDefect"
        Dim mSQLStr_Cat_Remarks As String = "select Distinct BMEvidence_Category, Condition, BMEvidence_Desc from TEBMEvidenceMaking where bmID = " & bmID & "  and BMEvidence_Category <> 'TELEKO EVIDENCE' AND BMEvidence_Desc <> ''"
        Dim emCatR As New SqlCommand(mSQLStr_Cat_Remarks, oConn)
        Dim emDRCat As SqlDataReader = (emCatR.ExecuteReader)

        Do While emDRCat.Read
            If emDRCat("BMEvidence_Category").ToString = "PHENOMENON" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H20").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "PHENOMENON" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P20").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "MACHINE COUNTER AND VISUAL BIN" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H31").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "MACHINE COUNTER AND VISUAL BIN" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P31").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "PROGRAM LOADED" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H36").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "PROGRAM LOADED" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P36").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST BOARD" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H45").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST BOARD" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P45").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST CABLE" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H54").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST CABLE" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P54").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "OTHER EVIDENCE" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H62").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "OTHER EVIDENCE" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P62").Value = emDRCat("BMEvidence_Desc").ToString
            End If
        Loop
        emDRCat.Close()
        ws.Cells("N12").Value = GetTEAssign(bmID)
        Dim emDC1 As New SqlCommand(mSQLStr1_A, oConn)
        Dim emDR1 As SqlDataReader = (emDC1.ExecuteReader)
        Dim imagesDat1_A(5) As String
        Dim imagesDat1_B(5) As String

        imagesDat1_A(0) = ""
        imagesDat1_A(1) = ""
        imagesDat1_A(2) = ""
        imagesDat1_A(3) = ""

        imagesDat1_B(0) = ""
        imagesDat1_B(1) = ""
        imagesDat1_B(2) = ""
        imagesDat1_B(3) = ""

        Dim iCnt1A As Integer = 0
        Dim iCnt1B As Integer = 0
        Do While emDR1.Read

            If (emDR1("Condition").ToString) = "BEFORE" Then
                imagesDat1_A(iCnt1A) = emDR1("BMEvidence_ImgFile").ToString
                iCnt1A += 1
            Else
                imagesDat1_B(iCnt1B) = emDR1("BMEvidence_ImgFile").ToString
                iCnt1B += 1
            End If

        Loop
        emDR1.Close()

        AddLegacyEvidencePicture(ws, imagesDat1_A(0).ToString(), "B20", 1.3, 1.61, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat1_A(1).ToString(), "D20", 1.46, 1.61, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat1_A(2).ToString(), "F20", 1.52, 1.61, strFolder, noImage)

        AddLegacyEvidencePicture(ws, imagesDat1_B(0).ToString(), "J20", 1.3, 1.61, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat1_B(1).ToString(), "L20", 1.46, 1.61, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat1_B(2).ToString(), "N20", 1.52, 1.61, strFolder, noImage)

        Dim emDC2 As New SqlCommand(mSQLStr2_A, oConn)
        Dim emDR2 As SqlDataReader = (emDC2.ExecuteReader)
        Dim imagesDat2_A(5) As String
        Dim imagesDat2_B(5) As String

        imagesDat2_A(0) = ""
        imagesDat2_A(1) = ""
        imagesDat2_A(2) = ""
        imagesDat2_A(3) = ""

        imagesDat2_B(0) = ""
        imagesDat2_B(1) = ""
        imagesDat2_B(2) = ""
        imagesDat2_B(3) = ""

        Dim iCnt2A As Integer = 0
        Dim iCnt2B As Integer = 0
        Do While emDR2.Read

            If (emDR2("Condition").ToString) = "BEFORE" Then
                imagesDat2_A(iCnt2A) = emDR2("BMEvidence_ImgFile").ToString
                iCnt2A += 1
            Else
                imagesDat2_B(iCnt2B) = emDR2("BMEvidence_ImgFile").ToString
                iCnt2B += 1
            End If

        Loop
        emDR2.Close()

        AddLegacyEvidencePicture(ws, imagesDat2_A(0).ToString(), "B31", 1.29, 1.44, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat2_A(1).ToString(), "D31", 1.44, 1.44, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat2_A(2).ToString(), "F31", 1.48, 1.44, strFolder, noImage)

        AddLegacyEvidencePicture(ws, imagesDat2_B(0).ToString(), "J31", 1.27, 1.44, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat2_B(1).ToString(), "L31", 1.48, 1.44, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat2_B(2).ToString(), "N31", 1.52, 1.44, strFolder, noImage)

        Dim emDC3 As New SqlCommand(mSQLStr3_A, oConn)
        Dim emDR3 As SqlDataReader = (emDC3.ExecuteReader)
        Dim imagesDat3_A(5) As String
        Dim imagesDat3_B(5) As String

        imagesDat3_A(0) = ""
        imagesDat3_A(1) = ""
        imagesDat3_A(2) = ""
        imagesDat3_A(3) = ""

        imagesDat3_B(0) = ""
        imagesDat3_B(1) = ""
        imagesDat3_B(2) = ""
        imagesDat3_B(3) = ""

        Dim iCnt3A As Integer = 0
        Dim iCnt3B As Integer = 0
        Do While emDR3.Read
            If (emDR3("Condition").ToString) = "BEFORE" Then
                imagesDat3_A(iCnt3A) = emDR3("BMEvidence_ImgFile").ToString
                iCnt3A += 1
            Else
                imagesDat3_B(iCnt3B) = emDR3("BMEvidence_ImgFile").ToString
                iCnt3B += 1
            End If
        Loop
        emDR3.Close()

        AddLegacyEvidencePicture(ws, imagesDat3_A(0).ToString(), "B36", 1.27, 1.66, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat3_A(1).ToString(), "D36", 1.46, 1.66, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat3_A(2).ToString(), "F36", 1.46, 1.66, strFolder, noImage)

        AddLegacyEvidencePicture(ws, imagesDat3_B(0).ToString(), "J36", 1.26, 1.66, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat3_B(1).ToString(), "L36", 1.46, 1.66, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat3_B(2).ToString(), "N36", 1.52, 1.66, strFolder, noImage)

        AppendTestBoardEvidence(wb, ws, ws_2, oConn, bmID, strFolder, noImage)

        Dim emDC5 As New SqlCommand(mSQLStr5_A, oConn)
        Dim emDR5 As SqlDataReader = (emDC5.ExecuteReader)
        Dim imagesDat5_A(5) As String
        Dim imagesDat5_B(5) As String

        imagesDat5_A(0) = ""
        imagesDat5_A(1) = ""
        imagesDat5_A(2) = ""
        imagesDat5_A(3) = ""

        imagesDat5_B(0) = ""
        imagesDat5_B(1) = ""
        imagesDat5_B(2) = ""
        imagesDat5_B(3) = ""

        Dim iCnt5A As Integer = 0
        Dim iCnt5B As Integer = 0
        Do While emDR5.Read
            If (emDR5("Condition").ToString) = "BEFORE" Then
                imagesDat5_A(iCnt5A) = emDR5("BMEvidence_ImgFile").ToString
                iCnt5A += 1
            Else
                imagesDat5_B(iCnt5B) = emDR5("BMEvidence_ImgFile").ToString
                iCnt5B += 1
            End If

        Loop
        emDR5.Close()

        AddLegacyEvidencePicture(ws, imagesDat5_A(0).ToString(), "B54", 1.27, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat5_A(1).ToString(), "D54", 1.46, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat5_A(2).ToString(), "F54", 1.46, 1.42, strFolder, noImage)

        AddLegacyEvidencePicture(ws, imagesDat5_B(0).ToString(), "J54", 1.27, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat5_B(1).ToString(), "L54", 1.46, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat5_B(2).ToString(), "N54", 1.53, 1.42, strFolder, noImage)

        Dim emDC6 As New SqlCommand(mSQLStr6_A, oConn)
        Dim emDR6 As SqlDataReader = (emDC6.ExecuteReader)
        Dim imagesDat6_A(10) As String
        Dim imagesDat6_B(10) As String

        imagesDat6_A(0) = ""
        imagesDat6_A(1) = ""
        imagesDat6_A(2) = ""
        imagesDat6_A(3) = ""

        imagesDat6_B(0) = ""
        imagesDat6_B(1) = ""
        imagesDat6_B(2) = ""
        imagesDat6_B(3) = ""

        Dim iCnt6A As Integer = 0
        Dim iCnt6B As Integer = 0
        Do While emDR6.Read
            If (emDR6("Condition").ToString) = "BEFORE" Then
                imagesDat6_A(iCnt6A) = emDR6("BMEvidence_ImgFile").ToString
                iCnt6A += 1
            Else
                imagesDat6_B(iCnt6B) = emDR6("BMEvidence_ImgFile").ToString
                iCnt6B += 1
            End If

        Loop
        emDR6.Close()

        AddLegacyEvidencePicture(ws, imagesDat6_A(0).ToString(), "B62", 1.27, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat6_A(1).ToString(), "D62", 1.46, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat6_A(2).ToString(), "F62", 1.46, 1.42, strFolder, noImage)

        AddLegacyEvidencePicture(ws, imagesDat6_B(0).ToString(), "J62", 1.26, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat6_B(1).ToString(), "L62", 1.46, 1.42, strFolder, noImage)
        AddLegacyEvidencePicture(ws, imagesDat6_B(2).ToString(), "N62", 1.52, 1.42, strFolder, noImage)

        Dim tsc1 As String = ""
        Dim tsc2 As String = ""
        Dim tsc3 As String = ""

        Dim arrTeleko() As String = {"H", "J", "M", "O"} '
        Dim intTeleko As Int32 = 0

        Dim emDC_DataTeleko As New SqlCommand(mSQLStr7_A, oConn)
        Dim emDR_DataTeleko As SqlDataReader = (emDC_DataTeleko.ExecuteReader)

        Do While emDR_DataTeleko.Read
            AddLegacyEvidencePicture(ws, emDR_DataTeleko("TelekoEvidence").ToString(), arrTeleko(intTeleko) + "70", 1.54, 1.4, strFolder, noImage)
            intTeleko += 1
        Loop
        emDR_DataTeleko.Close()

        Dim emDC_Data As New SqlCommand(mSQLStr_Data, oConn)
        Dim emDR_Data As SqlDataReader = (emDC_Data.ExecuteReader)

        Do While emDR_Data.Read
            ws.Cells("B78").Value = emDR_Data("Ideas").ToString

            ws.Cells("M7").Value = emDR_Data("WaferNo").ToString

            Dim UProdLot As String = emDR_Data("TelekoCheckingData").ToString
            If UProdLot <> "" Then
                Dim arrQCData() As String = UProdLot.Split("|")
                If arrQCData.Length = 5 Then
                    Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                    ws.Cells("B72").Value = arrQCDataVal1(0)
                    ws.Cells("C72").Value = arrQCDataVal1(1)
                    ws.Cells("E72").Value = arrQCDataVal1(2)
                    ws.Cells("G72").Value = arrQCDataVal1(3)

                    Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                    ws.Cells("B73").Value = arrQCDataVal2(0)
                    ws.Cells("C73").Value = arrQCDataVal2(1)
                    ws.Cells("E73").Value = arrQCDataVal2(2)
                    ws.Cells("G73").Value = arrQCDataVal2(3)

                    Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                    ws.Cells("B74").Value = arrQCDataVal3(0)
                    ws.Cells("C74").Value = arrQCDataVal3(1)
                    ws.Cells("E74").Value = arrQCDataVal3(2)
                    ws.Cells("G74").Value = arrQCDataVal3(3)

                    Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                    ws.Cells("B75").Value = arrQCDataVal4(0)
                    ws.Cells("C75").Value = arrQCDataVal4(1)
                    ws.Cells("E75").Value = arrQCDataVal4(2)
                    ws.Cells("G75").Value = arrQCDataVal4(3)

                    Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                    ws.Cells("B76").Value = arrQCDataVal5(0)
                    ws.Cells("C76").Value = arrQCDataVal5(1)
                    ws.Cells("E76").Value = arrQCDataVal5(2)
                    ws.Cells("G76").Value = arrQCDataVal5(3)

                End If
            End If
        Loop
        emDR_Data.Close()

        AppendLegacyQualityConditionReport(wb, oConn, bmID, strFolder, noImage)
        AppendQualityEvidenceReport(wb, oConn, bmID)

        Dim Sql As String = "SELECT * FROM ViewTEData_Test Where bmID ='" & bmID & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            ws.Cells("M4").Value = DR("MCNo").ToString 'Mc no
            ws.Cells("P4").Value = DR("TesterNo").ToString 'Mc no
            ws.Cells("M6").Value = DR("DeviceName").ToString 'Device Name
            ws.Cells("M8").Value = DR("LOTNo").ToString 'Lot No
            ws.Cells("B5").Value = tbxTestNoNG.Text
            ' Match the BM report's total machine stop time (waiting + repair).
            ' Do not treat unavailable historical values as zero or fail the export.
            Dim waitingMinutes As Decimal
            Dim repairMinutes As Decimal
            If Decimal.TryParse(DR("WaitingTime1").ToString, waitingMinutes) AndAlso
               Decimal.TryParse(DR("RepairTime1").ToString, repairMinutes) Then
                ws.Cells("Q10").Value = (waitingMinutes + repairMinutes).ToString() & " Mins."
            Else
                ws.Cells("Q10").Value = "N/A"
            End If
            ws.Cells("M14").Value = DR("OPRemarks").ToString

            If (DR("StartOfRepair").ToString <> "") Then
                Dim dts As DateTime = Convert.ToDateTime(DR("StartOfRepair").ToString)
                ws.Cells("M10").Value = dts.ToString("MM-dd-yyyy") 'Start Date
                ws.Cells("M11").Value = dts.ToString("hh:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture) 'Start Time
            End If

            If (DR("EndOfRepair").ToString <> "") Then
                Dim dte As DateTime = Convert.ToDateTime(DR("EndOfRepair").ToString)
                ws.Cells("O10").Value = dte.ToString("MM-dd-yyyy") 'End Date
                ws.Cells("O11").Value = dte.ToString("hh:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture) 'End Time
            End If

            ws.PrintOptions.BottomMargin = (0)
            ws.PrintOptions.LeftMargin = 0
            ws.PrintOptions.TopMargin = 0
            ws.PrintOptions.RightMargin = (0)
            ws.PrintOptions.FitToPage = True
            ws.PrintOptions.FitWorksheetWidthToPages = 1
            ws.PrintOptions.FitWorksheetHeightToPages = 1
            ws.PrintOptions.PaperType = PaperType.A4
            ws.PrintOptions.HorizontalCentered = True
            ws.PrintOptions.VerticalCentered = True
            ws.PrintOptions.Portrait = True

            ws_2.PrintOptions.BottomMargin = (0)
            ws_2.PrintOptions.LeftMargin = 0
            ws_2.PrintOptions.TopMargin = 0
            ws_2.PrintOptions.RightMargin = (0)
            ws_2.PrintOptions.FitToPage = True
            ws_2.PrintOptions.FitWorksheetWidthToPages = 1
            ws_2.PrintOptions.FitWorksheetHeightToPages = 1
            ws_2.PrintOptions.PaperType = PaperType.A4
            ws_2.PrintOptions.HorizontalCentered = True
            ws_2.PrintOptions.VerticalCentered = True
            ws_2.PrintOptions.Portrait = True

            Dim response As HttpResponse = Me.Response
            Dim ExcelSaveOptions = New XlsxSaveOptions()
            ExcelSaveOptions.ImageDpi = 220
            Dim PDFSaveOptions = New GemBox.Spreadsheet.PdfSaveOptions()
            PDFSaveOptions.ImageDpi = 220
            PDFSaveOptions.SelectionType = SelectionType.EntireFile

            If isPdf = True Then
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", PDFSaveOptions)
            Else
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx", ExcelSaveOptions)
            End If
        Loop
        oConn.Close()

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
