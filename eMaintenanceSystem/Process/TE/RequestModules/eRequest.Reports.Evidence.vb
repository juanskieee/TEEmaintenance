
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

    Private Sub EMakingPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/CWC.xlsx"))
        Dim ws As ExcelWorksheet = wb.Worksheets(0)
        Dim ws_2 As ExcelWorksheet = wb.Worksheets(1)
        Dim ws_3 As ExcelWorksheet = wb.Worksheets(2)
        Dim noImage As String = "~/Assets/Images/noimage.png"
        Dim Filename As String = ""
        Dim strFolder As String = "//172.26.220.161/TEeMaintenanceSystem"
        Dim oConn As New SqlConnection
        Dim ooConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr1_A As String = "SELECT TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'PHENOMENON' AND bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr2_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr3_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'PROGRAM LOADED' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr4_A As String = "Select TOP 20 * From TEBMEvidenceMaking Where BMEvidence_Category = 'TEST BOARD' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr5_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'TEST CABLE' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr6_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'OTHER EVIDENCE' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr7_A As String = "SELECT TOP 4 * FROM TEBMEvidenceMaking where bmID = " & bmID & " and BMEvidence_Category='TELEKO EVIDENCE' and TelekoEvidence <> '' AND TelekoEvidence is not null"
        Dim mSQLStr8_A As String = "Select TOP 1 * From TEBMEvidenceMaking Where BMEvidence_Category = 'BEFORE QUALITY CONDITION' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr9_A As String = "Select TOP 1 * From TEBMEvidenceMaking Where BMEvidence_Category = 'AFTER QUALITY CONDITION' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr10_A As String = "Select TOP 1 * From TEBMEvidenceMaking Where BMEvidence_Category = 'IDEAL QUALITY CONDITION' and bmID=" & bmID & "  ORDER BY BMEvidenceID "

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
            ElseIf emDRCat("BMEvidence_Category").ToString = "BEFORE QUALITY CONDITION" And emDRCat("Condition").ToString = "BEFORE" Then
                ws_3.Cells("E7").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "AFTER QUALITY CONDITION" And emDRCat("Condition").ToString = "AFTER" Then
                ws_3.Cells("J7").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "IDEAL QUALITY CONDITION" And emDRCat("Condition").ToString = "AFTER" Then
                ws_3.Cells("O7").Value = emDRCat("BMEvidence_Desc").ToString
            End If
        Loop
        emDRCat.Close()
        ws.Cells("N12").Value = GetTEAssign(bmID)
        Try

            Dim emDC1_QD As New SqlCommand(mSQLStr8_A, oConn)
            Dim emDR1_QD As SqlDataReader = (emDC1_QD.ExecuteReader)
            Dim imagesDat1_A_QD(5) As String
            imagesDat1_A_QD(0) = ""
            Do While emDR1_QD.Read
                imagesDat1_A_QD(0) = emDR1_QD("BMEvidence_ImgFile").ToString
            Loop
            emDR1_QD.Close()
            ws_3.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A_QD(0).ToString().Replace("~", "")), strFolder & imagesDat1_A_QD(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "F3", 2.1, 1.7, LengthUnit.Inch)


            Dim emDC2_QD As New SqlCommand(mSQLStr9_A, oConn)
            Dim emDR2_QD As SqlDataReader = (emDC2_QD.ExecuteReader)
            Dim imagesDat2_A_QD(5) As String
            imagesDat2_A_QD(0) = ""
            Do While emDR2_QD.Read
                imagesDat2_A_QD(0) = emDR2_QD("BMEvidence_ImgFile").ToString
            Loop
            emDR2_QD.Close()
            ws_3.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A_QD(0).ToString().Replace("~", "")), strFolder & imagesDat2_A_QD(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "K3", 2.1, 1.7, LengthUnit.Inch)


            Dim emDC3_QD As New SqlCommand(mSQLStr10_A, oConn)
            Dim emDR3_QD As SqlDataReader = (emDC3_QD.ExecuteReader)
            Dim imagesDat3_A_QD(5) As String
            imagesDat3_A_QD(0) = ""
            Do While emDR3_QD.Read
                imagesDat3_A_QD(0) = emDR3_QD("BMEvidence_ImgFile").ToString
            Loop
            emDR3_QD.Close()
            ws_3.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A_QD(0).ToString().Replace("~", "")), strFolder & imagesDat3_A_QD(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "P3", 2.1, 1.7, LengthUnit.Inch)


        Catch ex As Exception

        End Try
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

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A(0).ToString().Replace("~", "")), strFolder & imagesDat1_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B20", 1.3, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A(1).ToString().Replace("~", "")), strFolder & imagesDat1_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D20", 1.46, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A(2).ToString().Replace("~", "")), strFolder & imagesDat1_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F20", 1.52, 1.61, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_B(0).ToString().Replace("~", "")), strFolder & imagesDat1_B(0).Replace("~", ""), Server.MapPath(noImage)), "J20", 1.3, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_B(1).ToString().Replace("~", "")), strFolder & imagesDat1_B(1).Replace("~", ""), Server.MapPath(noImage)), "L20", 1.46, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_B(2).ToString().Replace("~", "")), strFolder & imagesDat1_B(2).Replace("~", ""), Server.MapPath(noImage)), "N20", 1.52, 1.61, LengthUnit.Inch)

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

        'ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesDat2_A(0))), Server.MapPath(imagesDat2_A(0)), Server.MapPath(noImage)), "B31", 1.29, 1.44, LengthUnit.Inch)
        'ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesDat2_A(1))), Server.MapPath(imagesDat2_A(1)), Server.MapPath(noImage)), "D31", 1.44, 1.44, LengthUnit.Inch)
        'ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesDat2_A(2))), Server.MapPath(imagesDat2_A(2)), Server.MapPath(noImage)), "F31", 1.48, 1.44, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A(0).ToString().Replace("~", "")), strFolder & imagesDat2_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B31", 1.29, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A(1).ToString().Replace("~", "")), strFolder & imagesDat2_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D31", 1.44, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A(2).ToString().Replace("~", "")), strFolder & imagesDat2_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F31", 1.48, 1.44, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_B(0).ToString().Replace("~", "")), strFolder & imagesDat2_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J31", 1.27, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_B(1).ToString().Replace("~", "")), strFolder & imagesDat2_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L31", 1.48, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_B(2).ToString().Replace("~", "")), strFolder & imagesDat2_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N31", 1.52, 1.44, LengthUnit.Inch)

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

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A(0).ToString().Replace("~", "")), strFolder & imagesDat3_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B36", 1.27, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A(1).ToString().Replace("~", "")), strFolder & imagesDat3_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D36", 1.46, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A(2).ToString().Replace("~", "")), strFolder & imagesDat3_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F36", 1.46, 1.66, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_B(0).ToString().Replace("~", "")), strFolder & imagesDat3_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J36", 1.26, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_B(1).ToString().Replace("~", "")), strFolder & imagesDat3_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L36", 1.46, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_B(2).ToString().Replace("~", "")), strFolder & imagesDat3_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N36", 1.52, 1.66, LengthUnit.Inch)

        Dim emDC4 As New SqlCommand(mSQLStr4_A, oConn)
        Dim emDR4 As SqlDataReader = (emDC4.ExecuteReader)

        Do While emDR4.Read
            'remarksData(iCnt) = emDR("BMEvidence_Desc").ToString
            If (emDR4("Condition").ToString) = "BEFORE" Then
                If (emDR4("CN").ToString) = "CN1" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "B45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "B45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN2" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "D45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "D45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN3" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "B49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "B49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN4" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "D49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "D49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN5" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "A3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "A3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN6" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "C3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "C3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN7" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "A7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "A7", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN8" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "C7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "C7", 1.26, 0.88, LengthUnit.Inch)
                Else
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "F45", 1.46, 1.66, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "F45", 1.46, 1.66, LengthUnit.Inch)
                End If
                'ws.Cells("H45").Value = emDR4("BMEvidence_Desc").ToString
            Else
                If (emDR4("CN").ToString) = "CN1" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "J45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "J45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN2" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "L45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "L45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN3" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "J49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "J49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN4" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "L49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "L49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN5" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "G3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "G3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN6" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "I3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "I3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN7" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "G7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "G7", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN8" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "I7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "I7", 1.26, 0.88, LengthUnit.Inch)
                Else
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "N45", 1.46, 1.66, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "N45", 1.46, 1.66, LengthUnit.Inch)
                End If
                'ws.Cells("P45").Value = emDR4("BMEvidence_Desc").ToString
            End If
        Loop
        emDR4.Close()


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

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_A(0).ToString().Replace("~", "")), strFolder & imagesDat5_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B54", 1.27, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_A(1).ToString().Replace("~", "")), strFolder & imagesDat5_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D54", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_A(2).ToString().Replace("~", "")), strFolder & imagesDat5_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F54", 1.46, 1.42, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_B(0).ToString().Replace("~", "")), strFolder & imagesDat5_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J54", 1.27, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_B(1).ToString().Replace("~", "")), strFolder & imagesDat5_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L54", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_B(2).ToString().Replace("~", "")), strFolder & imagesDat5_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N54", 1.53, 1.42, LengthUnit.Inch)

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


        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_A(0).ToString().Replace("~", "")), strFolder & imagesDat6_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B62", 1.27, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_A(1).ToString().Replace("~", "")), strFolder & imagesDat6_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D62", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_A(2).ToString().Replace("~", "")), strFolder & imagesDat6_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F62", 1.46, 1.42, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_B(0).ToString().Replace("~", "")), strFolder & imagesDat6_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J62", 1.26, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_B(1).ToString().Replace("~", "")), strFolder & imagesDat6_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L62", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_B(2).ToString().Replace("~", "")), strFolder & imagesDat6_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N62", 1.52, 1.42, LengthUnit.Inch)

        Dim tsc1 As String = ""
        Dim tsc2 As String = ""
        Dim tsc3 As String = ""

        Dim arrTeleko() As String = {"H", "J", "M", "O"} '
        Dim intTeleko As Int32 = 0

        Dim emDC_DataTeleko As New SqlCommand(mSQLStr7_A, oConn)
        Dim emDR_DataTeleko As SqlDataReader = (emDC_DataTeleko.ExecuteReader)


        Do While emDR_DataTeleko.Read
            ws.Pictures.Add(If(File.Exists(strFolder & emDR_DataTeleko("TelekoEvidence").ToString().Replace("~", "")), strFolder & emDR_DataTeleko("TelekoEvidence").ToString().Replace("~", ""), Server.MapPath(noImage)), arrTeleko(intTeleko) + "70", 1.54, 1.4, LengthUnit.Inch)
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
                ws.Cells("M11").Value = dts.ToString("HH:mm:ss -tt") 'Start Time
            End If


            If (DR("EndOfRepair").ToString <> "") Then
                Dim dte As DateTime = Convert.ToDateTime(DR("EndOfRepair").ToString)
                ws.Cells("O10").Value = dte.ToString("MM-dd-yyyy") 'End Date
                ws.Cells("O11").Value = dte.ToString("HH:mm:ss -tt") 'End Time
            End If

            ws.PrintOptions.BottomMargin = (0)
            ws.PrintOptions.LeftMargin = 0
            ws.PrintOptions.TopMargin = 0
            ws.PrintOptions.RightMargin = (0)
            ws.PrintOptions.FitToPage = True
            ws.PrintOptions.PaperType = PaperType.A4
            ws.PrintOptions.HorizontalCentered = True
            ws.PrintOptions.VerticalCentered = True
            ws.PrintOptions.Portrait = True

            ws_2.PrintOptions.BottomMargin = (0)
            ws_2.PrintOptions.LeftMargin = 0
            ws_2.PrintOptions.TopMargin = 0
            ws_2.PrintOptions.RightMargin = (0)
            ws_2.PrintOptions.FitToPage = True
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
