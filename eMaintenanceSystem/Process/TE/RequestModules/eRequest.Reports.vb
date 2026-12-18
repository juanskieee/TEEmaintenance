
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Private Sub BMPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")

        Dim targetTemplate As String = String.Empty

        Dim updatedTemplate As Boolean = Me.txtReqProc.Text = "EDS" OrElse Me.txtReqProc.Text = "FT"
        If Me.txtReqProc.Text = "EDS" Then
            targetTemplate = "TE-EDS-BM.xlsx"
        ElseIf Me.txtReqProc.Text = "FT" Then
            targetTemplate = "TE-FT-BM.xlsx"
        Else
            targetTemplate = "TETemplate.xlsx"
        End If

        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/" & targetTemplate))
        Dim ws As ExcelWorksheet = wb.Worksheets(0)
        Dim manualFields As ExcelWorksheet = If(updatedTemplate, wb.Worksheets(4), ws)
        If updatedTemplate Then manualFields.Cells("B2").Value = bmID

        Dim Filename As String = ""

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT top 1 * FROM ViewTEData_Test Where bmID ='" & lblbmID.Text & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        'nath 2022
        If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then
            WriteEdsCspBMReport(wb, ws, manualFields, DR, updatedTemplate, isPdf)
        Else
            WriteStandardBMReport(wb, ws, manualFields, DR, updatedTemplate, isPdf)
        End If
        'nath 2022

        oConn.Close()

    End Sub
    Private Sub ConfigureBMAccessoriesPrint(ws As ExcelWorksheet, updatedTemplate As Boolean)
        ws.PrintOptions.PaperType = PaperType.A4
        ws.PrintOptions.Portrait = True
        ws.PrintOptions.HorizontalCentered = True
        If updatedTemplate Then
            ' Keep the revised template margins and print the table at the top of its page.
            ws.PrintOptions.FitToPage = True
            ws.PrintOptions.FitWorksheetWidthToPages = 1
            ws.PrintOptions.FitWorksheetHeightToPages = 1
            ws.PrintOptions.VerticalCentered = False
        Else
            ws.PrintOptions.BottomMargin = 0
            ws.PrintOptions.LeftMargin = 0
            ws.PrintOptions.TopMargin = 0
            ws.PrintOptions.RightMargin = 0
            ws.PrintOptions.FitToPage = False
            ws.PrintOptions.VerticalCentered = True
        End If
    End Sub

    Private Function RemoveEmptyReportListItems(value As String) As String
        ' Keep stored checkbox positions intact; omit empty entries only in the report.
        Return String.Join(",", value.Split(","c).Where(Function(item) Not String.IsNullOrWhiteSpace(item))).Trim()
    End Function

    Private Function getProcCodes(procCodeID As String, tableName As String, procCodeIDCrit As String, retValue As String) As String
        Dim oConn As New SqlConnection
        Dim pCodes As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT " & retValue & " FROM " & tableName & " Where " & procCodeIDCrit & "=" & procCodeID & ""
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            pCodes = DR(retValue).ToString
        Loop
        oConn.Close()

        Return pCodes

    End Function

    Private Function RetPFImg(valPF As String) As String
        Select Case valPF.Trim
            Case "Passed"
                Return "~/Assets/Images/PBox2.png"
            Case "Failed"
                Return "~/Assets/Images/FBox2.png"
            Case Else
                Return "~/Assets/Images/PFNBox2.png"
        End Select
    End Function

    Private Function RetABCImg(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/Assets/Images/ABox.png"
            Case "B"
                Return "~/Assets/Images/BBox.png"
            Case "C"
                Return "~/Assets/Images/CBox.png"
            Case Else
                Return "~/Assets/Images/NBox.png"
        End Select
    End Function

    Private Function RetABCImg2(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/Assets/Images/ABox2_.png"
            Case "C"
                Return "~/Assets/Images/CBox2_.png"
            Case Else
                Return "~/Assets/Images/AC2_.png"
        End Select
    End Function

    Private Function RetABCVal(valABC As String, origABC As String, wsCells As String) As String
        Select Case origABC.Trim
            Case "A"
                If valABC = origABC Then
                    Return "Ⓐ"
                Else
                    Return origABC
                End If
            Case "B"
                If valABC = origABC Then
                    Return "Ⓑ"
                Else
                    Return origABC
                End If
            Case "C"
                If valABC = origABC Then
                    Return "Ⓒ"
                Else
                    Return origABC
                End If
            Case Else
                Return origABC
        End Select
    End Function

    Protected Sub btnPrintPDF_Click(sender As Object, e As EventArgs) Handles btnPrintPDF.Click
        BMPrint(Me.lblbmID.Text, True)
    End Sub

    Protected Sub btnPrintExcel_Click(sender As Object, e As EventArgs) Handles btnPrintExcel.Click
        BMPrint(Me.lblbmID.Text, False)
    End Sub

    Protected Sub btnPreview_Click(sender As Object, e As EventArgs) Handles btnPreview.Click
    End Sub


    ' PMCheckSheets

    Dim PDFFileName As String
    Private Sub GetExcelFiles()
        Dim dt As New DataTable

        dt.Columns.Add("ID")
        dt.Columns.Add("Path")
        dt.Columns.Add("FileName")

        Dim FIles() As String
        FIles = Directory.GetFiles(Server.MapPath("~/Templates/PMCheckSheet/"), "*.xlsx")

        For i = 0 To FIles.Count - 1
            Dim GetFileName = New IO.FileInfo(FIles(i))
            dt.Rows.Add(i, GetFileName.ToString, Path.GetFileName(FIles(i)).ToString)
        Next

        GridView7.DataSource = dt
        GridView7.DataBind()
    End Sub

    Protected Sub GridView7_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView7.RowCommand

        Dim rowIndex() As String
        If e.CommandName = "ViewSheet" Then
            rowIndex = e.CommandArgument.ToString.Split("|")

            Response.Clear()
            Response.Buffer = True
            Response.AddHeader("Content-Disposition", "attachment; filename=" + rowIndex(1))
            Response.ContentType = "application/ms-excel"
            Response.WriteFile(rowIndex(0))
            Response.End()

        End If
    End Sub
End Class
