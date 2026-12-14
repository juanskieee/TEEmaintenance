
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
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
