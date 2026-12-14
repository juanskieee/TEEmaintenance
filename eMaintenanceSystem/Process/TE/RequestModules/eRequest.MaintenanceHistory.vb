
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Private Function GetMaintenanceHistory(machineNo As String) As DataTable
        Dim history As New DataTable()
        If String.IsNullOrWhiteSpace(machineNo) Then Return history

        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("SELECT bmID, PMCategory, TesterNo, DeviceName, LOTNo, BoxNo, RequestedBy, TimeOfRequest, RepairedByEnd, ReqTestNoNG, QAction, BMCase, BMTEUnit, BMPoint, BMWorkContent, BMCause, PREVMeasure FROM dbo.gridTEMachineHistory_ver2 WHERE MCNo = @MCNo ORDER BY TimeOfRequest DESC, bmID DESC", connection)
                command.Parameters.Add("@MCNo", SqlDbType.VarChar, 20).Value = machineNo
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(history)
                End Using
            End Using
        End Using
        Return history
    End Function

    Private Sub LoadBMList(machineNo As String, Optional pageIndex As Integer = 0)
        ViewState("MaintenanceHistoryMachine") = machineNo
        Dim history As DataTable = GetMaintenanceHistory(machineNo)
        Dim lastPageIndex As Integer = Math.Max(0, (history.Rows.Count - 1) \ GridView1.PageSize)
        GridView1.PageIndex = Math.Max(0, Math.Min(pageIndex, lastPageIndex))
        GridView1.DataSource = history
        GridView1.DataBind()
    End Sub

    Protected Sub GridView1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles GridView1.SelectedIndexChanged

    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(control As Control)
        ' Confirms that an HtmlForm control is rendered for the specified ASP.NET
        '           server control at run time.     

    End Sub


    Private Function MaintenanceHistoryCsvValue(value As Object) As String
        Dim cellText As String
        If TypeOf value Is DateTime Then
            cellText = DirectCast(value, DateTime).ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)
        Else
            cellText = Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)
        End If

        Dim quote As String = ChrW(34).ToString()
        Return quote & cellText.Replace(quote, quote & quote) & quote
    End Function

    Protected Sub btnExportMHExcel_Click(sender As Object, e As EventArgs) Handles btnExportMHExcel.Click
        If GridView1.Rows.Count = 0 Then Return

        Dim machineNo As String = Convert.ToString(ViewState("MaintenanceHistoryMachine"))
        Dim history As DataTable = GetMaintenanceHistory(machineNo)
        If history.Rows.Count = 0 Then Return

        Dim csv As New System.Text.StringBuilder()
        Dim headers As New System.Collections.Generic.List(Of String)()
        For Each field As BoundField In GridView1.Columns
            headers.Add(MaintenanceHistoryCsvValue(field.HeaderText))
        Next
        csv.AppendLine(String.Join(",", headers))

        For Each row As DataRow In history.Rows
            Dim values As New System.Collections.Generic.List(Of String)()
            For Each field As BoundField In GridView1.Columns
                values.Add(MaintenanceHistoryCsvValue(row(field.DataField)))
            Next
            csv.AppendLine(String.Join(",", values))
        Next

        Response.Clear()
        Response.Buffer = True
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.ContentType = "text/csv"
        Response.AddHeader("content-disposition", "attachment;filename=" & machineNo & "_History.csv")
        ' Include the UTF-8 signature so Excel detects non-ASCII text correctly.
        Response.BinaryWrite(System.Text.Encoding.UTF8.GetPreamble())
        Response.Output.Write(csv.ToString())
        Response.End()
    End Sub

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        Me.LoadBMList(Convert.ToString(ViewState("MaintenanceHistoryMachine")), e.NewPageIndex)
    End Sub
End Class
