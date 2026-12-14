Imports System.Web
Imports System.Web.UI
Imports Microsoft.AspNet.Identity
Imports Microsoft.AspNet.Identity.EntityFramework
Imports Microsoft.AspNet.Identity.Owin
Imports Microsoft.Owin.Security
Imports Owin
Imports System.Data
Imports Newtonsoft.Json.Linq
Public Class SkillMap
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Me.Page.User.Identity.IsAuthenticated = False Then Response.Redirect("~/Process/Account/Login.aspx")

        If Me.Page.User.Identity.IsAuthenticated Then
            Dim _ID As FormsIdentity = User.Identity

            Dim strArray() As String
            Dim dt As DataTable

            strArray = _ID.Ticket.UserData.ToString.Replace("'", "").Replace("{", "").Replace("}", "").Split(",")

            If strArray(1).ToString().Contains("OP") Or strArray(1).ToString().Contains("GL") Then
                Response.Redirect("~/TEDashBoard.aspx")
            End If

            If UBound(strArray) > 5 Then
                dt = New DataTable
                dt.Columns.Add("Machine Type", GetType(String))
                dt.Columns.Add("Skill Level", GetType(String))

                lblName.Text = strArray(1).ToString() & " " & strArray(5).ToString()

                For i = 6 To UBound(strArray)
                    Dim s() As String
                    s = strArray(i).ToString.Split(":")
                    Dim r As DataRow = dt.NewRow
                    r("Machine Type") = s(0).ToString
                    'r("Skill Level") = s(1).ToString

                    If s(1).ToString = "1" Then
                        r("Skill Level") = "Beginner"
                    ElseIf s(1).ToString = "2" Then
                        r("Skill Level") = "Junior"
                    ElseIf s(1).ToString = "3" Then
                        r("Skill Level") = "Senior"
                    ElseIf s(1).ToString = "4" Then
                        r("Skill Level") = "Specialist"
                    End If

                    dt.Rows.Add(r)
                Next
                gridSkill.DataSource = dt
                gridSkill.DataBind()
            End If
        End If
    End Sub


    Protected Sub gridSkill_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles gridSkill.RowDataBound
        If e.Row.Cells(1).Text = "Beginner" Then
            e.Row.Cells(1).ForeColor = Drawing.Color.Red
        ElseIf e.Row.Cells(1).Text = "Junior" Then
            e.Row.Cells(1).ForeColor = Drawing.Color.Orange
        ElseIf e.Row.Cells(1).Text = "Senior" Then
            e.Row.Cells(1).ForeColor = Drawing.Color.LimeGreen
        ElseIf e.Row.Cells(1).Text = "Specialist" Then
            e.Row.Cells(1).ForeColor = Drawing.Color.Green
        End If
    End Sub
End Class