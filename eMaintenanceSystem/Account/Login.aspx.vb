Imports System.Web
Imports System.Web.UI
Imports Microsoft.AspNet.Identity
Imports Microsoft.AspNet.Identity.EntityFramework
Imports Microsoft.AspNet.Identity.Owin
Imports Microsoft.Owin.Security
Imports Owin
Imports System.Data
Imports System.Data.SqlClient


Partial Public Class Login
    Inherits Page

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim oConn As SqlConnection
    Dim oCmd As SqlCommand
    Dim Pos As String

    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        If Not Me.IsPostBack Then
            If Me.Page.User.Identity.IsAuthenticated Then
                FormsAuthentication.SignOut()
                Response.Redirect("~/Account/Login.aspx")
            End If
        End If

    End Sub

    Protected Sub LogIn(sender As Object, e As EventArgs)

        Dim oReader As SqlDataReader
        Dim userId As Integer = 0
        Dim userData As String = String.Empty
        Dim IsActive As Integer = 0
        Dim userSkillData As String = String.Empty

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("validate", oConn)

                oCmd.CommandType = CommandType.StoredProcedure
                oCmd.Parameters.AddWithValue("@EmpNo", LoginUser.UserName)
                oCmd.Parameters.AddWithValue("@Password", LoginUser.Password)

                oConn.Open()

                oReader = oCmd.ExecuteReader()
                oReader.Read()
                If oReader.HasRows Then
                    userId = Convert.ToInt32(oReader("UserID"))
                    Pos = oReader("Position")
                    'userData = "{'UserID':'" + oReader("UserID").ToString() + "','Position':'" + oReader("Position").ToString() + "','Location':'" + oReader("Location").ToString() + "','Process':'" + oReader("Process").ToString() + "','IsActive':'" + oReader("IsActive").ToString() + "','AccountNo':'" + oReader("AccountNo").ToString() + "'}"
                    userSkillData = GetUserSkillData(oReader("AccountNo").ToString(), oReader("Process").ToString(), oReader("Position").ToString())
                    userData = "{'UserID':'" + oReader("UserID").ToString() + "','Position':'" + oReader("Position").ToString() + "','Location':'" + oReader("Location").ToString() + "','Process':'" + oReader("Process").ToString() + "','IsActive':'" + oReader("IsActive").ToString() + "','AccountNo':'" + oReader("AccountNo").ToString() + "'" + userSkillData + "}"
                    IsActive = Convert.ToInt16(oReader("IsActive"))
                    If IsActive = 0 Then
                        userId = -1
                    End If
                End If
                oConn.Close()
            End Using
        End Using


        If IsValid Then

            Select Case userId
                Case -1
                    LoginUser.FailureText = "Your account was found, but not yet Activated."
                    Exit Select
                Case 0
                    LoginUser.FailureText = "Username or Password is Incorrect."
                    Exit Select
                Case Else
                    If String.Equals(Pos, "DEV", StringComparison.OrdinalIgnoreCase) AndAlso Not Global_asax.DevInspectionAllowed() Then
                        LoginUser.FailureText = "DEV inspection is disabled on this instance."
                        Return
                    End If
                    Dim ticket As New FormsAuthenticationTicket(1, LoginUser.UserName, DateTime.Now, DateTime.Now.AddMinutes(2880), LoginUser.DisplayRememberMe, userData,
                                                                FormsAuthentication.FormsCookiePath)
                    Dim hash As String = FormsAuthentication.Encrypt(ticket)
                    Dim cookie As New HttpCookie(FormsAuthentication.FormsCookieName, hash)

                    If ticket.IsPersistent Then
                        cookie.Expires = ticket.Expiration

                    End If
                    Response.Cookies.Add(cookie)
                    'If (Pos <> "TE") Then
                    '    Response.Redirect("~/DashBoard.aspx")
                    'Else
                    '    Response.Redirect("~/TEDashBoard.aspx")
                    'End If
                    Response.Redirect("~/TEDashBoard.aspx")
            End Select
        End If

    End Sub

    Private Function GetUserSkillData(ByVal userID As String, ByVal process As String, ByVal position As String) As String
        Dim strData As String = ""
        Dim dr As SqlDataReader
        Dim strQuery As String = ""

        If process = "PE" Then
            strQuery = "SELECT DISTINCT MCType,BMSkillID FROM dbo.viewSkillMap WHERE acnt_no = '" & userID & "'"
        Else
            If (position = "TE") Then
                strQuery = "SELECT DISTINCT TEType,BMSkillID FROM dbo.viewTESkillMap WHERE acnt_no = '" & userID & "' AND ProcessName = '" & process & "'"
            Else
                strQuery = "SELECT DISTINCT MCType,BMSkillID FROM dbo.viewSkillMap WHERE acnt_no = '" & userID & "' AND ProcessName = '" & process & "'"
            End If

        End If

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand(strQuery, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                dr = oCmd.ExecuteReader()
                If dr.HasRows Then
                    While dr.Read()
                        Dim type As String = ""
                        If position = "TE" Then
                            type = "TEType"
                        Else
                            type = "MCType"
                        End If
                        strData = strData & ",'" + dr(type).ToString() + "':'" + dr("BMSkillID").ToString() + "'"
                    End While
                End If
                oConn.Close()
            End Using
        End Using
        Return strData
    End Function
End Class
