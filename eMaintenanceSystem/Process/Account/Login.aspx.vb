Imports System.Data
Imports System.Data.SqlClient
Imports System.Text
Imports System.Web
Imports System.Web.Security
Imports System.Web.UI

Partial Public Class Login
    Inherits Page

    Private ReadOnly connStr As String = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString

    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        If Not IsPostBack AndAlso User.Identity.IsAuthenticated Then
            FormsAuthentication.SignOut()
            Response.Redirect("~/Process/Account/Login.aspx")
        End If
    End Sub

    Protected Sub LogIn(sender As Object, e As EventArgs)
        If Not IsValid Then Return

        Dim userId As Integer = 0
        Dim userData As String = String.Empty

        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("validate", connection)
                command.CommandType = CommandType.StoredProcedure
                command.Parameters.AddWithValue("@EmpNo", LoginUser.UserName)
                command.Parameters.AddWithValue("@Password", LoginUser.Password)
                connection.Open()

                Using reader As SqlDataReader = command.ExecuteReader()
                    If reader.Read() Then
                        userId = Convert.ToInt32(reader("UserID"))
                        Dim userSkillData As String = GetUserSkillData(reader("AccountNo").ToString(), reader("Process").ToString(), reader("Position").ToString())
                        userData = "{'UserID':'" & reader("UserID").ToString() &
                            "','Position':'" & reader("Position").ToString() &
                            "','Location':'" & reader("Location").ToString() &
                            "','Process':'" & reader("Process").ToString() &
                            "','IsActive':'" & reader("IsActive").ToString() &
                            "','AccountNo':'" & reader("AccountNo").ToString() & "'" & userSkillData & "}"

                        If Convert.ToInt16(reader("IsActive")) = 0 Then userId = -1
                    End If
                End Using
            End Using
        End Using

        Select Case userId
            Case -1
                LoginUser.FailureText = "Your account was found, but not yet Activated."
            Case 0
                LoginUser.FailureText = "Username or Password is Incorrect."
            Case Else
                Dim ticket As New FormsAuthenticationTicket(1, LoginUser.UserName, DateTime.Now,
                    DateTime.Now.AddMinutes(2880), LoginUser.DisplayRememberMe, userData,
                    FormsAuthentication.FormsCookiePath)
                Dim cookie As New HttpCookie(FormsAuthentication.FormsCookieName, FormsAuthentication.Encrypt(ticket))

                If ticket.IsPersistent Then cookie.Expires = ticket.Expiration

                Response.Cookies.Add(cookie)
                Response.Redirect("~/TEHome/Default_TE.aspx")
        End Select
    End Sub

    Private Function GetUserSkillData(userID As String, process As String, position As String) As String
        Dim query As String
        Dim skillColumn As String

        If process = "PE" Then
            query = "SELECT DISTINCT MCType,BMSkillID FROM dbo.viewSkillMap WHERE acnt_no = @AccountNo"
            skillColumn = "MCType"
        ElseIf position = "TE" Then
            query = "SELECT DISTINCT TEType,BMSkillID FROM dbo.viewTESkillMap WHERE acnt_no = @AccountNo AND ProcessName = @ProcessName"
            skillColumn = "TEType"
        Else
            query = "SELECT DISTINCT MCType,BMSkillID FROM dbo.viewSkillMap WHERE acnt_no = @AccountNo AND ProcessName = @ProcessName"
            skillColumn = "MCType"
        End If

        Dim data As New StringBuilder()
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand(query, connection)
                command.Parameters.AddWithValue("@AccountNo", userID)
                If process <> "PE" Then command.Parameters.AddWithValue("@ProcessName", process)
                connection.Open()

                Using reader As SqlDataReader = command.ExecuteReader()
                    While reader.Read()
                        data.Append(",'").Append(reader(skillColumn).ToString()).Append("':'").Append(reader("BMSkillID").ToString()).Append("'")
                    End While
                End Using
            End Using
        End Using

        Return data.ToString()
    End Function
End Class
