Imports System.Web
Imports System.Web.UI
Imports Microsoft.AspNet.Identity
Imports Microsoft.AspNet.Identity.EntityFramework
Imports Microsoft.AspNet.Identity.Owin
Imports Microsoft.Owin.Security
Imports Owin
Imports Newtonsoft.Json.Linq
Imports System.Configuration

Public Class SiteMaster
    Inherits MasterPage

    Private Const AntiXsrfTokenKey As String = "__AntiXsrfToken"
    Private Const AntiXsrfUserNameKey As String = "__AntiXsrfUserName"
    Private _antiXsrfTokenValue As String
    Public _Process As String = String.Empty
    Protected _Type As String = String.Empty
    Dim imgB As ImageButton

    Protected Sub Page_Init(sender As Object, e As EventArgs)
        ' The code below helps to protect against XSRF attacks
        Dim requestCookie = Request.Cookies(AntiXsrfTokenKey)
        Dim requestCookieGuidValue As Guid
        If requestCookie IsNot Nothing AndAlso Guid.TryParse(requestCookie.Value, requestCookieGuidValue) Then
            ' Use the Anti-XSRF token from the cookie
            _antiXsrfTokenValue = requestCookie.Value
            Page.ViewStateUserKey = _antiXsrfTokenValue
        Else
            ' Generate a new Anti-XSRF token and save to the cookie
            _antiXsrfTokenValue = Guid.NewGuid().ToString("N")
            Page.ViewStateUserKey = _antiXsrfTokenValue

            Dim responseCookie = New HttpCookie(AntiXsrfTokenKey) With { _
                 .HttpOnly = True, _
                 .Value = _antiXsrfTokenValue _
            }
            If FormsAuthentication.RequireSSL AndAlso Request.IsSecureConnection Then
                responseCookie.Secure = True
            End If
            Response.Cookies.[Set](responseCookie)
        End If

        AddHandler Page.PreLoad, AddressOf master_Page_PreLoad
    End Sub

    Protected Overrides Sub OnPreRender(e As EventArgs)
        MyBase.OnPreRender(e)
        If Page.Header IsNot Nothing Then ResolveStylesheetLinks(Page.Header)
    End Sub

    Private Sub ResolveStylesheetLinks(parent As Control)
        For Each child As Control In parent.Controls
            Dim link = TryCast(child, System.Web.UI.HtmlControls.HtmlLink)
            If link IsNot Nothing AndAlso link.Href.StartsWith("~/Assets/CSS/", StringComparison.OrdinalIgnoreCase) Then
                link.Href = VirtualPathUtility.ToAbsolute(link.Href)
            End If
            If child.HasControls() Then ResolveStylesheetLinks(child)
        Next
    End Sub

    Protected Sub master_Page_PreLoad(sender As Object, e As EventArgs)
        If Not IsPostBack Then
            ' Set Anti-XSRF token
            ViewState(AntiXsrfTokenKey) = Page.ViewStateUserKey
            ViewState(AntiXsrfUserNameKey) = If(Context.User.Identity.Name, [String].Empty)
        Else
            ' Validate the Anti-XSRF token

            If DirectCast(ViewState(AntiXsrfTokenKey), String) <> _antiXsrfTokenValue OrElse DirectCast(ViewState(AntiXsrfUserNameKey), String) <> (If(Context.User.Identity.Name, [String].Empty)) Then
                Throw New InvalidOperationException("Validation of Anti-XSRF token failed.")
            End If
        End If
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Me.Page.User.Identity.IsAuthenticated Then
            Dim _ID As FormsIdentity = Me.Page.User.Identity
            Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket

            'Dim cphMainContent = CType(Master.Master.FindControl("lv"), LoginView)

            imgB = CType(Page.Master.FindControl("imgBtnSwitch"), ImageButton)

            Try

            Catch ex As Exception

            End Try

            'Dim myControl As Control = Master.FindControl("imgBtnSwitch")
            'imgB = CType(Master.FindControl("imgBtnSwitch"), ImageButton)
            'If (HttpContext.Current.Request.Url.AbsolutePath.Contains("TEDashBoard")) Then

            '    imgB.ImageUrl = "~/Assets/Images/PM.jpg"
            'Else
            '    imgB.ImageUrl = "~/Assets/Images/TE.jpg"
            'End If


            If Me.isJSON(_Ticket.UserData) Then
                Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)
                _Process = joUserData("Process")
            End If
        End If
    End Sub

    Protected Sub Unnamed_LoggingOut(sender As Object, e As LoginCancelEventArgs)
        Context.GetOwinContext().Authentication.SignOut(DefaultAuthenticationTypes.ApplicationCookie)
    End Sub

    Function isJSON(jsonStr)
        Try
            JObject.Parse(jsonStr)
            Return True
        Catch
            Return False
        End Try
    End Function

    Protected Sub dashboard_Init(sender As Object, e As EventArgs)
        Dim mnuLink As HtmlAnchor = DirectCast(sender, HtmlAnchor)
        Dim nProc As String = ""
        If (HttpContext.Current.Request.Url.AbsolutePath.Contains("TE")) Then
            mnuLink.HRef = "~/TEDashBoard.aspx"
        Else
            mnuLink.HRef = "~/TEDashBoard.aspx"
        End If

    End Sub

    Protected Sub eRequest_Init(sender As Object, e As EventArgs)
        Dim mnuLink As HyperLink = DirectCast(sender, HyperLink)
        Dim nProc As String = ""
        If (HttpContext.Current.Request.Url.AbsolutePath.Contains("TE")) Then
            nProc = "TE"
        Else
            nProc = _Process
        End If
        'mnuLink.NavigateUrl = "~/Process/" & nProc & "/eRequest.aspx"
        mnuLink.NavigateUrl = "~/Process/TE/eRequest.aspx"
    End Sub

    Protected Sub imgBtnSwitch_Click(sender As Object, e As ImageClickEventArgs)
        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Public Property ImgButtonURL() As String
        Get
            Return imgB.ImageUrl
        End Get
        Set(value As String)
            imgB.ImageUrl = value
        End Set
    End Property

    Protected Sub Report_Click(sender As Object, e As ImageClickEventArgs)
        'If (HttpContext.Current.Request.Url.AbsolutePath.Contains("/TE")) Then
        '    Response.Redirect("~/Process/TE_Report/rptGenReports_TE.aspx")
        'Else
        '    Response.Redirect("~/Process/Common/rptGenReports.aspx")
        'End If
        Response.Redirect("~/Process/TE_Report/rptGenReports_TE.aspx")
    End Sub
End Class